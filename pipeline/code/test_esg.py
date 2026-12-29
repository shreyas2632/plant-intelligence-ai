#!/usr/bin/env python3
"""Tests of the safety, environment and ESG files, their checks, the MIS pages and the two reports.
Run: python3 code/test_esg.py [feed or dataset folder with the tables]"""
import datetime as dt, json, os, shutil, sqlite3, sys, tempfile, unittest, warnings
from pathlib import Path
warnings.filterwarnings('ignore'); HERE = Path(__file__).resolve().parent; sys.path.insert(0, str(HERE)); sys.dont_write_bytecode = True
import openpyxl, test_business as T
T.NEW = [f for f in T.CFG['sources'] if f['name'] in ('sap_safety', 'sap_environment', 'sap_esg')]; T.TABS = [t for f in T.NEW for t in f['sheets']]; T.DAY = dt.date.fromisoformat(T.NEW[0]['starts_on']); T.BASE = None
import load as L, deliver_day as D, mis as M, esg as E, figures as G, ask_plant as A
if (LAST := D.Source(T.FEED, HERE.parent).last_day()) < T.DAY: T.DAY = LAST
at = lambda d=None, h='09:10': dt.datetime.fromisoformat(f'{(d or T.DAY) + dt.timedelta(days=1)}T{h}'); T.at = at; T.Base.edit.__globals__['at'] = at; H = None
class Base(T.Base):
    __test__ = True
    def held(s, source, sheet, check, change, where=lambda r: True):
        def ch(R): r = next(r for r in R if where(r)); change(r)
        s.edit(source, sheet, ch); s.go(); s.assertIn((sheet, check), {(f[0], f[2]) for f in s.found if f[3] == 'ROW HELD'}, s.found)
class Arrive(Base):
    def test_history_without_a_held_row(s):
        n, held, why = s.extended; s.assertGreater(n, 6000)
        c = sqlite3.connect(s.dir / '5_master' / 'master.db'); have = {r[0][:10] for r in c.execute('SELECT DISTINCT usage_date FROM utility_consumption')}; c.close(); a, z = (dt.date.fromisoformat(x) for x in (min(have), max(have))); lost = sum(str(a + dt.timedelta(i)) not in have for i in range((z - a).days))
        s.assertEqual(held, 4 * lost, 'only the carbon and water of a day whose meter file never came may wait'); s.assertEqual({c for _, c in why}, {'CLOSED TOO LATE'} | ({'LINK NOT FOUND'} if lost else set()))
        s.assertEqual(L.Loader(s.dir, at()).extend(T.FEED)[0], 0)
    def test_nothing_from_the_future(s):
        src = D.Source(T.FEED, s.dir); end = f'{T.DAY} 23:59:59'
        for f in T.NEW:
            for t, spec in f['sheets'].items():
                x = src.cut(t, spec, T.DAY, 5000)
                for c, k in T.T[t]['columns'].items():
                    if k['type'] in ('date', 'datetime') and not k.get('future'): s.assertTrue((x[c] <= end).all(), (t, c))
        x = src.cut('safety_incidents', T.NEW[0]['sheets']['safety_incidents'], T.DAY, 5000); s.assertTrue((x[x.closed_on == ''].root_cause == 'UNDER INVESTIGATION').all()); s.assertTrue((x[x.closed_on == ''].lost_days == '').all())
    def test_nobody_is_named(s):
        for f in T.NEW:
            for t, spec in f['sheets'].items(): x = D.Source(T.FEED, s.dir).table(t); s.assertFalse(any('employee_id' in c or 'name' in c for c in x.columns), t); s.assertFalse(x.astype(str).apply(lambda c: c.str.contains(r'EMP-|USR-')).any().any(), t)
class Agree(Base):
    def test_carbon_is_meter_times_factor(s): s.assertEqual(s.m("SELECT COUNT(*) FROM emission_records e JOIN utility_consumption u USING(utility_id) WHERE e.emission_source<>u.utility_type OR ABS(e.activity_qty-u.consumption)>.01 OR ABS(e.co2e_kg-u.consumption*e.factor_kg_co2e)>.02"), [(0,)])
    def test_every_meter_day_has_its_carbon(s): s.assertEqual(s.m("SELECT COUNT(*) FROM utility_consumption u LEFT JOIN emission_records e USING(utility_id) WHERE u.utility_type IN ('GRID ELECTRICITY','NATURAL GAS','DIESEL') AND e.emission_id IS NULL AND date(u.usage_date)<?", str(T.DAY)), [(0,)])
    def test_each_permit_is_a_real_job(s): s.assertEqual(s.m('SELECT COUNT(*) FROM work_permits p JOIN maintenance_orders o USING(order_id) WHERE p.equipment_id<>o.equipment_id OR p.issued_at<>o.started_at'), [(0,)])
    def test_rejected_batches_became_waste(s): s.assertEqual(s.m("SELECT COUNT(*) FROM batches b LEFT JOIN waste_records w ON w.batch_id=b.batch_id WHERE b.batch_status='REJECTED' AND date(b.qa_decision_at)<date(?,'-2 day') AND w.waste_id IS NULL", str(T.DAY)), [(0,)]); s.assertEqual(s.m("SELECT COUNT(*) FROM waste_records w JOIN batches b USING(batch_id) WHERE b.batch_status<>'REJECTED'"), [(0,)])
    def test_hazardous_waste_never_goes_to_landfill(s): s.assertEqual(s.m("SELECT COUNT(*) FROM waste_records WHERE hazard_class='HAZARDOUS' AND disposal_route='LANDFILL'"), [(0,)])
class Faults(Base):
    def test_carbon_typed_by_hand(s): s.held('sap_environment', 'emission_records', 'DOES NOT MATCH THE METER', lambda r: r.update(activity_qty=r['activity_qty'] + 50))
    def test_wrong_carbon_sum(s): s.held('sap_environment', 'emission_records', 'CARBON IS WRONG', lambda r: r.update(co2e_kg=r['co2e_kg'] * 1.1 + 5))
    def test_effluent_result_that_hides_a_limit(s): s.held('sap_environment', 'effluent_daily', 'LIMIT RESULT IS WRONG', lambda r: r.update(cod_mg_l=290.0, within_limits=1))
    def test_waste_left_without_a_manifest(s): s.held('sap_environment', 'waste_records', 'NO MANIFEST', lambda r: r.update(waste_status='DISPOSED', disposed_on=r['generated_on'], manifest_no=None), lambda r: r['hazard_class'] == 'HAZARDOUS' and r['waste_status'] == 'IN STORE')
    def test_injury_without_a_severity(s): s.held('sap_safety', 'safety_incidents', 'SEVERITY DOES NOT FIT', lambda r: r.update(incident_type='INJURY', severity='NO INJURY'))
    def test_supplier_rating_that_does_not_fit(s):
        import pandas as pd
        r = {'overall_score': 60, 'rating': 'GOOD'}; code = next(c for u, c in __import__('check').Checker(s.dir, at()).t['supplier_esg_reviews']['compiled'] if u['name'] == 'RATING IS WRONG'); s.assertFalse(eval(code, {}, r)); r['rating'] = 'IMPROVE'; s.assertTrue(eval(code, {}, r))
class Report(unittest.TestCase):
    @classmethod
    def setUpClass(k):
        global H
        T.Base.setUpClass(); H = Path(tempfile.mkdtemp()) / 'h'; shutil.copytree(T.BASE, H); c = sqlite3.connect(H / '5_master/master.db'); k.end = dt.date.fromisoformat(c.execute('SELECT MAX(date(emission_date)) FROM emission_records').fetchone()[0]); c.execute('DELETE FROM data_quality_daily WHERE data_day>?', (str(k.end),)); c.commit(); c.close(); k.say = E.Esg(H, at()).run(); k.m = M.Mis(H, at()); k.m.read(); k.db = sqlite3.connect(H / '5_master/master.db'); k.w = {f: openpyxl.load_workbook(H / '7_mis' / f'{f}.xlsx', data_only=True) for f in E.FILES}
    def one(s, q, *a): return s.db.execute(q, a).fetchone()[0] or 0
    def test_all_checks_pass(s): j = json.loads((H / '7_mis/esg_status.json').read_text()); s.assertEqual(j['result'], 'OK', j); s.assertEqual(len(j['checks']), 11)
    def test_no_error_and_no_company_name(s):
        for f, w in s.w.items():
            for ws in w:
                for r in ws.iter_rows(values_only=True):
                    for v in r: s.assertFalse(isinstance(v, str) and (v.startswith('#') or 'fictional' in v or 'EMP-' in v), (f, ws.title, v))
    def test_ltifr_by_hand(s):
        a = E.back(s.end, 0); lo = (a - dt.timedelta(364)).isoformat(); n = s.one("SELECT COUNT(*) FROM safety_incidents WHERE severity='LOST TIME' AND date(happened_at) BETWEEN ? AND ?", lo, a.isoformat()); h = s.one('SELECT SUM(COALESCE(regular_hours,0)+COALESCE(overtime_hours,0)) FROM shift_attendance WHERE date(work_date) BETWEEN ? AND ?', lo, a.isoformat()); s.assertAlmostEqual(s.m.value('Yfr', a, a), n / h * 1e6, 4)
    def test_days_since_the_last_lost_time_injury(s): d = s.one("SELECT MAX(date(happened_at)) FROM safety_incidents WHERE severity='LOST TIME'"); s.assertEqual(s.m.value('Yds', s.end, s.end), (s.end - dt.date.fromisoformat(d)).days)
    def test_waste_over_90_days_on_every_day(s):
        for i in range(0, 1000, 37):
            d = s.end - dt.timedelta(i)
            if d < M.FIRST: break
            s.assertAlmostEqual(s.m.value('Yso', d, d), s.one("SELECT SUM(quantity_kg) FROM waste_records WHERE hazard_class='HAZARDOUS' AND julianday(?1)-julianday(date(generated_on))>90 AND (disposed_on IS NULL OR date(disposed_on)>?1)", d.isoformat()), 3)
    def test_every_split_adds_up(s):
        a, b = E.back(s.end, 6), s.end; e = (b + dt.timedelta(1)).isoformat()
        for k, v in G.SPLIT.items():
            if k[0] != 'Y': continue
            base, day_, where, by = G.BASE[v[0]]; w = where.replace(':e', f"'{e}'") + (f' AND {v[5]}' if len(v) > 5 else ''); w += f" AND date({day_}) BETWEEN '{a}' AND '{b}'" if day_ else ''; top = s.one(f'SELECT {v[1]} FROM {base} WHERE {w}'); low = s.one(f'SELECT {v[2]} FROM {base} WHERE {w}') if len(v) > 2 and v[2] else None
            s.assertAlmostEqual(top / low * v[3] if low else top, s.m.value(k, a, b) or 0, 2, k)
            for dim in by.values(): s.db.execute(f'SELECT {dim}, {v[1]} FROM {base} WHERE {w} GROUP BY 1').fetchall()
    def test_every_figure_has_a_meaning(s): s.assertEqual({k for k in M.ITEM if k[0] == 'Y'} - set(G.FIGURES), set())
    def test_a_plant_without_the_files_still_works(s):
        h = Path(tempfile.mkdtemp()) / 'h'; shutil.copytree(H, h); c = sqlite3.connect(h / '5_master/master.db'); c.execute('PRAGMA foreign_keys=OFF'); [c.execute(f'DROP VIEW IF EXISTS {v}') for v in L.VIEWS]; [c.execute(f'DROP TABLE {t}') for t in T.TABS]; c.commit(); c.close(); s.assertIn('nothing made', E.Esg(h, at()).run()); m = M.Mis(h, at()); m.read(); s.assertEqual(m.value('Yin', M.FIRST, s.end), 0)
    def test_a_file_open_in_excel_is_left_alone(s): p = H / '7_mis' / '~$ESG_Report.xlsx'; p.write_text(''); s.assertIn('left alone: ESG_Report', E.Esg(H, at()).run()); p.unlink(); E.Esg(H, at()).run()
    def test_it_does_not_say_who_was_hurt(s): s.assertTrue(any(__import__('re').search(p, 'who was injured last month') for p, _ in A.MISSING)); s.assertFalse(any(__import__('re').search(p, 'how many injuries last month') for p, _ in A.MISSING))
if __name__ == '__main__': unittest.main(defaultTest=[x for x in ('Arrive', 'Agree', 'Faults', 'Report')] if len(sys.argv) < 2 else None)
