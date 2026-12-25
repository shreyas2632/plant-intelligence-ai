#!/usr/bin/env python3
"""Tests for the two finance files: budget before the month, ledger cost after it. November 2026 is taken out of the history and closed again through the files.
Run: python3 code/test_month_end.py [dataset]"""
import contextlib, datetime as dt, io, json, shutil, sqlite3, sys, tempfile, unittest, warnings
from pathlib import Path
warnings.filterwarnings('ignore'); HERE = Path(__file__).resolve().parent; sys.path.insert(0, str(HERE)); sys.dont_write_bytecode = True
import intake as I, check as C, load as L, deliver_day as D, finance as F, openpyxl
DATA = sys.argv.pop(1) if len(sys.argv) > 1 and not sys.argv[1].startswith('-') else str(HERE.parent / 'dataset' if (HERE.parent / 'dataset').exists() else HERE.parent.parent / 'Pharma Plant Dataset v2')
DAY, NOV, DEC = dt.date(2026, 12, 8), dt.date(2026, 11, 30), dt.date(2026, 12, 1); NOW = dt.datetime(2026, 12, 9, 9, 10); CLOSE, BUDGET = 'PH01_finance_close_2026-11-30.xlsx', 'PH01_finance_budget_2026-12-01.xlsx'
class Base(unittest.TestCase):
    @classmethod
    def setUpClass(k):
        if hasattr(Base, 'home'): return
        h = Base.home = Path(tempfile.mkdtemp()) / 'x'; (h / 'settings').mkdir(parents=True); [shutil.copy(HERE.parent / 'settings' / n, h / 'settings') for n in ('sources.json', 'checks.json', 'known_problems.json', 'saved_fixes.json')]
        Base.src = D.Source(DATA, h); c = C.Checker(h); c.learn(DATA, DAY); c.db.close(); c.i.db.close(); L.Loader(h).build(DATA, DAY); Base.src.deliver(DAY); Base.go(h); f = F.Finance(h); f.read(); Base.true = {k: f.value(k, dt.date(2026, 11, 1), NOV) for k in ('Lrv', 'Leb', 'Lei', 'tot', 'bud')}; f.db.close()
        q = sqlite3.connect(h / '5_master' / 'master.db'); q.execute("DELETE FROM monthly_costs WHERE month_start LIKE '2026-11%'"); q.commit(); q.close()
    @staticmethod
    def go(h, now=NOW):
        i = I.Intake(h, now); r = i.run(post=False); i.db.close(); c = C.Checker(h, now); c.run(); c.db.close(); c.i.db.close(); l = L.Loader(h, now); l.run(); l.db.close(); l.c.db.close(); l.c.i.db.close(); return r
    def setUp(s): s.h = Path(tempfile.mkdtemp()) / 'x'; shutil.copytree(Base.home, s.h); s.src.home = s.h
    def tearDown(s): shutil.rmtree(s.h.parent, ignore_errors=True)
    def send(s, name, day, change=None, sheet=None):
        s.assertEqual(len(s.src.deliver(day, only=[name])), 1); p = next((s.h / '0_landing' / 'Finance').glob('*' + str(day) + '*'))
        if change:
            t = p.stat().st_mtime; w = openpyxl.load_workbook(p); q = w[sheet]; change(q)
            for r in w['export_info'].iter_rows():
                if r[0].value == f'rows_{sheet}': r[1].value = q.max_row - 1
            w.save(p); import os; os.utime(p, (t, t))
    def m(s, sql, *a): c = sqlite3.connect(s.h / '5_master' / 'master.db'); x = c.execute(sql, a).fetchall(); c.close(); return x
    def problems(s): c = sqlite3.connect(s.h / '3_checked' / 'checked.db'); x = c.execute("SELECT check_name, table_name, effect, known FROM _problems WHERE status='OPEN' AND table_name IN ('monthly_costs','cost_budget','sales_budget')").fetchall(); c.close(); return x
    def fin(s): f = F.Finance(s.h); f.read(); f.proof(); f.db.close(); return f
class Close(Base):
    def test_november_closes_with_the_same_result(s):
        s.assertEqual(s.fin().closed[-1], dt.date(2026, 10, 1)); s.send('finance_close', NOV); r = s.go(s.h); s.assertEqual((r['accepted'], r['result']), (1, 'OK')); f = s.fin(); s.assertEqual(f.closed[-1], dt.date(2026, 11, 1)); s.assertEqual(s.problems(), []); s.assertEqual([c[0] for c in f.check if not c[4]], [])
        for k, v in s.true.items(): s.assertAlmostEqual(f.value(k, dt.date(2026, 11, 1), NOV), v, 4, k)
        s.assertIn('Finance_MIS.xlsx for Nov 2026', F.Finance(s.h).run())
    def test_a_missing_cost_head_does_not_close_the_month(s):
        s.send('finance_close', NOV, lambda w: w.delete_rows(4), 'monthly_costs'); r = s.go(s.h); s.assertEqual(r['held'], 1); s.assertEqual(s.fin().closed[-1], dt.date(2026, 10, 1)); i = I.Intake(s.h, NOW); fid = i.db.execute("SELECT MAX(file_id) FROM files").fetchone()[0]; i.decide(fid, True, 'Test', 'try it'); i.db.close(); s.go(s.h)
        s.assertEqual(s.problems(), [('EXPECTED ROW MISSING', 'monthly_costs', 'FILE PROBLEM', 1)]); s.assertEqual(len(s.m("SELECT 1 FROM monthly_costs WHERE month_start LIKE '2026-11%'")), 8); s.assertEqual(s.fin().closed[-1], dt.date(2026, 10, 1))
    def test_wrong_period(s): s.send('finance_close', NOV, lambda w: [setattr(w.cell(r, 2), 'value', '2026-10-01') for r in range(2, 11)], 'monthly_costs'); s.go(s.h); s.assertEqual({p[0] for p in s.problems()} & {'WRONG MONTH'}, {'WRONG MONTH'}); s.assertEqual(s.m("SELECT COUNT(*) FROM monthly_costs WHERE month_start LIKE '2026-10%'"), [(9,)]); s.assertEqual(s.fin().closed[-1], dt.date(2026, 10, 1))
    def test_wrong_sum_is_held(s): s.send('finance_close', NOV, lambda w: setattr(w['F5'], 'value', 9999999), 'monthly_costs'); s.go(s.h); s.assertEqual(s.problems(), [('VARIANCE IS WRONG', 'monthly_costs', 'ROW HELD', 1)]); s.assertEqual(s.fin().closed[-1], dt.date(2026, 10, 1))
    def test_ledger_that_disagrees_with_the_plant_is_seen(s):
        def ch(w): r = next(r for r in range(2, 11) if w.cell(r, 3).value == 'ELECTRICITY'); w.cell(r, 6).value += 300000; w.cell(r, 7).value += 300000
        s.send('finance_close', NOV, ch, 'monthly_costs'); s.go(s.h); f = s.fin(); s.assertIn('Electricity against month-end file', [c[0] for c in f.check if not c[4]]); s.assertAlmostEqual(f.value('Qpow', dt.date(2026, 11, 1), NOV), 3.0, 3)
    def test_restated_month_waits_for_a_person(s):
        s.send('finance_close', NOV); s.go(s.h); old = s.m("SELECT * FROM monthly_costs WHERE month_start LIKE '2026-11%'")
        def ch(w): w['F4'].value += 1000; w['G4'].value += 1000
        s.send('finance_close', NOV, ch, 'monthly_costs'); s.go(s.h); s.assertEqual(s.problems(), [('CHANGED AFTER CLOSING', 'monthly_costs', 'ROW HELD', 1)]); s.assertEqual(s.m("SELECT * FROM monthly_costs WHERE month_start LIKE '2026-11%'"), old)
    def test_part_of_a_month_is_never_sent_as_closed(s): s.assertEqual(s.src.deliver(dt.date(2026, 12, 31), only=['finance_close']), [])
    def test_when_it_is_late(s):
        i = I.Intake(s.h, NOW); i.db.execute('BEGIN'); st = lambda: dict(i.db.execute("SELECT data_day, state FROM source_days WHERE source='finance_close'").fetchall()); i.fixed_now = dt.datetime(2027, 1, 5, 8); i.account(dt.date(2027, 1, 4)); s.assertEqual(st(), {'2026-12-31': 'NOT DUE YET'}); i.fixed_now = dt.datetime(2027, 1, 6, 13); p = i.account(dt.date(2027, 1, 5)); s.assertEqual(st(), {'2026-12-31': 'MISSING'}); s.assertEqual([x['critical'] for x in p if x['source'] == 'finance_close'], [False]); i.db.rollback(); i.db.close()
class Budget(Base):
    def test_open_month_has_budget_but_no_profit(s):
        s.send('finance_budget', DEC); r = s.go(s.h); s.assertEqual((r['accepted'], r['result']), (1, 'OK')); s.assertEqual(s.problems(), []); f = s.fin(); a, b = DEC, f.asof; s.assertEqual(f.value('Leb', a, b), ''); s.assertAlmostEqual(f.value('Yrm', a, b), 228.17338, 4); s.assertAlmostEqual(f.value('Ylab', a, b), s.m("SELECT budget_inr FROM monthly_costs WHERE month_start LIKE '2026-10%' AND cost_element='LABOUR'")[0][0] / 1e5, 4); s.assertGreater(f.value('BrFG-101', a, b), 50)
    def test_sales_budget_uses_last_year_only(s):
        s.send('finance_budget', DEC); s.go(s.h); q = s.m('SELECT COUNT(*), SUM(budget_tablets) FROM sales_budget')[0]; ly = s.m("SELECT SUM(tablets) FROM dispatches WHERE dispatch_date>='2025-04-01' AND dispatch_date<'2026-04-01'")[0][0]; s.assertEqual(q[0], 60); s.assertAlmostEqual(q[1] / ly, 1.05, 2)
    def test_budget_may_come_before_the_month(s): s.send('finance_budget', DEC); i = I.Intake(s.h, dt.datetime(2026, 11, 20, 9)); s.assertEqual(i.examine(next(f for f in i.cfg['sources'] if f['name'] == 'finance_budget'), next((s.h / '0_landing').rglob(BUDGET)), BUDGET, dt.date(2026, 11, 19))['reject'], []); i.db.close()
    def test_volume_and_price_explain_the_whole_variance(s):
        s.send('finance_close', NOV); s.send('finance_budget', DEC); s.go(s.h); f = s.fin(); a = dt.date(2026, 11, 1); q, bq, rv, br = (f.value(x + 'FG-101', a, NOV) for x in ('t', 'bq', 'r', 'br')); vol = f.value('CvFG-101', a, NOV); s.assertAlmostEqual(vol + (rv / q - br / bq) * q, rv - br, 4)
class Upgrade(Base):
    def test_old_master_is_brought_to_the_new_form(s):
        p = s.h / '5_master' / 'master.db'; c = sqlite3.connect(p); R = c.execute('SELECT cost_line_id,substr(month_start,1,10),cost_element,cost_group,CAST(budget_inr AS TEXT),CAST(actual_inr AS TEXT),CAST(variance_inr AS TEXT),financial_year FROM monthly_costs').fetchall(); [c.execute(f'DROP TABLE {t}') for t in ('monthly_costs', 'cost_budget', 'sales_budget')]; c.execute('CREATE TABLE monthly_costs(cost_line_id, month_start, cost_element, cost_group, budget_inr, actual_inr, variance_inr, financial_year)'); c.executemany('INSERT INTO monthly_costs VALUES(?,?,?,?,?,?,?,?)', R); c.commit(); c.close()
        F.Finance(s.h).run(); s.go(s.h); s.assertEqual(s.m('SELECT COUNT(*), typeof(MAX(actual_inr)), MAX(month_start) FROM monthly_costs'), [(len(R), 'real', '2026-10-01 00:00:00')]); s.assertEqual(s.m('SELECT COUNT(*) FROM cost_budget'), [(0,)]); s.assertAlmostEqual(s.m('SELECT SUM(actual_inr) FROM monthly_costs')[0][0], sum(float(r[5]) for r in R), 1); l = L.Loader(s.h, NOW); l.open(); s.assertEqual(l.old_tables(), []); l.db.close()
if __name__ == '__main__': unittest.main(argv=['x'])
