#!/usr/bin/env python3
"""Tests for the six planning workbooks. Run: python3 code/test_plan.py  (reads 5_master/master.db, or give another master.db as first argument)"""
import datetime as dt, json, math, shutil, sqlite3, subprocess, sys, tempfile, unittest, warnings
from pathlib import Path
warnings.filterwarnings('ignore'); HERE = Path(__file__).resolve().parent; sys.path.insert(0, str(HERE)); import plan as W, plan_data as D, mis as M, openpyxl
DB = Path(sys.argv[1]) if len(sys.argv) > 1 else HERE.parent / '5_master' / 'master.db'; EMPTY = (None, '')
def one(q, *a): return float(sqlite3.connect(DB).execute(q, a).fetchone()[0] or 0)
def home(copy=False):
    h = Path(tempfile.mkdtemp()); (h / '5_master').mkdir(); (shutil.copy if copy else lambda a, b: Path(b).symlink_to(Path(a).resolve()))(DB, h / '5_master' / 'master.db'); (h / '6_analysis').mkdir()
    for f in ('today.json', 'results.json'):
        if (DB.parent.parent / '6_analysis' / f).exists(): shutil.copy(DB.parent.parent / '6_analysis' / f, h / '6_analysis' / f)
    return h
def recalc(files):
    """The same files worked out by LibreOffice."""
    d = Path(tempfile.mkdtemp())
    for f, change in files:
        w = openpyxl.load_workbook(f); [w[s].__getitem__(c).__setattr__('value', v) for s, c, v in change]; w.save(d / f'{len(list(d.glob("*.xlsx")))}.xlsx')
    subprocess.run(['soffice', '--headless', '--convert-to', 'xlsx', '--outdir', str(d / 'o')] + [str(d / f'{i}.xlsx') for i in range(len(files))], capture_output=True, timeout=400); return [openpyxl.load_workbook(d / 'o' / f'{i}.xlsx', data_only=True) for i in range(len(files))]
class Base(unittest.TestCase):
    @classmethod
    def setUpClass(k):
        if hasattr(Base, 'h'): return
        Base.h = home(); Base.p = W.Plan(Base.h); Base.say = Base.p.run(); Base.n = D.Numbers(Base.h); Base.n.lock(); Base.v = {f: openpyxl.load_workbook(Base.h / '7_mis' / f'{f}.xlsx', data_only=True) for f in W.Plan.FILES}; Base.fo = {f: openpyxl.load_workbook(Base.h / '7_mis' / f'{f}.xlsx') for f in W.Plan.FILES}
    def near(s, a, b, tol=2e-3, m=None): s.assertLessEqual(abs(a - b), max(tol, abs(a) * 1e-5), m or (a, b))
class Files(Base):
    def test_all_made_and_checked(s): s.assertIn('6 files', s.say); s.assertNotIn('FAILED', s.say); s.assertEqual([c[0] for c in s.p.checks if not c[3]], []); s.assertGreaterEqual(len(s.p.checks), 10)
    def test_no_errors_no_long_text(s):
        for f, w in s.v.items():
            for x in w:
                for r in x.iter_rows(values_only=True):
                    for v in r: s.assertFalse(isinstance(v, str) and (v.startswith('#') or '\u2014' in v or len(v) > 130), (f, x.title, v))
    def test_a_second_program_agrees(s):
        if not shutil.which('soffice'): s.skipTest('LibreOffice is not here')
        got = recalc([(s.h / '7_mis' / f'{f}.xlsx', []) for f in s.fo]); n = 0
        for (f, w), g in zip(s.fo.items(), got):
            for x in w:
                for r in x.iter_rows():
                    for c in r:
                        if isinstance(c.value, str) and c.value.startswith('='):
                            a, b = s.v[f][x.title][c.coordinate].value, g[x.title][c.coordinate].value; n += 1; a, b = [None if z == '' else (z - dt.datetime(1899, 12, 30)).days if isinstance(z, dt.datetime) else z for z in (a, b)]
                            if isinstance(a, (int, float)) and isinstance(b, (int, float)): s.near(a, b, m=(f, x.title, c.coordinate, a, b))
                            else: s.assertEqual(a, b, (f, x.title, c.coordinate))
        s.assertGreater(n, 800)
class Profit(Base):
    def test_every_bridge_closes(s):
        n = s.n; k = 0
        for i, m in enumerate(n.closed):
            a = n.facts([m]); s.near(n.ebit(a), n.L('Lei', m), .01)
            for b in ([n.facts([n.closed[i - 1]])] if i else []) + ([n.facts([n.closed[i - 12]])] if i > 11 else []) + ([n.facts([m], True)] if m in n.budgeted() else []): s.near(n.ebit(b) + sum(n.bridge(b, a)), n.ebit(a), 1e-6); k += 1
        s.assertGreater(k, 50)
    def test_ebit_from_plain_sql(s):
        m = s.n.last; y = f'{m:%Y-%m}'; e = M.month_end(m).isoformat(); b = (m - dt.timedelta(1)).isoformat(); st = lambda d: one('SELECT SUM(value_inr) FROM inventory_movements WHERE product_id IS NOT NULL AND date(posted_at)<=?', d) + one('SELECT SUM(cost_inr) FROM material_consumption JOIN batches b USING(batch_id) JOIN production_orders o ON o.production_order_id=b.production_order_id WHERE date(issued_at)<=?1 AND (o.actual_finish IS NULL OR date(o.actual_finish)>?1)', d)
        s.near((one('SELECT SUM(revenue_inr) FROM dispatches WHERE dispatch_date LIKE ?', y + '%') - one('SELECT SUM(CAST(actual_inr AS REAL)) FROM monthly_costs WHERE month_start LIKE ?', y + '%') + st(e) - st(b)) / 1e5, s.v['Profit_Analysis']['Profit Bridge']['B16'].value, .01)
    def test_every_choice_in_the_yellow_boxes(s):
        """Other months and comparisons, picked in the file and worked out by LibreOffice, against Python."""
        if not shutil.which('soffice'): s.skipTest('LibreOffice is not here')
        n = s.n; L_ = n.last; c = [(L_, 'Last Month'), (L_, 'Last Year'), (L_, 'Budget, Year to Date'), (L_, 'Last Year, Year to Date'), (M.back(L_, 2), 'Budget'), (dt.date(2025, 8, 1), 'Last Year'), (dt.date(2024, 4, 1), 'Last Month')]; got = recalc([(s.h / '7_mis' / 'Profit_Analysis.xlsx', [('Profit Bridge', 'C2', dt.datetime(m.year, m.month, 1)), ('Profit Bridge', 'E2', t)]) for m, t in c]); S = s.p.data
        for (m, t), g in zip(c, got):
            w = g['Profit Bridge']; y = .25 if 'Date' in t else 0; a = S[M.serial(m) + y][1]; b = S.get((M.serial(m) + .5 if t.startswith('Budget') else M.serial(M.back(m, 1 if t == 'Last Month' else 12))) + y)
            if not b: s.assertIn(w['B6'].value, EMPTY); s.assertIn(w['B8'].value, EMPTY); continue
            for r, x in enumerate([n.ebit(b[1])] + n.bridge(b[1], a) + [n.ebit(a)]): s.near(w.cell(6 + r, 2).value, x, .01, (m, t, r))
            s.near(w['B6'].value + sum(w.cell(r, 2).value for r in range(7, 16)), w['B16'].value, .01)
    def test_year_end_adds_up(s): w = s.v['Profit_Analysis']['Year End']; s.near(sum(w.cell(11, c).value for c in range(2, 14)), w['N11'].value, .01); r = next(r for r in range(15, 25) if w.cell(r, 1).value == 'EBIT'); lo, x, hi = (w.cell(r, c).value for c in (2, 3, 4)); s.near(x, w['N11'].value, .01); s.assertTrue(lo < x < hi)
class Money(Base):
    def test_against_plain_sql(s):
        w = s.v['Money_Lost']['Data']; g = {w.cell(r, 1).value: sum(c.value or 0 for c in w[r][3:3 + len(s.p.n.months)]) for r in range(2, 11)}; s.near(g['Customer Returns'], one('SELECT SUM(credit_net_inr) FROM customer_returns') / 1e5, .01); s.near(g['Material above Standard Price'], one('SELECT SUM(received_qty*(p.unit_price_inr-base_price_inr)) FROM purchase_orders p JOIN materials USING(material_id) WHERE received_date IS NOT NULL') / 1e5, .05)
        s.near(g['Breakdown Repairs'], one("SELECT SUM(total_cost_inr) FROM maintenance_orders WHERE order_type='BREAKDOWN'") / 1e5, .01)
    def test_ranked_from_large_to_small_in_any_month(s):
        if not shutil.which('soffice'): s.skipTest('LibreOffice is not here')
        lo = s.p.lo
        for m, g in zip((dt.date(2025, 6, 1), s.n.asof.replace(day=1)), recalc([(s.h / '7_mis' / 'Money_Lost.xlsx', [('Summary', 'D2', dt.datetime(m.year, m.month, 1))]) for m in (dt.date(2025, 6, 1), s.n.asof.replace(day=1))])):
            w = g['Summary']; x = [w.cell(r, 6).value for r in range(5, 14)]; s.assertEqual(x, sorted(x, reverse=True)); s.assertEqual(len({w.cell(r, 2).value for r in range(5, 14)}), 9); s.near(w['D14'].value, sum(l[4].get(m, 0) for l in lo), .01)
class Cash(Base):
    def test_only_what_was_known(s):
        """The forecast of a past day must not change when everything after that day is unknown."""
        a = D.Numbers(s.h); a.lock(False); a.cash_facts(); d = dt.date(2026, 6, 30); c = d.toordinal(); full = a.cash(d)[:2]; hide = lambda x: None if x and x > c else x; a.inv = [(i, k, x, b, hide(e), g, [z for z in cr if z[0] <= c]) for i, k, x, b, e, g, cr in a.inv if x <= c]; a.ord = [(k, x, r, hide(p), hide(q), v) for k, x, r, p, q, v in a.ord if x <= c]; a.po = [(i, u, t, x, p, hide(r), hide(b), hide(e), v, n) for i, u, t, x, p, r, b, e, v, n in a.po if x <= c]; cut = a.cash(d)[:2]; a.close()
        for x, y in zip(full, cut): [s.near(p, q, 1e-6, k) for k in x for p, q in zip(x[k], y[k])]
    def test_open_invoices_are_shared_out_in_full(s): I = s.n; I.cash_facts(); i, _, _ = I.cash(I.asof, 60); s.near(sum(i['inv']), I.v('jar', I.asof, I.asof), .05)
    def test_better_than_a_simple_guess(s):
        """Against the plain rule: the next 13 weeks bring the same as the last 13."""
        T = s.n.cash_test(); ours = sum(abs(sum(i) - sum(a)) for _, i, a, _, _ in T); plain = sum(abs(sum(s.n.cash_actual(d - dt.timedelta(91))[0]) - sum(a)) for d, _, a, _, _ in T); print(f'  cash in: our miss {ours / len(T):.0f} lakh, plain rule {plain / len(T):.0f}'); s.assertLess(ours, plain)
    def test_running_total(s):
        w = s.v['Cash_Forecast']['13 Weeks']; r = {w.cell(i, 1).value: i for i in range(1, 32)}; s.near(sum(w.cell(r['Net for the Week'], c).value for c in range(2, 15)), w.cell(r['Running Total'], 14).value, .01); s.near(sum(w.cell(r['Invoices Sent'], c).value for c in range(2, 15)), w.cell(r['Invoices Sent'], 15).value, .01)
class WhatIf(Base):
    def test_no_change_is_today(s): z = s.p.z; r = s.p.case(z, [0.0] * 21); s.near(r[8], sum(s.n.L('Lei', m) for m in z['months']), .05)
    def test_typed_cases_in_the_file(s):
        if not shutil.which('soffice'): s.skipTest('LibreOffice is not here')
        import random; q = random.Random(4); x = [round(q.uniform(-9, 9), 1) for _ in range(21)]; w = s.fo['What_If']['Cases']; rows = [r for r in range(5, 40) if w.cell(r, 2).value in ('%', 'points', 'days')]; g = recalc([(s.h / '7_mis' / 'What_If.xlsx', [('Cases', f'D{r}', v) for r, v in zip(rows, x)])])[0]['Cases']; a = next(r for r in range(28, 40) if g.cell(r, 1).value == 'Revenue'); s.assertEqual(len(rows), 21); [s.near(g.cell(a + i, 4).value, v, .01, i) for i, v in enumerate(s.p.case(s.p.z, x))]
class Typing(Base):
    def test_typing_is_kept_and_judged(s):
        """Bank balance, a case and a decision are typed, then the next morning run makes the files again."""
        h = home(); W.Plan(h).run(); d = h / '7_mis'; f = lambda n: openpyxl.load_workbook(d / n)
        w = f('Cash_Forecast.xlsx'); w['13 Weeks']['B6'].value = 412.5; w.save(d / 'Cash_Forecast.xlsx'); w = f('What_If.xlsx'); w['Cases']['D4'].value = 'My case'; w['Cases']['D6'].value = 7; w.save(d / 'What_If.xlsx')
        w = f('Decision_Log.xlsx'); x = w['Decisions']; a = dt.date(2026, 6, 1); [x.cell(9, c).__setattr__('value', v) for c, v in zip(range(2, 9), ['Chase late payers weekly', 'Finance', 'Running', 'Batch Yield, %', dt.datetime(2026, 6, 1), 40, dt.datetime(2026, 12, 1)])]; w.save(d / 'Decision_Log.xlsx'); s.assertNotIn('FAILED', W.Plan(h).run())
        v = lambda n: openpyxl.load_workbook(d / n, data_only=True); w = v('Cash_Forecast.xlsx')['13 Weeks']; s.assertEqual(w['B6'].value, 412.5); s.assertIn('Closing Cash', [w.cell(r, 1).value for r in range(1, 32)]); w = v('What_If.xlsx')['Cases']; s.assertEqual((w['D4'].value, w['D6'].value), ('My case', 7)); w = v('Decision_Log.xlsx')['Decisions']; r = [c.value for c in w[9]]; s.assertEqual(r[1:5], ['Chase late payers weekly', 'Finance', 'Running', 'Batch Yield, %']); s.assertEqual(r[5].date(), a); y = lambda p, q: one("SELECT SUM(packed_tablets)*100.0/SUM(theoretical_tablets) FROM batches WHERE packed_tablets IS NOT NULL AND date(qa_decision_at) BETWEEN ? AND ?", p, q); s.near(r[8], y('2026-03-03', '2026-05-31'), .01); s.near(r[9], y('2026-06-01', s.n.asof.isoformat()), .01); s.near(r[10], r[9] - r[8], .001); s.assertIsInstance(r[11], float); s.assertTrue((d / 'archive' / 'Decision_Log_before.xlsx').exists())
    def test_open_in_excel(s): h = home(); W.Plan(h).run(); (h / '7_mis' / '~$Decision_Log.xlsx').write_text(''); s.assertIn('left alone: Decision_Log', W.Plan(h).run())
    def test_a_file_that_cannot_be_read_is_not_replaced(s): h = home(); W.Plan(h).run(); p = h / '7_mis' / 'Decision_Log.xlsx'; p.write_bytes(b'broken'); m = W.Plan(h); s.assertIn('FAILED: Decision_Log', m.run()); s.assertEqual(p.read_bytes(), b'broken'); s.assertEqual(len(list((h / '7_mis').glob('building_*'))), 0); s.assertEqual(json.loads((h / '7_mis' / 'plan_status.json').read_text())['result'], 'FAILED')
class Locked(Base):
    def test_closed_months_do_not_move(s):
        h = home(copy=True); W.Plan(h).run(); c = sqlite3.connect(h / '5_master' / 'master.db'); c.execute("UPDATE dispatches SET revenue_inr=revenue_inr+500000 WHERE dispatch_line_id=(SELECT MIN(dispatch_line_id) FROM dispatches WHERE dispatch_date LIKE '2026-10%')"); c.commit(); c.close(); W.Plan(h).run()
        w = openpyxl.load_workbook(h / '7_mis' / 'Profit_Analysis.xlsx', data_only=True); r = [[c.value for c in x] for x in w['Late Entries'].iter_rows(min_row=5)]; e = next(x for x in r if x[1] == 'Revenue'); s.assertEqual(e[0].date(), dt.date(2026, 10, 1)); s.near(e[4], 5, .001); s.near(w['Year End']['H6'].value, s.v['Profit_Analysis']['Year End']['H6'].value, .001)
class OpenRepair(Base):
    def test_a_repair_still_open_at_midnight(s):
        """An open repair has no finish date and no final cost. The files must still be made."""
        h = home(copy=True); c = sqlite3.connect(h / '5_master' / 'master.db')
        c.execute("UPDATE maintenance_orders SET finished_at=NULL, status='OPEN' WHERE rowid=(SELECT MAX(rowid) FROM maintenance_orders WHERE order_type='BREAKDOWN')"); c.commit(); c.close()
        s.assertNotIn('FAILED', W.Plan(h).run())
class Actions(Base):
    def test_short_and_dated(s): w = s.v['Action_List']['Action List']; r = [[c.value for c in x] for x in w.iter_rows(min_row=5)]; s.assertLessEqual(len(r), 10); s.assertTrue(all(x[7].date() > s.n.asof and x[7].weekday() != 6 for x in r)); s.assertTrue(all(x[2] and x[6] for x in r))
    def test_quiet_unless_something_moves(s): f = s.n.flags_past(); print(f'  flags in the last 52 weeks: {sum(f)}, {sum(f) / 52:.1f} a week from {len(s.n.WATCH)} figures'); s.assertLess(sum(f) / 52, 2)
    def test_advice_fits_where_the_batch_is(s):
        """Before packing a test can save the packing cost. After packing the list must not say so any more."""
        h = home(); n = D.Numbers(h); n.lock()
        alarm = dict(kind='BATCH', item='B-BEFORE', risk_pct=70.0, usual_pct=1.0, worth_inr=40000.0)
        lab = [dict(batch='B-AFTER', packed=True, fail_pct=70.0, usual_pct=1.0), dict(batch='B-FINE', packed=True, fail_pct=2.0, usual_pct=1.0), dict(batch='B-BEFORE', packed=False, fail_pct=70.0, usual_pct=1.0)]
        (h / '6_analysis' / 'today.json').write_text(json.dumps(dict(data_until=f'{n.asof} 23:59', alarms=[alarm], lab=lab, stock=[])))
        n.set['actions_on_the_page'] = 99
        found = [r['what'] for r in n.actions() if 'B-' in r['what']]
        s.assertEqual(sorted(found), ['Test batch B-AFTER first in the laboratory', 'Test batch B-BEFORE before packing'])
    def test_a_real_jump_is_seen(s): lo, hi = s.n.limits([10, 11, 9, 10, 12, 10, 9, 11] * 3); s.assertTrue(lo < 9 and 12 < hi < 17)
class Plain(Base):
    def test_a_plant_without_the_sales_files(s):
        h = home(copy=True); c = sqlite3.connect(h / '5_master' / 'master.db'); [c.execute(f'DROP TABLE {t}') for t in ('customer_invoices', 'customer_receipts', 'customer_returns', 'invoice_lines', 'sales_orders', 'sales_enquiries', 'supplier_payments', 'capacity_daily', 'marketing_spend')]; c.commit(); c.close(); m = W.Plan(h); t = m.run(); s.assertNotIn('FAILED', t); s.assertIn('4 files', t)
if __name__ == '__main__': unittest.main(argv=['x'])
