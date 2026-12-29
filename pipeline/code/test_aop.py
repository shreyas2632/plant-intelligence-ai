#!/usr/bin/env python3
"""Tests for the Annual Operating Plan. Run: python3 code/test_aop.py  (reads 5_master/master.db, or give another master.db as first argument)"""
import datetime as dt, json, random, shutil, sqlite3, sys, tempfile, unittest, warnings
from pathlib import Path
warnings.filterwarnings('ignore'); HERE = Path(__file__).resolve().parent; sys.path.insert(0, str(HERE)); ARG = sys.argv[:]; import test_plan as T, aop as A, mis as M, plan_data as D, openpyxl
from test_plan import home, one, recalc
def aop(h, now=None): a = A.Aop(h, now); return a, a.run()
def typed(p, cells):
    w = openpyxl.load_workbook(p); [w[s].__getitem__(c).__setattr__('value', v) for (s, c), v in cells.items()]; w.save(p)
class Base(unittest.TestCase):
    @classmethod
    def setUpClass(k):
        if hasattr(Base, 'h'): return
        Base.h = home(); Base.a, Base.say = aop(Base.h); Base.p = Base.h / '7_mis' / Base.a.file; Base.j = json.loads(next((Base.h / '7_mis').glob('aop_2*.json')).read_text()); Base.v = openpyxl.load_workbook(Base.p, data_only=True); Base.f = openpyxl.load_workbook(Base.p)
    def near(s, a, b, tol=2e-3, m=None): s.assertLessEqual(abs(a - b), max(tol, abs(a) * 1e-5), m or (a, b))
    def row(s, sheet, name, c=17, w=None): w = (w or s.v)[sheet]; return next(w.cell(r, c).value for r in range(5, w.max_row + 1) if name in (w.cell(r, 1).value, w.cell(r, 2).value))
    def same(s, p, g):
        """Every formula of file p against the values LibreOffice got."""
        f, v, n = openpyxl.load_workbook(p), openpyxl.load_workbook(p, data_only=True), 0
        for x in f:
            for r in x.iter_rows():
                for c in r:
                    if isinstance(c.value, str) and c.value.startswith('='):
                        a, b = [None if z == '' else (z - dt.datetime(1899, 12, 30)).days if isinstance(z, dt.datetime) else z for z in (v[x.title][c.coordinate].value, g[x.title][c.coordinate].value)]; n += 1
                        if isinstance(a, (int, float)) and isinstance(b, (int, float)): s.near(a, b, m=(x.title, c.coordinate, a, b))
                        else: s.assertEqual(a, b, (x.title, c.coordinate, c.value[:90]))
        return n
class Plan(Base):
    def test_made_and_checked(s): s.assertIn('draft', s.say); s.assertNotIn('FAILED', s.say); s.assertGreaterEqual(len(s.a.checks), 8); s.assertEqual([c[0] for c in s.a.checks if not c[3]], []); s.assertEqual([w.title for w in s.f if w.sheet_state == 'visible'], [n for n, _ in A.Aop.SHEETS])
    def test_no_errors_no_long_text(s): [s.assertFalse(isinstance(v, str) and (v.startswith('#') or '\u2014' in v or len(v) > 110), (w.title, v)) for w in s.v for r in w.iter_rows(values_only=True) for v in r]
    def test_a_second_program_agrees(s):
        if not shutil.which('soffice'): s.skipTest('LibreOffice is not here')
        s.assertGreater(s.same(s.p, recalc([(s.p, [])])[0]), 2000)
    def test_any_numbers_typed(s):
        """Random numbers in every yellow cell: the formulas in the file and the Python plan must still give the same."""
        if not shutil.which('soffice'): s.skipTest('LibreOffice is not here')
        q = random.Random(7); h = home(); a, _ = aop(h); p = h / '7_mis' / a.file; w = openpyxl.load_workbook(p); c = {}
        for r in range(8, w['Assumptions'].max_row + 1):
            t = w['Assumptions'].cell(r, 4).value
            if isinstance(t, (int, float)): c['Assumptions', f'E{r}'] = round(t + q.uniform(-2, 2), 1) if t > 6 or t == 0 else round(t + q.uniform(-1, 3), 1)
        for r in range(5, 5 + len(a.I)): c['Initiatives', f'C{r}'] = 'Yes'; c['Initiatives', f'D{r}'] = dt.datetime(2027, q.randint(4, 12), 1); c['Initiatives', f'E{r}'] = round(q.random(), 2)
        for r in (5, 6, 9): c['Capex', f'A{r}'] = 'Machine'; c['Capex', f'C{r}'] = q.randint(10, 200); c['Capex', f'D{r}'] = dt.datetime(2027, q.randint(4, 12), 1); c['Capex', f'E{r}'] = q.randint(5, 15)
        c['Manpower', 'C5'] = 3; c['Manpower', 'C7'] = -2; before = a.L['ei'][1].v; typed(p, c); b, say = aop(h); s.assertNotIn('FAILED', say); s.assertNotAlmostEqual(before, b.L['ei'][1].v, 0); s.same(p, recalc([(p, [])])[0]); w = openpyxl.load_workbook(p); s.assertEqual([w[x][y].value for x, y in c], [v for v in c.values()])
    def test_history_from_plain_sql(s):
        rev = one("SELECT SUM(revenue_inr) FROM dispatches WHERE date(dispatch_date) BETWEEN '2025-04-01' AND '2026-03-31'") / 1e5; s.near(s.row('P&L', 'Revenue', 3), rev, .01); s.near(s.row('Production Plan', 'Total Batches', 3), one("SELECT COUNT(DISTINCT batch_id) FROM packaging_operations p WHERE date(finished_at) BETWEEN '2025-04-01' AND '2026-03-31' AND NOT EXISTS (SELECT 1 FROM packaging_operations z WHERE z.batch_id=p.batch_id AND z.started_at>p.started_at)"), .01); s.near(s.row('Cost Plan', 'Salaries', 3), one("SELECT SUM(CAST(actual_inr AS REAL)) FROM monthly_costs WHERE cost_element='LABOUR' AND date(month_start) BETWEEN '2025-04-01' AND '2026-03-01'") / 1e5, .01)
    def test_outlook_is_the_year_end_of_profit_analysis(s): n = D.Numbers(s.h); n.lock(False); y = n.year_end(); s.near(s.row('P&L', 'EBIT', 4), sum(x[0] - x[1] - x[2] - x[3] for x in [y['actual'].get(m) or y['guess'][m] for m in y['months']]), .05); n.close()
    def test_quarters_and_months(s):
        w = s.v['Key Matrix']; r = {w.cell(i, 2).value: i for i in range(5, w.max_row + 1)}
        for k in ('Revenue', 'EBITDA', 'EBIT', 'Net Cash', 'Tablets Packed'): i = r[k]; m = [w.cell(i, c).value for c in range(6, 18)]; q = [w.cell(i, c).value for c in range(18, 22)]; [s.near(sum(m[3 * j:3 * j + 3]), q[j], .01, (k, j)) for j in range(4)]; s.near(sum(q), w.cell(i, 22).value, .01, k)
        s.near(w.cell(r['EBITDA %'], 18).value, w.cell(r['EBITDA'], 18).value / w.cell(r['Revenue'], 18).value, 1e-6)
    def test_calendar(s): w = s.v['Production Plan']; d = [w.cell(5, c).value for c in range(5, 17)]; off = [w.cell(6, c).value for c in range(5, 17)]; y = s.a.year; s.assertEqual([a + b + sum(dt.date(m.year, m.month, i).weekday() == 6 for i in range(1, M.month_end(m).day + 1)) for a, b, m in zip(d, off, D.months(y, 12))], [M.month_end(m).day for m in D.months(y, 12)]); s.assertLess(d[11], 22)
    def test_first_year_capex(s):
        h = home(); a, _ = aop(h); p = h / '7_mis' / a.file; d0 = a.L['dep'][1].v; net = a.cf['net'][1].v; typed(p, {('Capex', 'A5'): 'Coater', ('Capex', 'C5'): 120, ('Capex', 'D5'): dt.datetime(2027, 6, 1), ('Capex', 'E5'): 10}); b, _ = aop(h); s.near(b.L['dep'][1].v - d0, 9, 1e-6); s.near(b.cf['net'][1].v - net, -120, 1e-6)
class Approval(Base):
    def test_from_draft_to_budget(s):
        h = home(); a, _ = aop(h); p = h / '7_mis' / a.file; j = lambda: json.loads(next((h / '7_mis').glob('aop_2*.json')).read_text()); s.assertEqual((j()['status'], M.approved_plan(h)), ('Draft', {}))
        typed(p, {('Assumptions', 'E4'): 'Approved'}); _, say = aop(h); s.assertIn('Type a name', say); s.assertEqual(j()['status'], 'Draft')
        typed(p, {('Assumptions', 'E5'): 'Test Person'}); b, say = aop(h); s.assertIn('approved', say); x = j(); s.assertEqual((x['status'], x['approved_by']), ('Approved', 'Test Person')); plan = M.approved_plan(h); s.assertEqual(len(plan), 12); s.near(sum(sum(m['cost'].values()) / 1e5 + m['stock_change'] for m in plan.values()), b.L['R'][1].v - b.L['ei'][1].v, .01); s.near(sum(q['tablets'] * q['price'] / 1000 for m in plan.values() for q in m['sales'].values()) / 1e5, b.L['R'][1].v, .2)
        old = p.read_bytes(); _, say = aop(h); s.assertIn('is approved by Test Person', say); s.assertEqual(p.read_bytes(), old); typed(p, {('Assumptions', 'E4'): 'Draft'}); _, say = aop(h); s.assertIn('draft', say); s.assertEqual(M.approved_plan(h), {})
    def test_budget_files_carry_the_plan(s):
        """The budget file of April and the month-end file of April 2027, as finance would send them."""
        import deliver_day as V
        feed = next((x for x in (HERE.parent / 'feed', DB_HOME / 'feed') if (x / 'about.json').exists()), None)
        if not feed: s.skipTest('the feed is not here')
        h = home(); shutil.copytree(HERE.parent / 'settings', h / 'settings'); a, _ = aop(h); p = h / '7_mis' / a.file; src = V.Source(feed, h); day = dt.date(2027, 4, 1); usual = src.finance('finance_budget', day); typed(p, {('Assumptions', 'E4'): 'Approved', ('Assumptions', 'E5'): 'Test Person'}); aop(h); b = src.finance('finance_budget', day); plan = M.approved_plan(h)[day]
        s.assertNotEqual(list(usual['cost_budget'].budget_inr), list(b['cost_budget'].budget_inr)); s.assertEqual({e: float(x) for e, x in zip(b['cost_budget'].cost_element, b['cost_budget'].budget_inr)}, plan['cost']); s.near(b['sales_budget'].budget_revenue_inr.astype(float).sum() / 1e5, s_rev(M.approved_plan(h)), .01); s.assertEqual(list(usual['sales_budget'].columns), list(b['sales_budget'].columns)); c = src.finance('finance_close', dt.date(2027, 4, 30))['monthly_costs']; s.assertTrue(all(abs(float(x) - float(y) - float(z)) < .011 for x, y, z in zip(c.actual_inr, c.budget_inr, c.variance_inr))); s.assertEqual([float(x) for x in c.budget_inr], [plan['cost'][e] for e in c.cost_element]); s.assertEqual(float(src.finance('finance_budget', dt.date(2027, 1, 1))['cost_budget'].budget_inr.iloc[0]) > 0, True)
def s_rev(plan): return sum(round(q['tablets'] / 1000 * q['price'], 2) for m in plan.values() for q in m['sales'].values()) / 1e5
class Faults(Base):
    def test_open_in_excel(s): h = home(); a, _ = aop(h); (h / '7_mis' / f'~${a.file}').write_text(''); s.assertIn('open in Excel', aop(h)[1])
    def test_a_file_that_cannot_be_read_is_not_replaced(s): h = home(); a, _ = aop(h); p = h / '7_mis' / a.file; p.write_bytes(b'broken'); s.assertIn('FAILED', aop(h)[1]); s.assertEqual(p.read_bytes(), b'broken'); s.assertEqual(json.loads((h / '7_mis' / 'aop_status.json').read_text())['result'], 'FAILED')
    def test_a_plant_without_the_sales_files(s):
        h = home(copy=True); c = sqlite3.connect(h / '5_master' / 'master.db'); [c.execute(f'DROP TABLE {t}') for t in ('customer_invoices', 'customer_receipts', 'customer_returns', 'invoice_lines', 'sales_orders', 'sales_enquiries', 'supplier_payments', 'marketing_spend')]; c.commit(); c.close(); a, say = aop(h); s.assertNotIn('FAILED', say); s.assertIn('draft', say)
    def test_reminder_before_the_year_starts(s):
        n = D.Numbers(s.h); n.lock(False); n.watch = lambda: []; n.has_sales = False; t = lambda d: (setattr(n, 'asof', d), [r['what'] for r in n.actions() if 'Approve the plan' in r['what']])[1]; s.assertEqual(t(dt.date(2027, 1, 10)), []); s.assertEqual(t(dt.date(2027, 3, 1)), ['Approve the plan for 2027-28']); n.close()
DB_HOME = T.DB.resolve().parent.parent
if __name__ == '__main__': unittest.main(argv=['x'])
