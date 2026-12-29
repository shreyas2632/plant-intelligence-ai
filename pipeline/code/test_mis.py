#!/usr/bin/env python3
"""Tests for Daily_MIS.xlsx and Monthly_MIS.xlsx. Run: python3 code/test_mis.py  (reads 5_master/master.db, or give another master.db as first argument)"""
import datetime as dt, json, os, re, shutil, sqlite3, subprocess, sys, tempfile, time, unittest, warnings
from pathlib import Path
warnings.filterwarnings('ignore'); HERE = Path(__file__).resolve().parent; sys.path.insert(0, str(HERE)); import mis, openpyxl
DB = Path(sys.argv[1]) if len(sys.argv) > 1 else HERE.parent / '5_master' / 'master.db'; D = dt.date; SHEETS = ['Summary', 'Operations', 'Quality', 'Engineering', 'Utilities', 'Manpower', 'Procurement', 'Stock', 'Sales', 'Sales & Cash', 'Safety', 'Environment', 'Finance']
def again(src, day=None):
    """The workbook with every stored value removed, another date typed in, and worked out again by LibreOffice."""
    d = Path(tempfile.mkdtemp()); w = openpyxl.load_workbook(src)
    if day: w['Summary']['G1'].value = dt.datetime(day.year, day.month, day.day)
    w.save(d / 'x.xlsx'); subprocess.run(['soffice', '--headless', '--convert-to', 'xlsx', '--outdir', str(d / 'o'), str(d / 'x.xlsx')], capture_output=True, timeout=300); return openpyxl.load_workbook(d / 'o' / 'x.xlsx', data_only=True)
BUSINESS = sqlite3.connect(DB).execute("SELECT COUNT(*) FROM sqlite_master WHERE name='customer_invoices'").fetchone()[0] and sqlite3.connect(DB).execute('SELECT COUNT(*) FROM customer_invoices').fetchone()[0]      # an older plant has no sales and cash files
class Base(unittest.TestCase):
    @classmethod
    def setUpClass(k):
        if hasattr(Base, 'm'): return
        Base.home = k.make(); Base.m = mis.Mis(Base.home); Base.m.run(); Base.dir = Base.home / '7_mis'; Base.v = {x: openpyxl.load_workbook(Base.dir / f, data_only=True) for x, f in mis.Mis.FILES.items()}; Base.f = {x: openpyxl.load_workbook(Base.dir / f) for x, f in mis.Mis.FILES.items()}
    @staticmethod
    def make(copy=False): h = Path(tempfile.mkdtemp()); (h / '5_master').mkdir(); (shutil.copy if copy else lambda a, b: Path(b).symlink_to(Path(a).resolve()))(DB, h / '5_master' / 'master.db'); return h
    def one(s, sql, *a): return sqlite3.connect(DB).execute(sql, a).fetchone()[0] or 0
    def at(s, kind, sheet, section, name, col):
        """Finds a figure the way a reader does: sheet, section, line, column heading."""
        w = s.v[kind][sheet]; c = next(c for c in range(4, w.max_column + 1) if col in (w.cell(3, c).value, w.cell(3, c).value.date() if isinstance(w.cell(3, c).value, dt.datetime) else None)); on = False
        for r in range(8, w.max_row + 1):
            t = str(w.cell(r, 1).value)
            if t.isalpha() and t != 'None': on = w.cell(r, 2).value == section
            elif on and w.cell(r, 2).value == name: return w.cell(r, c).value
        raise KeyError((sheet, section, name))
class Numbers(Base):
    def test_all_checks_pass(s): s.assertEqual([c[0] for c in s.m.check if not c[4]], []); s.assertEqual(len(s.m.check), 31 if BUSINESS else 25)
    def test_batch_packed_twice_counts_once(s):
        q = sqlite3.connect(DB).execute("SELECT substr(f,1,7), SUM(b.packed_tablets)/1e5, COUNT(*) FROM (SELECT batch_id, MAX(finished_at) f, SUM(finished_at IS NULL) n FROM packaging_operations GROUP BY 1) JOIN batches b USING(batch_id) WHERE n=0 GROUP BY 1").fetchall(); s.assertGreater(s.one('SELECT COUNT(*)-COUNT(DISTINCT batch_id) FROM packaging_operations'), 5); s.assertGreater(len(q), 30)
        for m, tablets, batches in q: a = dt.date.fromisoformat(m + '-01'); e = min(mis.month_end(a), s.m.asof); s.assertAlmostEqual(s.m.value('packed', a, e), tablets, 4, m); s.assertEqual(s.m.value('bpk', a, e), batches, m)
    def test_a_day_against_plain_sql(s):
        d = s.m.asof.replace(day=10); q = d.isoformat() + '%'; g = lambda *k: s.at('D', *k, d)
        s.assertAlmostEqual(g('Operations', 'Stage-wise Output', 'Compression'), s.one("SELECT SUM(output_qty) FROM batch_steps WHERE process_stage='COMPRESSION' AND finished_at LIKE ?", q) / 1e5, 5); s.assertEqual(g('Quality', 'Quality Assurance', 'Total Deviations'), s.one('SELECT COUNT(*) FROM deviations WHERE raised_at LIKE ?', q)); s.assertEqual(g('Manpower', 'Present', 'Quality Control'), s.one("SELECT COUNT(*) FROM shift_attendance WHERE department='Quality Control' AND attendance_status='PRESENT' AND work_date LIKE ?", q))
        s.assertAlmostEqual(g('Procurement', 'Vendor Payments', 'Payments Made'), s.one('SELECT SUM(invoice_amount_inr) FROM purchase_orders WHERE payment_date LIKE ?', q) / 1e5, 5); s.assertAlmostEqual(g('Stock', 'Finished Goods Stock (Closing)', 'Finished Goods Value'), s.one('SELECT SUM(value_inr) FROM inventory_movements WHERE product_id IS NOT NULL AND date(posted_at)<=?', d.isoformat()) / 1e5, 4)
    def test_a_month_against_plain_sql(s):
        g = lambda *k: s.at('M', *k, D(2026, 10, 1)); s.assertAlmostEqual(g('Finance', 'Total Cost against Budget', 'Total Cost'), s.one("SELECT SUM(CAST(actual_inr AS REAL)) FROM monthly_costs WHERE month_start LIKE '2026-10%'") / 1e5, 3); s.assertAlmostEqual(g('Finance', 'Total Cost against Budget', 'Budget'), s.one("SELECT SUM(CAST(budget_inr AS REAL)) FROM monthly_costs WHERE month_start LIKE '2026-10%'") / 1e5, 3)
        s.assertAlmostEqual(g('Quality', 'Batch Disposition', 'Right First Time'), 100 * s.one("SELECT AVG(batch_status='RELEASED' AND rework_count=0) FROM batches WHERE qa_decision_at LIKE '2026-10%'"), 6); s.assertAlmostEqual(g('Procurement', 'Vendor Performance', 'On-Time Delivery'), 100 * s.one("SELECT AVG(received_date<=promised_date) FROM purchase_orders WHERE received_date LIKE '2026-10%'"), 6); s.assertAlmostEqual(g('Sales', 'Market', 'Export'), s.one("SELECT SUM(revenue_inr) FROM dispatches JOIN customers USING(customer_id) WHERE region<>'DOMESTIC' AND dispatch_date LIKE '2026-10%'") / 1e5, 5)
    def test_closing_figures_against_lists(s): a = s.m.asof; s.assertEqual(s.m.value('und', a, a), s.one("SELECT COUNT(*) FROM batches WHERE batch_status='UNDER TEST' AND batch_id IN (SELECT batch_id FROM packaging_operations GROUP BY 1 HAVING SUM(finished_at IS NULL)=0)")); s.assertEqual(s.m.value('opn', a, a), s.one("SELECT COUNT(*) FROM purchase_orders WHERE order_status='OPEN'")); s.assertEqual(s.m.value('wip', a, a), s.one("SELECT COUNT(*) FROM production_orders WHERE order_status='IN PROCESS'")); s.assertEqual(s.m.value('cop', a, a), s.one("SELECT COUNT(*) FROM capas WHERE capa_status='OPEN'"))
    def test_sales_and_cash_against_plain_sql(s):
        if not BUSINESS: s.skipTest('no sales and cash files')
        a = s.m.asof; m = a.replace(day=1).isoformat(); g = lambda sec, n, c='MTD': s.at('D', 'Sales & Cash', sec, n, c); s.assertEqual(g('Order Book', 'Orders Received'), s.one('SELECT COUNT(*) FROM sales_orders WHERE order_date>=?', m)); s.assertAlmostEqual(g('Order Book', 'Open Order Value (Closing)'), s.one("SELECT SUM(order_value_inr) FROM sales_orders WHERE sales_order_status='OPEN'") / 1e5, 4); s.assertAlmostEqual(g('Enquiries', 'Win Rate'), 100 * s.one("SELECT AVG(outcome='WON') FROM sales_enquiries WHERE closed_on>=?", m), 5)
        s.assertAlmostEqual(g('Owed by Customers (Closing)', 'Total Owed'), s.one('SELECT SUM(open_inr) FROM v_receivables') / 1e5, 4); s.assertAlmostEqual(g('Overdue (Closing)', 'Total Overdue'), s.one('SELECT SUM(open_inr) FROM v_receivables WHERE date(due_date)<?', a.isoformat()) / 1e5, 4); s.assertAlmostEqual(g('Cash', 'Average Days to Pay'), s.one('SELECT AVG(julianday(date(paid_on))-julianday(date(invoice_date))) FROM customer_invoices WHERE paid_on>=?', m), 5); s.assertAlmostEqual(g('Marketing', 'Marketing Spend'), s.one('SELECT SUM(amount_inr) FROM marketing_spend WHERE spent_on>=?', m) / 1e5, 4)
    def test_overdue_by_age_on_old_days(s):
        if not BUSINESS: s.skipTest('no sales and cash files')
        for d in (D(2025, 3, 31), D(2025, 11, 14), D(2026, 8, 31)):
            for k, lo, hi in (('jl1', 1, 30), ('jl2', 31, 60), ('jl3', 61, 9999)): s.assertAlmostEqual(s.m.value(k, d, d), s.one('SELECT SUM(i.gross_inr-COALESCE((SELECT SUM(credit_gross_inr) FROM customer_returns JOIN invoice_lines l USING(invoice_line_id) WHERE l.invoice_id=i.invoice_id),0)) FROM customer_invoices i WHERE (paid_on IS NULL OR date(paid_on)>?1) AND julianday(?1)-julianday(date(due_date)) BETWEEN ?2 AND ?3', d.isoformat(), lo, hi) / 1e5, 4, (d, k))
    def test_a_plant_without_these_files_still_works(s):
        h = s.make(copy=True); c = sqlite3.connect(h / '5_master/master.db'); c.execute('PRAGMA foreign_keys=OFF'); [c.execute(f'DROP {k} IF EXISTS {n}') for k, n in [('VIEW', v) for v in ('v_order_book', 'v_receivables', 'v_ledger_balance', 'v_campaign_results')] + [('TABLE', t) for t in ('customer_returns', 'customer_receipts', 'supplier_payments', 'journal_entries', 'invoice_lines', 'customer_invoices', 'sales_enquiries', 'sales_orders', 'marketing_spend')]]; c.commit(); c.close(); s.assertIn('25 of 25 checks passed', mis.Mis(h).run())
    def test_a_file_that_is_late_is_not_a_wrong_total(s):
        if not BUSINESS: s.skipTest('no sales and cash files')
        h = s.make(copy=True); c = sqlite3.connect(h / '5_master/master.db'); c.execute('PRAGMA foreign_keys=OFF'); a = s.m.asof; q = (a - dt.timedelta(days=1)).isoformat(); c.execute("DELETE FROM data_quality_daily WHERE source='sap_ledger'"); c.execute("INSERT INTO data_quality_daily(source,data_day) VALUES('sap_ledger',?)", (q,)); c.execute('DELETE FROM journal_entries WHERE date(posted_on)>?', (q,)); c.commit(); c.close(); s.assertIn('31 of 31 checks passed', mis.Mis(h).run())
    def test_daily_and_monthly_agree(s):
        for sh, sec in mis.S:
            for t, lines in sec:
                for x in lines:
                    if len(x) > 7: continue
                    n = x[1] if x[1] != 'Plan Achieved (Cum.)' else 'Plan Achieved'; a, b = s.at('D', sh, t, x[1], 'MTD'), s.at('M', sh, t, n, 'Month'); s.assertEqual(a, b, x[1]); s.assertEqual(s.at('D', sh, t, x[1], 'YTD'), s.at('M', sh, t, n, 'YTD'), x[1])
    def test_days_add_up_to_the_month(s):
        for k, x in mis.ITEM.items():
            if k in s.m.v and k not in s.m.balance and len(x) < 8: sh, t = next((a, b) for a, sec in mis.S for b, l in sec if x in l); s.assertAlmostEqual(sum(s.at('D', sh, t, x[1], s.m.asof.replace(day=i)) or 0 for i in range(1, s.m.asof.day + 1)), s.at('D', sh, t, x[1], 'MTD'), 4, x[1])
    def test_budget_never_meets_a_part_of_a_month(s):
        k = ('Finance', 'Total Cost against Budget'); done = month_done = [m for m, v in zip(s.m.days, s.m.v['me']) if v]; fy = [m for m in done if m >= mis.fy_start(s.m.asof)]; s.assertAlmostEqual(s.at('M', *k, 'Budget', 'YTD'), sum(s.one('SELECT SUM(CAST(budget_inr AS REAL)) FROM monthly_costs WHERE date(month_start)=?', m.replace(day=1).isoformat()) for m in fy) / 1e5, 3)
        if s.m.asof != mis.month_end(s.m.asof): s.assertIn(s.at('M', *k, 'Total Cost', 'Month LY'), (None, '')); s.assertIn(s.at('M', *k, 'Over / (Under) Budget', 'Month'), (None, ''))
        s.assertLess(abs(s.m.value('bvp', mis.fy_start(D(2025, 12, 21)), D(2025, 12, 21))), 3)
class File(Base):
    def test_two_files_with_the_same_sheets(s): [s.assertEqual([(w.title, w.sheet_state) for w in s.f[k]], [(n, 'visible') for n in SHEETS] + [('Data', 'hidden')]) for k in 'DM']
    def test_dates_run_across(s):
        w = s.v['D']['Operations']; a = s.m.asof; s.assertEqual([w.cell(3, c).value for c in range(1, 8)], ['S.No', 'Particulars', 'UOM', 'FTD', 'MTD', 'LMTD', 'YTD']); s.assertEqual([w.cell(3, 7 + i).value.date() for i in range(1, 29)], [a.replace(day=i) for i in range(1, 29)]); m = s.v['M']['Finance']; s.assertEqual([m.cell(3, 8 + i).value.month for i in range(12)], [4, 5, 6, 7, 8, 9, 10, 11, 12, 1, 2, 3])
    def test_title_only(s):
        for k in 'DM':
            for w in s.f[k].worksheets[:11]: s.assertEqual([c.value for c in w[1] if isinstance(c.value, str) and c.value[0] != '='], ['PLANT MIS', 'Date' if k == 'D' else 'Month']); t = ' '.join(str(c.value) for r in w.iter_rows() for c in r if isinstance(c.value, str) and c.value[0] != '=').lower(); [s.assertNotIn(x, t) for x in ('status', 'attention', 'target')]
    def test_summary_is_linked_to_the_sheets(s): w = s.f['D']['Summary']; s.assertEqual(sum(bool(re.match(r"=([A-Z][a-z]+|'Sales & Cash')!", str(c.value))) for r in w.iter_rows(min_row=8) for c in r), 35 * sum(1 for _, i in mis.SUMMARY for k in i if len(mis.ITEM[k]) < 8))
    def test_no_errors_no_person(s):
        for k in 'DM':
            for w in s.v[k]:
                for r in w.iter_rows(values_only=True):
                    for v in r: s.assertFalse(isinstance(v, str) and (v.startswith('#') or re.search(r'EMP-\d', v)), (w.title, v))
    def test_print_footer(s): [s.assertIn('Synthetic', s.f[k][n].oddFooter.left.text) for k in 'DM' for n in SHEETS]
    def test_another_date_in_a_second_program(s):
        """Every visible cell, on the newest day and after typing another date, against a file made as if that date were today."""
        if not shutil.which('soffice'): s.skipTest('LibreOffice is not here')
        for kind, day in (('D', None), ('M', None), ('D', D(2026, 3, 31)), ('D', D(2025, 10, 15)), ('M', D(2026, 3, 31)), ('M', D(2025, 6, 30))):
            got = again(s.dir / mis.Mis.FILES[kind], day and (day if kind == 'D' else day.replace(day=1))); want = s.v[kind]
            if day: m = mis.Mis(s.home); m.until = day; m.read(); m.formulas = 0; p = Path(tempfile.mkdtemp()) / 'w.xlsx'; m.build(kind, p); want = openpyxl.load_workbook(p, data_only=True)
            for n in SHEETS:
                for r in want[n].iter_rows(min_row=8, min_col=4):
                    for c in r: x, y = c.value, got[n][c.coordinate].value; x, y = [None if z == '' else z for z in (x, y)]; s.assertTrue(x == y or (isinstance(x, (int, float)) and isinstance(y, (int, float)) and abs(x - y) <= max(1e-5, abs(x) * 1e-6)), (kind, day, n, c.coordinate, x, y))
class Faults(Base):
    def test_first_and_last_days(s):
        for d in (D(2026, 4, 1), D(2026, 3, 31), D(2024, 4, 1), D(2026, 2, 28)):
            m = mis.Mis(s.make()); m.until = d; m.dir.mkdir(); m.formulas = 0; m.read(); [m.build(k, m.dir / f) for k, f in m.FILES.items()]; s.assertEqual(m.days[-1], d)
    def test_open_in_excel_leaves_both_alone(s):
        h = s.make(); mis.Mis(h).run(); p = [h / '7_mis' / f for f in mis.Mis.FILES.values()]; t = [x.stat().st_mtime_ns for x in p]; k = h / '7_mis' / '~$Monthly_MIS.xlsx'; k.write_text(''); s.assertIn('Monthly_MIS.xlsx is open', mis.Mis(h).run()); s.assertEqual([x.stat().st_mtime_ns for x in p], t); os.utime(k, (time.time() - 2 * 86400,) * 2); s.assertIn('checks passed', mis.Mis(h).run()); s.assertEqual(len(list((h / '7_mis' / 'archive').glob('*.xlsx'))), 2)
    def test_a_fault_keeps_the_old_files_and_is_reported(s):
        h = s.make(); mis.Mis(h).run(); p = [h / '7_mis' / f for f in mis.Mis.FILES.values()]; old = [x.read_bytes() for x in p]; q = h / '5_master' / 'master.db'; q.unlink(); q.write_text('not a database'); s.assertEqual(mis.main(['--home', str(h), 'run']), 1); s.assertEqual([x.read_bytes() for x in p], old)
        import intake as I; i = I.Intake.__new__(I.Intake); i.home = h; s.assertEqual([x['state'] for x in i.questions(D(2026, 12, 22))], ['MIS FAILED'])
    def test_totals_that_do_not_agree_are_reported(s): h = s.make(copy=True); c = sqlite3.connect(h / '5_master' / 'master.db'); c.execute('UPDATE dispatches SET revenue_inr=revenue_inr+5000 WHERE dispatch_line_id=(SELECT MIN(dispatch_line_id) FROM dispatches)'); c.commit(); c.close(); s.assertIn('FAILED: Revenue', mis.Mis(h).run()); s.assertEqual(json.loads((h / '7_mis' / 'status.json').read_text())['result'], 'CHECK FAILED')
    def test_works_without_an_installed_xlsxwriter(s): r = subprocess.run([sys.executable, '-c', f"import sys\nclass No:\n def find_spec(s, n, p=None, t=None):\n  if n=='xlsxwriter' and not any('vendor' in x for x in sys.path): raise ImportError(n)\nsys.meta_path.insert(0, No()); sys.path.insert(0, {str(HERE)!r}); import mis; print(mis.xlsxwriter.__file__)"], capture_output=True, text=True); s.assertIn('vendor', r.stdout, r.stderr)
if __name__ == '__main__': unittest.main(argv=['x'])
