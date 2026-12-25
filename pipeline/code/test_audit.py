#!/usr/bin/env python3
"""Tests for the audit files. Run: python3 code/test_audit.py [master.db]"""
import datetime as dt, json, re, shutil, sqlite3, sys, tempfile, unittest, warnings, zipfile
from pathlib import Path
warnings.filterwarnings('ignore'); HERE = Path(__file__).resolve().parent; sys.path.insert(0, str(HERE)); sys.dont_write_bytecode = True; import audit as A, audit_excel as X, openpyxl
DB = Path(sys.argv.pop(1)) if len(sys.argv) > 1 else HERE.parent / '5_master' / 'master.db'; D = dt.date; NOW = dt.datetime(2026, 12, 23, 12); R = (D(2026, 4, 1), D(2026, 11, 30)); Q = (D(2026, 7, 1), D(2026, 9, 30))
def home(copy=False): h = Path(tempfile.mkdtemp()); (h / '5_master').mkdir(); (h / 'settings').mkdir(); p = h / '5_master' / 'master.db'; shutil.copyfile(DB, p) if copy else p.symlink_to(DB.resolve()); return h
class Sets(unittest.TestCase):
    @classmethod
    def setUpClass(c): c.h = home(); c.text = A.Audit(c.h, NOW).run(*R); c.a = A.Audit(c.h, NOW); c.a.read(); c.d = c.a.folder(R); c.f = {n: c.a.path(c.d, n) for n in ['Index'] + [f for f, _ in A.FILES]}; c.w = {n: openpyxl.load_workbook(p, data_only=True) for n, p in c.f.items()}
    @classmethod
    def tearDownClass(c): shutil.rmtree(c.h, ignore_errors=True)
    def sql(s, q, *a): return sqlite3.connect(DB).execute(q, a).fetchone()[0]
    def column(s, f, sheet, name): w = s.w[f][sheet]; i = [c.value for c in w[5]].index(name); return [r[i].value for r in w.iter_rows(min_row=6) if r[0].value is not None]
    def test_seven_files(s): s.assertEqual(len(list(s.d.glob('*.xlsx'))), 7); s.assertIn('7 files', s.text)
    def test_whole_populations(s):
        for f, sh, c, q in (('Finance', 'Sales Register', 'Value INR', 'SELECT SUM(revenue_inr) FROM dispatches WHERE dispatch_date>=? AND dispatch_date<?'), ('Procurement', 'Purchase Orders', 'Order Value INR', 'SELECT SUM(order_value_inr) FROM purchase_orders WHERE order_date>=? AND order_date<?'), ('Inventory', 'Stock Ledger', 'Value INR', 'SELECT SUM(value_inr) FROM inventory_movements WHERE posted_at>=? AND posted_at<?'), ('Operations', 'Batch Register', 'Theoretical Tablets', 'SELECT SUM(theoretical_tablets) FROM batches WHERE manufactured_date>=? AND manufactured_date<?')):
            v = s.column(f, sh, c); s.assertAlmostEqual(sum(v), s.sql(q, '2026-04-01', '2026-12-01'), 0, sh); s.assertEqual(len(v), s.sql(re.sub(r'SUM\(\w+\)', 'COUNT(*)', q), '2026-04-01', '2026-12-01'))
    def test_no_record_twice(s):
        for f, sh in (('Finance', 'Sales Register'), ('Operations', 'Batch Register'), ('Operations', 'Process Steps'), ('Operations', 'Tablet Reconciliation'), ('Quality', 'Test Results'), ('Quality', 'Deviations'), ('Procurement', 'Purchase Orders'), ('Procurement', 'Goods Receipts'), ('Inventory', 'Material Issues'), ('Inventory', 'Material Stock')): v = [r[0].value for r in s.w[f][sh].iter_rows(min_row=6) if r[0].value]; s.assertEqual(len(v), len(set(v)), sh)
    def test_control_totals_and_ties(s):
        w = s.w['Index']; n = [r for r in w['Control Totals'].iter_rows(min_row=5, values_only=True) if r[0]]; s.assertEqual(len(n), len(A.REG) + len(A.LOGS)); s.assertTrue(all(r[6] == 0 and r[10] in (0, None) for r in n)); t = [r for r in w['Tie-Out'].iter_rows(min_row=5, values_only=True) if r[0]]; s.assertEqual(len(t), 12); s.assertTrue(all(r[5] == 0 for r in t))
    def test_payables_at_the_period_end(s):
        want = s.sql("SELECT SUM(invoice_amount_inr) FROM purchase_orders WHERE invoice_date<'2026-12-01' AND (payment_date IS NULL OR payment_date>='2026-12-01')"); s.assertAlmostEqual(sum(s.column('Procurement', 'Payables at Period End', 'Invoice INR')), want, 0); s.assertAlmostEqual(sum(sum(s.column('Procurement', 'Payables at Period End', c)) for c in ('Not Due', '1 to 30 Days', 'Over 30 Days')), want, 0)
    def test_nothing_unexplained_in_the_tablets(s): v = s.column('Operations', 'Tablet Reconciliation', 'Loss %'); s.assertGreaterEqual(min(v), 0); s.assertLess(max(v), 6)
    def test_exceptions_against_plain_sql(s):
        n = {r[0]: r[3] for r in s.w['Procurement']['Audit Tests'].iter_rows(min_row=5, values_only=True) if r[0]}; s.assertEqual(n['P-03'], s.sql("SELECT COUNT(*) FROM purchase_orders WHERE received_date>='2026-04-01' AND received_date<'2026-12-01' AND received_qty<ordered_qty")); q = {r[0]: r[3] for r in s.w['Quality']['Audit Tests'].iter_rows(min_row=5, values_only=True) if r[0]}; s.assertEqual(q['Q-05'], s.sql("SELECT COUNT(*) FROM batches WHERE batch_status='REJECTED' AND qa_decision_at>='2026-04-01' AND qa_decision_at<'2026-12-01'"))
        for f, _ in A.FILES: c = [r[0] for r in s.w[f]['Exceptions'].iter_rows(min_row=5, values_only=True) if r[0]]; s.assertTrue(all(c.count(r[0]) == r[3] for r in s.w[f]['Audit Tests'].iter_rows(min_row=5, values_only=True) if r[0]), f)
    def test_missing_documents_are_named(s): v = [(r[1], r[5]) for r in s.w['Index']['Request List'].iter_rows(min_row=5, values_only=True) if r[0]]; s.assertEqual(sum(x[1] == 'No' for x in v), len(A.ELSE)); s.assertIn(('General ledger and trial balance', 'No'), v)
    def test_labels_and_names(s):
        for f in s.f.values():
            z = zipfile.ZipFile(f); t = ' '.join(z.read(n).decode('utf-8', 'ignore') for n in z.namelist() if n.endswith('.xml')); s.assertIn('Synthetic data', t); s.assertIsNone(re.search(r'\(fictional\)|monthly_pay|GMP compliant|certified', t, re.I), f.name)
    def test_formulas_are_live(s): w = openpyxl.load_workbook(s.f['Procurement'])['Three-Way Match']; s.assertTrue(str(w['K6'].value).startswith('=')); s.assertTrue(str(w['J4'].value).startswith('='))
    def test_finished_set_is_kept_and_verified(s): s.assertIn('nothing new', A.Audit(s.h, NOW).run(*R)); s.assertEqual(A.Audit(s.h, NOW).verify(), (7, []))
class Rules(unittest.TestCase):
    def setUp(s): s.h = home()
    def tearDown(s): shutil.rmtree(s.h, ignore_errors=True)
    def test_open_month_is_refused(s):
        with s.assertRaises(RuntimeError): A.Audit(s.h, NOW).run(D(2026, 12, 1), D(2026, 12, 31))
    def test_a_quarter_and_a_changed_file(s): A.Audit(s.h, NOW).run(*Q); a = A.Audit(s.h, NOW); f = a.path(a.folder(Q), 'Finance'); s.assertIn('2026-07_to_2026-09', f.name); f.write_bytes(f.read_bytes() + b'x'); s.assertEqual(a.verify()[1], [f'2026-07_to_2026-09/{f.name}'])
    def test_answers_go_to_the_next_set(s):
        r1 = (R[0], D(2026, 10, 31)); A.Audit(s.h, NOW).run(*r1); a = A.Audit(s.h, NOW); p = a.path(a.folder(r1), 'Quality'); w = openpyxl.load_workbook(p); k = (w['Exceptions']['A5'].value, w['Exceptions']['C5'].value); w['Exceptions']['H5'].value = 'Closed with the vendor'; w.save(p); A.Audit(s.h, NOW).run(*R); v = {(r[0], r[2]): r[7] for r in openpyxl.load_workbook(a.path(a.folder(R), 'Quality'))['Exceptions'].iter_rows(min_row=5, values_only=True)}; s.assertEqual(v[k], 'Closed with the vendor')
    def test_a_wrong_total_stops_the_set(s):
        shutil.rmtree(s.h); s.h = home(True); c = sqlite3.connect(s.h / '5_master' / 'master.db'); c.execute("UPDATE material_consumption SET cost_inr=cost_inr+50000 WHERE consumption_id=(SELECT MAX(consumption_id) FROM material_consumption WHERE issued_at<'2026-11-01')"); c.commit(); c.close(); s.assertEqual(A.main(['--home', str(s.h), '--now', '2026-12-23T12:00', 'run', '--from', '2026-04-01', '--to', '2026-11-30']), 1); s.assertIn('do not agree', json.loads((s.h / '9_audit' / 'audit_status.json').read_text())['message']); s.assertFalse(list((s.h / '9_audit').rglob('*.xlsx')))
    def test_a_planted_error_is_found(s):
        shutil.rmtree(s.h); s.h = home(True); c = sqlite3.connect(s.h / '5_master' / 'master.db'); c.execute("UPDATE purchase_orders SET payment_date='2026-05-01' WHERE purchase_order_id=(SELECT purchase_order_id FROM purchase_orders WHERE invoice_date>='2026-05-05' AND payment_date<'2026-08-01' ORDER BY 1 LIMIT 1)"); c.commit(); c.close(); a = A.Audit(s.h, NOW); a.read(); s.assertEqual(len(next(t for t in a.tests(R) if t['no'] == 'P-06')['rows']), 1)
if __name__ == '__main__': unittest.main(argv=['x'], warnings='ignore')
