#!/usr/bin/env python3
"""Tests of the operations, procurement and sales files. They read the plant's own database and write to a copy. Run: python3 code/test_dept.py"""
import datetime as dt, json, os, shutil, sqlite3, sys, tempfile, time, unittest, warnings
from pathlib import Path
HERE = Path(__file__).resolve().parent; sys.path.insert(0, str(HERE)); sys.dont_write_bytecode = True
import openpyxl, mis as M, dept as D
warnings.filterwarnings('ignore', module='openpyxl')
FILES = list(D.Dept.FILES)
def home():
    h = Path(tempfile.mkdtemp()) / 'p'; [(h / d).mkdir(parents=True) for d in ('5_master', '6_analysis', '7_mis', 'logs')]; a = sqlite3.connect(f"file:{HERE.parent / '5_master/master.db'}?mode=ro", uri=True); b = sqlite3.connect(h / '5_master/master.db'); a.backup(b); a.close(); b.close(); p = HERE.parent / '6_analysis/analysis.db'
    if p.exists(): shutil.copy(p, h / '6_analysis/analysis.db')
    return h
def rows(w, first=5, head=4): h = [str(c.value).replace('\n', ' ') for c in w[head] if c.value]; return [dict(zip(h, [c.value for c in r])) for r in w.iter_rows(min_row=first) if r[0].value and r[0].value != 'Total' and r[1].value is not None]
class Files(unittest.TestCase):
    @classmethod
    def setUpClass(k): k.h = home(); k.say = D.Dept(k.h).run(); k.w = {f: openpyxl.load_workbook(k.h / f'7_mis/{f}.xlsx', data_only=True) for f in FILES}; k.db = sqlite3.connect(k.h / '5_master/master.db'); k.day = dt.date.fromisoformat(json.loads((k.h / '7_mis/dept_status.json').read_text())['data_until']); k.end = str(k.day + dt.timedelta(1))
    @classmethod
    def tearDownClass(k): k.db.close(); shutil.rmtree(k.h.parent, ignore_errors=True)
    def one(s, q, *a): return s.db.execute(q, a).fetchone()[0] or 0
    def test_all_totals_agree(s): j = json.loads((s.h / '7_mis/dept_status.json').read_text()); s.assertEqual(j['result'], 'OK', j); s.assertEqual(len(j['checks']), 21)
    def test_no_error_no_employee_no_made_up_mark(s):
        for f, w in s.w.items():
            for ws in w:
                for r in ws.iter_rows(values_only=True):
                    for v in r: s.assertFalse(isinstance(v, str) and (v.startswith('#') or 'EMP-' in v or 'fictional' in v), (f, ws.title, v))
    def test_every_record_of_the_year_is_there(s):
        y = str(M.fy_start(s.day))
        for f, sheet, q in (('Operations_Report', 'Batch Register', 'SELECT COUNT(*) FROM production_orders WHERE actual_start>=? AND actual_start<?'), ('Procurement_Report', 'Order Register', 'SELECT COUNT(*) FROM purchase_orders WHERE order_date>=? AND order_date<?'), ('Sales_Report', 'Order Register', 'SELECT COUNT(*) FROM sales_orders WHERE order_date>=? AND order_date<?')): w = s.w[f][sheet]; R = rows(w); s.assertEqual(len(R), s.one(q, y, s.end), sheet); s.assertTrue(w.auto_filter.ref); s.assertEqual(len({x[next(iter(x))] for x in R}), len(R))
    def test_the_urgent_row_comes_first(s):
        for f, sheet, col in (('Procurement_Report', 'Open Orders', 'Promised'), ('Procurement_Report', 'Bills to Pay', 'Due'), ('Procurement_Report', 'To Buy', 'Order by'), ('Sales_Report', 'Open Orders', 'Asked for'), ('Sales_Report', 'Money to Collect', 'Due')): v = [x[col] for x in rows(s.w[f][sheet]) if x[col] not in ('', None)]; s.assertGreater(len(v), 3 if s.one('SELECT COUNT(*) FROM v_order_book') or sheet != 'Open Orders' or f != 'Sales_Report' else -1, sheet); s.assertEqual(v, sorted(v), sheet)
    def test_buy_now_never_comes_with_a_later_date(s):
        R = rows(s.w['Procurement_Report']['To Buy']); s.assertEqual(len(R), 20)
        for x in R:
            if x['Buy Now']: d = x['Order by']; s.assertEqual(d.date() if isinstance(d, dt.datetime) else dt.date(1899, 12, 30) + dt.timedelta(d), s.day, x['Material'])
            if x['What to Do'] == 'Enough': s.assertFalse(x['Buy Now'], x['Material'])
    def test_no_carton_is_promised_twice(s):
        stock = dict(s.db.execute("SELECT product_id, SUM(quantity) FROM inventory_movements i JOIN batches b USING(batch_id) WHERE i.product_id IS NOT NULL AND b.batch_status='RELEASED' AND b.qa_decision_at<? GROUP BY 1".replace('product_id, SUM', 'i.product_id, SUM'), (s.end,))); name = {v: k for k, v in D.PROD.items()}; go = {}
        for x in rows(s.w['Sales_Report']['Open Orders']):
            if x['Can It Go'] == 'Ready to ship': go[name[x['Product']]] = go.get(name[x['Product']], 0) + x['Cartons']
        s.assertTrue(go or not s.one('SELECT COUNT(*) FROM v_order_book')); [s.assertLessEqual(v, stock[k] + 1, k) for k, v in go.items()]
    def test_open_batches_are_on_one_list_only(s):
        v = [r[0].value for r in s.w['Operations_Report']['Batches Now'].iter_rows() if isinstance(r[0].value, str) and r[0].value.startswith('B2')]; s.assertEqual(len(v), len(set(v))); s.assertEqual(set(v), {x for x, in s.db.execute('SELECT batch_id FROM batches JOIN production_orders USING(production_order_id) WHERE actual_start<?1 AND (qa_decision_at IS NULL OR qa_decision_at>=?1)', (s.end,))})
    def test_supplier_on_time_by_hand(s):
        for x in rows(s.w['Procurement_Report']['Suppliers']):
            if x['Deliveries']: a, n = s.db.execute("SELECT SUM(date(received_date)<=date(promised_date)), COUNT(*) FROM purchase_orders JOIN suppliers USING(supplier_id) WHERE replace(supplier_name,' (fictional)','')=? AND received_date>=? AND received_date<?", (x['Supplier'], str(M.fy_start(s.day)), s.end)).fetchone(); s.assertEqual(n, x['Deliveries']); s.assertAlmostEqual(a / n, x['On Time'], 6, x['Supplier'])
class Days(unittest.TestCase):
    """Rebuilt as they would have been on other days. A total that counts something from the future fails here."""
    def setUp(s): s.h = home()
    def tearDown(s): shutil.rmtree(s.h.parent, ignore_errors=True); M.Mis.__dict__.get('until') and delattr(M.Mis, 'until')
    def test_seven_other_days(s):
        for d in ('2026-04-01', '2026-04-30', '2026-06-14', '2026-08-31', '2026-10-02', '2026-11-30', '2026-12-13'): M.Mis.until = dt.date.fromisoformat(d); D.Dept(s.h).run(); j = json.loads((s.h / '7_mis/dept_status.json').read_text()); s.assertEqual((j['result'], j['data_until']), ('OK', d), j)
    def test_without_a_forecast(s): (s.h / '6_analysis/analysis.db').unlink(missing_ok=True); s.assertIn('21 of 21', D.Dept(s.h).run()); s.assertEqual(len(rows(openpyxl.load_workbook(s.h / '7_mis/Procurement_Report.xlsx', data_only=True)['To Buy'])), 20)
    def test_plant_without_order_files_waits(s): c = sqlite3.connect(s.h / '5_master/master.db'); c.execute('PRAGMA foreign_keys=OFF'); c.execute('DROP TABLE sales_enquiries'); c.commit(); c.close(); s.assertIn('nothing made', D.Dept(s.h).run()); s.assertEqual(json.loads((s.h / '7_mis/dept_status.json').read_text())['result'], 'WAITING')
    def test_open_file_and_broken_database(s):
        D.Dept(s.h).run(); p = s.h / '7_mis/Sales_Report.xlsx'; a = p.read_bytes(); (s.h / '7_mis/~$Sales_Report.xlsx').write_text('x'); s.assertIn('left alone: Sales_Report', D.Dept(s.h).run()); s.assertEqual(p.read_bytes(), a); (s.h / '5_master/master.db').write_text('broken')
        with s.assertRaises(sqlite3.DatabaseError): D.Dept(s.h).run()
        s.assertEqual(p.read_bytes(), a); s.assertEqual(json.loads((s.h / '7_mis/dept_status.json').read_text())['result'], 'FAILED')
if __name__ == '__main__': unittest.main(warnings='ignore')
