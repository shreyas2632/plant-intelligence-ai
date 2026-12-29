#!/usr/bin/env python3
"""Tests for the business files: orders, billing, payments, ledger, procurement, operations and marketing. Needs the feed or the dataset with their tables.
Run: python3 code/test_business.py [feed or dataset folder] [master.db with their history]"""
import datetime as dt, json, os, shutil, sqlite3, sys, tempfile, unittest, warnings
from pathlib import Path
warnings.filterwarnings('ignore'); HERE = Path(__file__).resolve().parent; sys.path.insert(0, str(HERE)); sys.dont_write_bytecode = True
import intake as I, check as C, load as L, deliver_day as D, openpyxl
FEED = Path(sys.argv.pop(1) if len(sys.argv) > 1 and not sys.argv[1].startswith('-') else HERE.parent / ('feed' if (HERE.parent / 'feed').exists() else 'dataset')).resolve(); MASTER = Path(sys.argv.pop(1) if len(sys.argv) > 1 and not sys.argv[1].startswith('-') else HERE.parent / '5_master/master.db').resolve(); SETS = HERE.parent / 'settings'
CFG = json.loads((SETS / 'sources.json').read_text()); NEW = [f for f in CFG['sources'] if f.get('starts_on') and f['name'] not in ('sap_safety', 'sap_environment', 'sap_esg')]; T = json.loads((SETS / 'checks.json').read_text())['tables']; TABS = [t for f in NEW for t in f['sheets']]; DAY = dt.date.fromisoformat(NEW[0]['starts_on']); BASE = None
at = lambda d=DAY, h='09:10': dt.datetime.fromisoformat(f'{d + dt.timedelta(days=1)}T{h}')
class Base(unittest.TestCase):
    @classmethod
    def setUpClass(k):
        """A small plant that knows the past. The old tables come from the master, the business history through load.py extend."""
        global BASE
        if BASE: return
        BASE = Path(tempfile.mkdtemp()) / 'base'; (BASE / 'settings').mkdir(parents=True); (BASE / '5_master').mkdir(); [shutil.copy(SETS / n, BASE / 'settings') for n in ('sources.json', 'checks.json', 'known_problems.json', 'saved_fixes.json')]; (BASE / 'settings/learned.json').write_text('{"bands":{"none":{}}}')
        s = sqlite3.connect(f'{MASTER.as_uri()}?mode=ro', uri=True); m = sqlite3.connect(BASE / '5_master/master.db'); s.backup(m); s.close(); m.execute('PRAGMA foreign_keys=OFF'); [m.execute(f'DROP VIEW IF EXISTS {v}') for v in L.VIEWS]; [m.execute(f'DROP TABLE IF EXISTS {t}') for t in TABS]; m.execute('DELETE FROM sensor_readings_15min'); m.execute('DELETE FROM _load_log'); m.execute("INSERT INTO _load_log(kind,up_to_rev,result) VALUES('HISTORY',0,'OK')"); m.commit(); m.close()
        c = C.Checker(BASE, at()); m = sqlite3.connect(BASE / '5_master/master.db'); m.row_factory = sqlite3.Row
        for t, d in T.items():
            if d.get('remember') and t not in TABS: c.db.executemany('INSERT INTO _history VALUES(?,?,?)', [(t, r[d['key']], json.dumps({x: r[x] for x in d['columns']})) for r in m.execute(f'SELECT * FROM {t}')])
        c.db.commit(); c.db.close(); c.i.db.close(); m.close(); Base.extended = L.Loader(BASE, at(h='05:00')).extend(FEED); D.Source(FEED, BASE).deliver(DAY, only=[f['name'] for f in NEW])
    def setUp(s): s.dir = Path(tempfile.mkdtemp()) / 'x'; shutil.copytree(BASE, s.dir)
    def tearDown(s): shutil.rmtree(s.dir.parent, ignore_errors=True)
    def edit(s, source, sheet, change):
        p = next((s.dir / '0_landing').rglob(f'PH01_{source}_*')); t = p.stat().st_mtime; w = openpyxl.load_workbook(p); q = w[sheet]; v = list(q.iter_rows(values_only=True)); R = [dict(zip(v[0], r)) for r in v[1:]]; R = change(R) or R; q.delete_rows(2, q.max_row); [q.append([r[c] for c in v[0]]) for r in R]
        for r in w['export_info'].iter_rows():
            if r[0].value == f'rows_{sheet}': r[1].value = len(R)
        w.save(p); os.utime(p, (t, t))
    def go(s): i = I.Intake(s.dir, at()); s.rep = i.run(post=False); i.db.close(); c = C.Checker(s.dir, at()); r = c.run(); s.found = [tuple(q) for q in c.db.execute("SELECT table_name,row_key,check_name,effect,known FROM _problems WHERE effect<>'WAITING'")]; c.db.close(); c.i.db.close(); return r
    def m(s, q, *a): c = sqlite3.connect(s.dir / '5_master/master.db'); x = c.execute(q, a).fetchall(); c.close(); return x
    def one(s, source, sheet, check, change, where=lambda r: True, rows=1):
        def ch(R): r = next(r for r in R if where(r)); change(r); s.hit = r
        s.edit(source, sheet, ch); s.go(); s.assertEqual({(f[0], f[2], f[3]) for f in s.found}, {(sheet, check, 'ROW HELD')}, s.found); s.assertEqual(len(s.found), rows); s.assertTrue(all(f[4] for f in s.found) or check not in KNOWN, s.found)
KNOWN = {'DOCUMENT DOES NOT BALANCE', 'DOES NOT MATCH THE DISPATCH', 'DOES NOT MATCH THE INVOICE', 'DOES NOT MATCH THE STEP', 'PRICE IS NOT THE ORDER PRICE', 'OUTSIDE THE CAMPAIGN'}
class Arrive(Base):
    def test_a_good_day(s): r = s.go(); s.assertEqual(s.found, []); s.assertEqual((r['result'], r['files'] if 'files' in r else 7), ('OK', r.get('files', 7))); L.Loader(s.dir, at(h='09:30')).run(); s.assertGreater(s.m("SELECT COUNT(*) FROM capacity_daily WHERE date(work_date)=?", str(DAY))[0][0], 10)
    def test_history_came_through_the_same_checks(s): n, held, why = s.extended; s.assertGreater(n, 60000); s.assertEqual((held, dict(why)), (0, {})); s.assertEqual(L.Loader(s.dir, at()).extend(FEED)[0], 0)
    def test_not_missing_before_the_first_day(s):
        i = I.Intake(s.dir, at()); f = next(x for x in i.cfg['sources'] if x['name'] == 'sap_ledger'); s.assertFalse(i.due(f, DAY - dt.timedelta(days=1))); s.assertTrue(i.due(f, DAY)); i.db.close(); s.go(); c = sqlite3.connect(s.dir / 'logs/intake.db'); s.assertEqual({r[0] for r in c.execute("SELECT DISTINCT data_day FROM source_days WHERE source='sap_ledger'")}, {str(DAY)}); c.close()
    def test_nothing_from_the_future(s):
        src = D.Source(FEED, s.dir); end = f'{DAY} 23:59:59'
        for f in NEW:
            for t, spec in f['sheets'].items():
                x = src.cut(t, spec, DAY, 5000)
                for c, k in T[t]['columns'].items():
                    if k['type'] in ('date', 'datetime') and not k.get('future'): s.assertTrue((x[c] <= end).all(), (t, c))
    def test_a_day_that_is_sent_again_changes_nothing(s): s.go(); L.Loader(s.dir, at(h='09:30')).run(); s.assertEqual(sum(L.Loader(s.dir, at(h='09:40')).run()[0].values()), 0)
class Agree(Base):
    def test_billing_equals_dispatch(s): s.assertEqual(s.m("SELECT COUNT(*) FROM dispatches d LEFT JOIN invoice_lines l USING(dispatch_line_id) WHERE date(d.dispatch_date)<? AND (l.net_inr IS NULL OR ABS(l.net_inr-d.revenue_inr)>.02)", str(DAY)), [(0,)])
    def test_invoice_equals_its_lines(s): s.assertEqual(s.m('SELECT COUNT(*) FROM (SELECT i.invoice_id FROM customer_invoices i JOIN invoice_lines l USING(invoice_id) GROUP BY 1 HAVING ABS(MAX(i.gross_inr)-SUM(l.gross_inr))>.02)'), [(0,)])
    def test_ledger_balances_and_agrees_with_sales(s):
        a, b = s.m('SELECT SUM(debit_inr), SUM(credit_inr) FROM journal_entries')[0]; s.assertAlmostEqual(a, b, 1); bal = {r[0]: r[5] for r in s.m('SELECT * FROM v_ledger_balance')}; s.assertAlmostEqual(-bal['400000'] - bal['410000'], s.m('SELECT SUM(net_inr) FROM customer_invoices')[0][0], 1); s.assertAlmostEqual(bal['120000'], s.m('SELECT SUM(open_inr) FROM v_receivables')[0][0], 1)
    def test_payables_agree_with_the_mis(s): bal = {r[0]: r[5] for r in s.m('SELECT * FROM v_ledger_balance')}; s.assertAlmostEqual(-bal['210000'], s.m('SELECT SUM(invoice_amount_inr) FROM purchase_orders WHERE date(invoice_date)<?1 AND (payment_date IS NULL OR date(payment_date)>=?1)', str(DAY))[0][0], 1)
    def test_every_ordered_requisition_has_one_chosen_quote(s): s.assertEqual(s.m("SELECT COUNT(*) FROM (SELECT r.requisition_id FROM purchase_requisitions r LEFT JOIN supplier_quotations q ON q.requisition_id=r.requisition_id AND q.is_selected=1 WHERE r.requisition_status='ORDERED' GROUP BY 1 HAVING COUNT(q.quotation_id)<>1)"), [(0,)])
    def test_confirmations_equal_the_steps(s): s.assertEqual(s.m('SELECT COUNT(*) FROM production_confirmations c JOIN batch_steps b USING(batch_step_id) WHERE ABS(c.yield_qty-b.output_qty)>.01 OR c.equipment_id<>b.equipment_id'), [(0,)])
class Faults(Base):
    def test_invoice_is_not_the_dispatch(s): s.one('sap_billing', 'invoice_lines', 'DOES NOT MATCH THE DISPATCH', lambda r: r.update(net_inr=r['net_inr'] + 500, gst_inr=round((r['net_inr'] + 500) * r['gst_pct'] / 100, 2), gross_inr=round((r['net_inr'] + 500) * (1 + r['gst_pct'] / 100), 2)))
    def test_document_with_a_missing_line(s):
        def ch(R): s.doc = R[0]['document_no']; return R[1:]
        s.edit('sap_ledger', 'journal_entries', ch); s.go(); s.assertTrue(s.found); s.assertEqual({(f[2], f[4]) for f in s.found}, {('DOCUMENT DOES NOT BALANCE', 1)}); s.assertTrue(all(f[1].startswith(s.doc) for f in s.found))
    def test_debit_and_credit_in_one_line(s):
        def ch(R): R[0].update(debit_inr=5, credit_inr=5); s.doc = R[0]['document_no']
        s.edit('sap_ledger', 'journal_entries', ch); s.go(); s.assertIn('TWO SIDES IN ONE LINE', {f[2] for f in s.found}); s.assertTrue(all(f[1].startswith(s.doc) for f in s.found))
    def test_wrong_receipt(s): s.one('sap_payments', 'customer_receipts', 'DOES NOT MATCH THE INVOICE', lambda r: r.update(amount_inr=r['amount_inr'] - 100))
    def test_wrong_supplier_payment(s): s.one('sap_payments', 'supplier_payments', 'DOES NOT MATCH THE INVOICE', lambda r: r.update(amount_inr=r['amount_inr'] * 2))
    def test_quote_is_not_the_order_price(s): s.one('sap_procurement', 'supplier_quotations', 'PRICE IS NOT THE ORDER PRICE', lambda r: r.update(quoted_price_inr=r['quoted_price_inr'] * 1.1), lambda r: r['is_selected'] == 1)
    def test_confirmed_more_than_made(s): s.one('sap_operations', 'production_confirmations', 'DOES NOT MATCH THE STEP', lambda r: r.update(yield_qty=r['yield_qty'] + 10))
    def test_spend_after_the_campaign(s): s.one('sap_marketing', 'marketing_spend', 'OUTSIDE THE CAMPAIGN', lambda r: r.update(campaign_id='CMP-001'))
    def test_delivered_order_without_a_day(s): s.one('sap_sales_orders', 'sales_orders', 'STATUS DOES NOT FIT', lambda r: r.update(delivered_on=None), lambda r: r['sales_order_status'] == 'DELIVERED')
    def test_unknown_customer(s):
        if not any(r[0] == 'OPEN' for r in openpyxl.load_workbook(next((s.dir / '0_landing').rglob('PH01_sap_sales_orders_*')))['sales_orders'].iter_rows(values_only=True, min_col=13, max_col=13)): s.skipTest('no open order on the last day of this data')
        s.one('sap_sales_orders', 'sales_orders', 'LINK NOT FOUND', lambda r: r.update(customer_id='CUS-77'), lambda r: r['sales_order_status'] == 'OPEN')
if __name__ == '__main__': unittest.main()
