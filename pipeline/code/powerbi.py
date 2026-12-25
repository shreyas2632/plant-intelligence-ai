#!/usr/bin/env python3
"""Data for the Power BI dashboards: 10_powerbi/data/*.csv, a star schema made from 5_master/master.db.

  python3 code/powerbi.py run        write all tables (done by every scheduled run)
  python3 code/powerbi.py status

Money and profit figures come from the same engine as the MIS and Finance workbooks. The totals are read a second time, straight
from the master database, and must agree; otherwise the old files stay. The dashboards read this folder when they are refreshed.
"""
import argparse, csv, datetime as dt, json, math, os, shutil, sys, time
from pathlib import Path
import mis as M, finance as F, review as R
from mis import FIRST, LAKH, PRODUCT, CUSTOMER, MACHINE, month_end, back, fy_start, day
STAGES = ['DISPENSING', 'GRANULATION', 'DRYING', 'BLENDING', 'COMPRESSION', 'COATING', 'PACKAGING', 'UTILITY']
CAT = {'API': 'API', 'EXCIPIENT': 'Excipients', 'COATING': 'Coating Material', 'PACKAGING': 'Packing Material'}
STOP = {'BREAKDOWN': 'Breakdown', 'CHANGEOVER AND CLEANING': 'Changeover & Cleaning', 'SHORT STOP': 'Short Stops', 'PLANNED MAINTENANCE': 'PM'}
HEAD = [('Net Sales', 'Revenue', 1, 'Lrv', 'BRT'), ('Material Cost', 'Material Cost', -1, 'Lmt', 'Bmt'), *[(F.HEADS[k], 'Operating Expenses', -1, ('L' + k) if k in M.FIXED else k, 'BC' + k) for k in ('lab', 'pow', 'ful', 'mnt', 'qlb', 'ovh')], ('Depreciation', 'Depreciation', -1, 'Ldep', 'BCdep')]
# figure, measure, unit, setting in review.json, +1 more is better / -1 less is better
GOALS = [('Plan Achieved', '%', 'ach', 1), ('Batch Yield', '%', 'yld', 1), ('Batch Rejection', '%', 'rejp', -1), ('Right First Time', '%', 'rft', 1), ('Days to Release', 'days', 'tat', -1), ('Compression OEE', '%', 'oep', 1), ('Packing OEE', '%', 'oek', 1), ('PM Compliance', '%', 'pmc', 1), ('Supplier On-Time', '%', 'otp', 1), ('Price over Standard', '%', 'ppv', -1), ('Open Deviations', '', 'dop', -1)]
LINES = ['Net Sales', 'Material Cost', 'Gross Margin', *[h[0] for h in HEAD if h[1] == 'Operating Expenses'], 'Total Operating Expenses', 'EBITDA', 'Depreciation', 'EBIT']
BAL = [('Raw Material', 'Stock', ('sAPI', 'sEXCIPIENT', 'sCOATING')), ('Packing', 'Stock', ('sPACKAGING',)), ('WIP', 'Stock', ('wvl',)), ('Finished Goods', 'Stock', ('sfg',)), ('Payables', 'Payables', ('due',)), ('Payables Overdue', 'Overdue', ('ovd',)), ('Open Purchase Orders', 'Open PO', ('opv',)), ('Open Deviations', 'Open Deviations', ('dop',)), ('Open CAPA', 'Open CAPA', ('cop',))]
nice = lambda t: ' '.join(w if w in ('API', 'OOS', 'QA', 'QC', 'PM', 'CAPA', 'AHU') else w.capitalize() for w in str(t or '').replace('_', ' ').split()).replace(' And ', ' & ').replace(' Of ', ' of ').replace(' In ', ' in ').replace(' To ', ' to ').replace(' Or ', ' or ')
clean = lambda t: str(t or '').replace(' (fictional)', ''); fy = lambda d: f'FY{fy_start(d).year % 100:02d}-{(fy_start(d).year + 1) % 100:02d}'

class PowerBI(R.Review):
    def __init__(s, home=M.HOME, now=None): super().__init__(home, now); s.out = s.home / '10_powerbi'
    def tables(s):
        """Every table as (columns, rows). A column is (name, kind): text, whole, number, date."""
        T = {}; end = s.asof.isoformat() + ' 23:59:59'; q = s.q; first = FIRST.isoformat(); W = f"BETWEEN '{first}' AND '{end}'"
        def add(name, cols, rows): T[name] = ([(c.rsplit(':', 1)[0], {'t': 'text', 'w': 'whole', 'n': 'number', 'd': 'date'}[c.rsplit(':', 1)[1]]) for c in cols], [list(r) for r in rows])
        closed = sorted(d for d in s.closed if month_end(d) <= s.asof); last = closed[-1]; recent = {back(last, i) for i in range(12)}
        # ---- who, what, when
        add('Date', ['Date:d', 'Month Start:d', 'Month:t', 'Month No:w', 'Financial Year:t', 'Quarter:t', 'Weekday:t', 'Weekday No:w', 'Working Day:t', 'Month Closed:t', 'Trend Month:t'],
            [(d, d.replace(day=1), f'{d:%b %y}', d.year * 100 + d.month, fy(d), f'Q{(d.month - 4) % 12 // 3 + 1} {fy(d)}', f'{d:%a}', d.isoweekday(), 'No' if o else 'Yes', 'Yes' if d.replace(day=1) in closed else 'No', 'Yes' if d.replace(day=1) in recent else 'No') for d, o in zip(s.days, s.off)])
        y0 = fy_start(last); P = [('Latest closed month', last, month_end(last)), ('Year to date, closed months', y0, month_end(last)), ('Last 12 closed months', max(FIRST, back(last, 11)), month_end(last)), ('Last financial year', back(y0, 12), y0 - dt.timedelta(1)), ('Open month so far', back(last, -1), s.asof)] + [(f'{m:%B %Y}', m, month_end(m)) for m in reversed(closed)]
        P = [p for p in P if p[1] >= FIRST and p[2] >= p[1]]; add('Periods', ['Period:t', 'Period No:w', 'Date:d'], [(n, i + 1, a + dt.timedelta(j)) for i, (n, a, b) in enumerate(P) for j in range((b - a).days + 1)])
        add('Product', ['Product ID:t', 'Product:t', 'Process Route:t', 'Film Coated:t'], [(i, dict(PRODUCT)[i], nice(r), 'Yes' if c else 'No') for i, r, c in q('SELECT product_id, process_route, film_coated FROM products ORDER BY 1')])
        add('Machine', ['Machine ID:t', 'Machine:t', 'Machine Name:t', 'Stage:t', 'Stage No:w', 'Criticality:t'], [(i, i, clean(n), nice(p), STAGES.index(p) + 1 if p in STAGES else 9, nice(c)) for i, n, p, c in q('SELECT equipment_id, equipment_name, process_stage, criticality FROM equipment ORDER BY 1')])
        add('Customer', ['Customer ID:t', 'Customer:t', 'Segment:t', 'Region:t', 'Market:t'], [(i, clean(n), nice(g), nice(r), 'Export' if i in [k for k, _ in CUSTOMER[5:]] else 'Domestic') for i, n, g, r in q('SELECT customer_id, customer_name, segment, region FROM customers ORDER BY 1')])
        add('Supplier', ['Supplier ID:t', 'Supplier:t', 'Category:t', 'Payment Days:w'], [(i, clean(n), CAT.get(c, nice(c)), int(t)) for i, n, c, t in q('SELECT supplier_id, supplier_name, category, payment_terms_days FROM suppliers ORDER BY 1')])
        add('Material', ['Material ID:t', 'Material:t', 'Material Type:t', 'Unit:t'], [(i, clean(n), CAT.get(t, nice(t)), u) for i, n, t, u in q('SELECT material_id, material_name, material_type, unit FROM materials ORDER BY 1')])
        # ---- operations
        add('Production Plan', ['Date:d', 'Product ID:t', 'Batches:w', 'Tablets:n'], q(f'SELECT date(planned_start), product_id, COUNT(*), SUM(order_quantity_tablets) FROM production_orders WHERE planned_start {W} GROUP BY 1, 2 ORDER BY 1, 2'))
        add('Packing', ['Date:d', 'Product ID:t', 'Machine ID:t', 'Tablets Packed:n', 'Tablets Rejected:n'], q(f'SELECT date(p.finished_at), b.product_id, p.equipment_id, SUM(CASE WHEN {M.last_pack()} THEN p.packed_tablets ELSE 0 END), SUM(p.rejected_tablets) FROM packaging_operations p JOIN batches b USING(batch_id) WHERE p.finished_at {W} GROUP BY 1, 2, 3 ORDER BY 1, 2, 3'))
        add('Machine Hours', ['Date:d', 'Machine ID:t', 'Worked Hours:n', 'Running Hours:n', 'Tablets Made:n', 'Tablets Possible:n', 'Tablets Good:n'], [(d, m, *v) for m, _ in MACHINE for i, d in enumerate(s.days) for v in [[s.v[f'{m} {p}'][i] * (LAKH if p in ('made', 'possible', 'good') else 1) for p in M.PART]] if any(v)])
        add('Machine Stops', ['Date:d', 'Machine ID:t', 'Stop Type:t', 'Reason:t', 'Planned:t', 'Stops:w', 'Hours:n'], [(d, m, STOP.get(c, nice(c)), nice(r), 'No' if u else 'Yes', n, h) for d, m, c, r, u, n, h in q(f'SELECT date(started_at), equipment_id, downtime_category, downtime_reason, is_unplanned, COUNT(*), SUM(duration_minutes)/60.0 FROM equipment_downtime WHERE started_at {W} GROUP BY 1, 2, 3, 4, 5 ORDER BY 1, 2, 3, 4')])
        add('Maintenance', ['Date:d', 'Machine ID:t', 'Job Type:t', 'Jobs:w', 'Hours:n', 'Cost INR:n'], [(d, m, nice(t), *r) for d, m, t, *r in q(f'SELECT date(finished_at), equipment_id, order_type, COUNT(*), SUM(duration_hours), SUM(total_cost_inr) FROM maintenance_orders WHERE finished_at {W} GROUP BY 1, 2, 3 ORDER BY 1, 2, 3')])
        add('Preventive Maintenance', ['Date:d', 'Machine ID:t', 'Jobs Due:w', 'Jobs on Time:w'], q(f"SELECT date(planned_date), equipment_id, COUNT(*), SUM(compliance_status='ON TIME') FROM preventive_maintenance WHERE planned_date {W} GROUP BY 1, 2 ORDER BY 1, 2"))
        # ---- quality: a batch counts on the day of the QA decision
        add('Batch Decisions', ['Date:d', 'Product ID:t', 'Batch:t', 'Decision:t', 'Reason:t', 'Theoretical Tablets:n', 'Packed Tablets:n', 'Right First Time:w', 'Days to Release:n', 'Material Cost INR:n'],
            [(d, p, b, nice(st), nice(r) if st == 'REJECTED' else '', th or 0, pk or 0, int(st == 'RELEASED' and not rw), t, c) for d, p, b, st, r, th, pk, rw, t, c in q(f"SELECT date(qa_decision_at), product_id, batch_id, batch_status, rejection_reason, CASE WHEN packed_tablets IS NULL THEN 0 ELSE theoretical_tablets END, packed_tablets, rework_count, julianday(qa_decision_at)-julianday(f), (SELECT SUM(cost_inr) FROM material_consumption c WHERE c.batch_id=b.batch_id) FROM batches b LEFT JOIN {M.PACKED} USING(batch_id) WHERE qa_decision_at {W} AND batch_status IN ('RELEASED','REJECTED') ORDER BY qa_decision_at")])
        add('Deviations', ['Date:d', 'Severity:t', 'Severity No:w', 'Type:t', 'Root Cause:t', 'Deviations:w'], [(d, nice(v), ['CRITICAL', 'MAJOR', 'MINOR'].index(v) + 1, nice(t), nice(c) or 'Under Investigation', n) for d, v, t, c, n in q(f'SELECT date(raised_at), severity, deviation_type, root_cause_category, COUNT(*) FROM deviations WHERE raised_at {W} GROUP BY 1, 2, 3, 4 ORDER BY 1')])
        add('Lab Tests', ['Date:d', 'Test Type:t', 'Lots Tested:w', 'OOS:w'], [(d, nice(t), n, o) for d, t, n, o in q(f'SELECT date(decided_at), inspection_type, COUNT(*), SUM(is_oos) FROM qc_inspections WHERE decided_at {W} GROUP BY 1, 2 ORDER BY 1')])
        # ---- sales and purchasing
        add('Sales', ['Date:d', 'Customer ID:t', 'Product ID:t', 'Tablets:n', 'Revenue INR:n'], q(f'SELECT date(dispatch_date), customer_id, product_id, SUM(tablets), SUM(revenue_inr) FROM dispatches WHERE dispatch_date {W} GROUP BY 1, 2, 3 ORDER BY 1, 2, 3'))
        add('Sales Budget', ['Date:d', 'Product ID:t', 'Budget Tablets:n', 'Budget INR:n'], [(d, p, s.v['dq' + p][i] * LAKH, s.v['dr' + p][i] * LAKH) for i, d in enumerate(s.days) if s.v['dS'][i] for p, _ in PRODUCT])
        add('Purchase Orders', ['Date:d', 'Supplier ID:t', 'Material ID:t', 'Order:t', 'Order Value INR:n'], q(f'SELECT date(order_date), supplier_id, material_id, purchase_order_id, order_value_inr FROM purchase_orders WHERE order_date {W} ORDER BY 1'))
        add('Goods Receipts', ['Date:d', 'Supplier ID:t', 'Material ID:t', 'Order:t', 'Received Value INR:n', 'Value at Standard INR:n', 'On Time:w', 'Days Late:n'], q(f'SELECT date(received_date), supplier_id, material_id, purchase_order_id, received_qty*unit_price_inr, received_qty*base_price_inr, days_late<=0, MAX(days_late, 0) FROM purchase_orders JOIN materials USING(material_id) WHERE received_date {W} ORDER BY 1'))
        add('Unpaid Invoices', ['Supplier ID:t', 'Order:t', 'Due Date:d', 'Age:t', 'Age No:w', 'Invoice INR:n'], [(i, o, d, *(('Not due', 1) if n <= 0 else ('1 to 15 days late', 2) if n <= 15 else ('Over 15 days late', 3)), v) for i, o, d, n, v in q("SELECT supplier_id, purchase_order_id, date(invoice_date, '+' || CAST(payment_terms_days AS INT) || ' day'), julianday(?1) - julianday(date(invoice_date)) - payment_terms_days, invoice_amount_inr FROM purchase_orders JOIN suppliers USING(supplier_id) WHERE date(invoice_date)<=?1 AND (payment_date IS NULL OR date(payment_date)>?1) ORDER BY 3", s.asof.isoformat())])
        # ---- balances at the end of each day, and the profit statement of each closed month
        add('Closing Balances', ['Date:d', 'Balance:t', 'Balance No:w', 'Balance Group:t', 'Value:n'], [(d, n, j + 1, g, v) for j, (n, g, ks) in enumerate(BAL) for i, d in enumerate(s.days) for v in [math.fsum(s.value(k, d, d) or 0 for k in ks) * (1 if g in ('Open Deviations', 'Open CAPA') else LAKH)]])
        rows = []
        for m in closed:
            for i, (h, g, sign, a, b) in enumerate(HEAD): x, y = s.value(a, m, month_end(m)), s.value(b, m, month_end(m)); rows.append((m, h, i + 1, g, sign, x * LAKH, y * LAKH if y != '' else None))
        add('Profit and Loss', ['Date:d', 'Head:t', 'Head No:w', 'Group:t', 'Sign:w', 'Actual INR:n', 'Budget INR:n'], rows)
        add('Statement Lines', ['Line:t', 'Line No:w'], [(x, i + 1) for i, x in enumerate(LINES)])
        add('Targets', ['Figure:t', 'Figure No:w', 'Unit:t', 'Target:n', 'Better:w'], [(n, i + 1, u, float(s.set['targets'].get(k, R.TARGETS[k])) / (100 if u == '%' else 1), g) for i, (n, u, k, g) in enumerate(GOALS)])
        # ---- the forecasts of this morning
        p = s.home / '6_analysis' / 'today.json'; j = json.loads(p.read_text(encoding='utf-8')) if p.exists() else {}; have = {r[0] for r in T['Machine'][1]}; mats = {r[0] for r in T['Material'][1]}
        add('Machine Risk', ['Machine ID:t', 'Risk 7 Days:n', 'Usual Risk:n', 'Vibration:n', 'Days since Service:n'], [(x['machine'], x['risk_7d'] / 100, x['usual_7d'] / 100, x['vibration'], x['days_since_service']) for x in j.get('machines', []) if x['machine'] in have])
        value = dict(q('SELECT item_id, value_inr FROM v_stock_now')); add('Material Outlook', ['Material ID:t', 'Stock:n', 'Stock Value INR:n', 'On Order:n', 'Use per Day:n', 'Days Left:n', 'Risk:n', 'Action:t'], [(x['material'], x['usable'], value.get(x['material'], 0), x['on_order'], x['use_per_day'], x['days_left'], x['risk_pct'] / 100, 'No action' if x['action'] == 'OK' else x['action'].capitalize()) for x in j.get('stock', []) if x['material'] in mats])
        score = q('SELECT SUM(good), SUM(rows) FROM data_quality_daily WHERE data_day=(SELECT MAX(data_day) FROM data_quality_daily)')[0]
        add('About', ['Data Until:d', 'Refreshed At:t', 'Forecast Made:t', 'Good Rows:n', 'Label:t'], [(s.asof, f'{s.now():%d %b %Y, %H:%M}', str(j.get('data_until', ''))[:10], (score[0] or 0) / (score[1] or 1), 'Synthetic data')])
        return T
    def proof(s, T):
        """Totals of the new files against the master database, and against the Finance workbook for the last closed month."""
        end = s.asof.isoformat() + ' 23:59:59'; tot = lambda t, c, f=lambda r: True: math.fsum(r[i] or 0 for i in [[x for x, _ in T[t][0]].index(c)] for r in T[t][1] if f(r)); one = lambda x: float(s.q(x, FIRST.isoformat(), end)[0][0] or 0); out = []; add = lambda n, a, b, by=1: out.append((n, a, b, abs(a - b) <= max(by, abs(b) * 1e-7)))
        for n, t, c, x in (('Net sales', 'Sales', 'Revenue INR', 'SELECT SUM(revenue_inr) FROM dispatches WHERE dispatch_date BETWEEN ? AND ?'), ('Tablets packed', 'Packing', 'Tablets Packed', f'SELECT SUM(packed_tablets) FROM packaging_operations p WHERE finished_at BETWEEN ? AND ? AND {M.last_pack()}'), ('Stop hours', 'Machine Stops', 'Hours', 'SELECT SUM(duration_minutes)/60.0 FROM equipment_downtime WHERE started_at BETWEEN ? AND ?'), ('Purchase orders', 'Purchase Orders', 'Order Value INR', 'SELECT SUM(order_value_inr) FROM purchase_orders WHERE order_date BETWEEN ? AND ?'), ('Goods received', 'Goods Receipts', 'Received Value INR', 'SELECT SUM(received_qty*unit_price_inr) FROM purchase_orders WHERE received_date BETWEEN ? AND ?'), ('Deviations', 'Deviations', 'Deviations', 'SELECT COUNT(*) FROM deviations WHERE raised_at BETWEEN ? AND ?'), ('Maintenance cost', 'Maintenance', 'Cost INR', 'SELECT SUM(total_cost_inr) FROM maintenance_orders WHERE finished_at BETWEEN ? AND ?')): add(n, tot(t, c), one(x))
        add('Batches decided', len(T['Batch Decisions'][1]), one("SELECT COUNT(*) FROM batches WHERE batch_status IN ('RELEASED','REJECTED') AND qa_decision_at BETWEEN ? AND ?"), 0)
        d = s.asof; bal = lambda n: tot('Closing Balances', 'Value', lambda r: r[0] == d and r[1] == n); add('Unpaid invoices', tot('Unpaid Invoices', 'Invoice INR'), bal('Payables')); add('Overdue invoices', tot('Unpaid Invoices', 'Invoice INR', lambda r: r[4] > 1), bal('Payables Overdue')); m = s.closed[-1]
        add('EBIT of the last closed month', math.fsum(r[4] * r[5] for r in T['Profit and Loss'][1] if r[0] == m), s.value('Lei', m, month_end(m)) * LAKH)
        for t, (cols, rows) in T.items():                                      # every key must exist in its dimension, once
            for i, (c, _) in enumerate(cols):
                dim = {'Product ID': 'Product', 'Machine ID': 'Machine', 'Customer ID': 'Customer', 'Supplier ID': 'Supplier', 'Material ID': 'Material', 'Date': 'Date'}.get(c)
                if dim and dim != t:
                    keys = {str(r[0]) for r in T[dim][1]}; lost = sum(str(r[i]) not in keys for r in rows)
                    if lost: out.append((f'{t}: {c} not in {dim}', lost, 0, False))
                elif dim and len({r[0] for r in rows}) != len(rows): out.append((f'{t}: key twice', 1, 0, False))
        return out
    def run(s):
        t0 = time.time(); s.read(); T = s.tables(); bad = [f'{n} {a:,.2f} against {b:,.2f}' for n, a, b, ok in s.proof(T) if not ok]
        if bad: raise RuntimeError('totals do not agree: ' + '; '.join(bad[:4]))
        d = s.out / 'data'; d.mkdir(parents=True, exist_ok=True); show = lambda v: '' if v is None else v.isoformat() if isinstance(v, dt.date) else f'{v:.6f}'.rstrip('0').rstrip('.') if isinstance(v, float) else v
        for t, (cols, rows) in T.items():
            with open(d / f'building_{t}.csv', 'w', newline='', encoding='utf-8') as f: w = csv.writer(f); w.writerow([c for c, _ in cols]); w.writerows([show(v) for v in r] for r in rows)
        for t in T: os.replace(d / f'building_{t}.csv', d / f'{t}.csv')
        p = s.home / 'settings' / 'powerbi.json'                                    # {"copy_to": "a folder that OneDrive keeps in sync"}: then Power BI online finds the data without this computer
        if not p.exists(): p.parent.mkdir(exist_ok=True); p.write_text(json.dumps({'copy_to': ''}, indent=1), encoding='utf-8')
        to = json.loads(p.read_text(encoding='utf-8')).get('copy_to', ''); copied = ''
        if to:
            to = Path(to).expanduser()
            if not to.is_dir(): raise RuntimeError(f'the folder in settings/powerbi.json is not there: {to}')
            for t in T: shutil.copyfile(d / f'{t}.csv', to / f'{t}.csv')
            copied = ', copied to the shared folder'
        n = sum(len(r) for _, r in T.values()); s.note('OK', f'{len(T)} tables, {n} rows, data to {s.asof}'); s.db.close(); return f'{len(T)} tables, {n:,} rows, data to {s.asof:%d %b %Y}, totals agree{copied}, {time.time() - t0:.1f} s'
    def note(s, result, message=''): s.out.mkdir(exist_ok=True); (s.out / 'powerbi_status.json').write_text(json.dumps(dict(at=f'{s.now():%Y-%m-%d %H:%M:%S}', result=result, message=message), indent=1), encoding='utf-8')
def main(a=None):
    p = argparse.ArgumentParser(); p.add_argument('--home', default=str(M.HOME)); p.add_argument('--now'); q = p.add_subparsers(dest='cmd', required=True); q.add_parser('run'); q.add_parser('status'); a = p.parse_args(a); s = PowerBI(a.home, dt.datetime.fromisoformat(a.now) if a.now else None)
    if a.cmd == 'status': f = s.out / 'powerbi_status.json'; print('Power BI data:', f.read_text(encoding='utf-8') if f.exists() else 'not made yet'); return 0
    try: print('Power BI data:', s.run()); return 0
    except Exception as e: s.note('FAILED', f'{type(e).__name__}: {e}'[:300]); print(f'POWER BI DATA FAILED ({type(e).__name__}: {e}). The old files stay', file=sys.stderr); return 1
if __name__ == '__main__': sys.exit(main())
