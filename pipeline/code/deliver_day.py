#!/usr/bin/env python3
"""Stands in for SAP, SCADA, the lab and HR: writes the files they would send for one day into 0_landing.

  python3 code/deliver_day.py --day 2026-12-22 --dataset "../Pharma Plant Dataset v2"
  python3 code/deliver_day.py --day 2026-12-22 --dataset "../Pharma Plant Dataset v2" --fault scada_equipment=cut

It shows only what was known at the end of that day, so nothing from the future leaks in.
Faults: missing, cut, stale, empty, damaged, renamed_column, copy, wrong_plant, few_rows, new_column, semicolon, downloading
Delete this program when real systems send the files.
"""
import argparse, csv, datetime as dt, glob, json, os, random
from pathlib import Path
import pandas as pd
HOME = Path(__file__).resolve().parent.parent
# table: (columns that must be blank if the event is later than the day, {event time: [dependent columns]})
HIDE = {
 'production_orders': {'actual_finish': ['actual_finish'], '_status': ('actual_finish', 'order_status', 'IN PROCESS')},
 'batch_steps': {'finished_at': ['finished_at', 'run_hours', 'breakdown_hours', 'input_qty', 'input_unit', 'output_qty', 'output_unit', 'rejected_tablets'], '_status': ('finished_at', 'step_status', 'IN PROGRESS')},
 'batch_step_operators': {'to_at': ['to_at']},
 'packaging_operations': {'finished_at': ['finished_at', 'input_tablets', 'packed_tablets', 'blisters', 'cartons', 'rejected_tablets', 'reject_pct', 'line_speed_k_tab_h', 'standard_speed_k_tab_h', 'label_reconciliation_pct', 'serialised_lot']},
 'material_lots': {'released_date': ['released_date']},
 'purchase_orders': {'received_date': ['received_date', 'received_qty', 'days_late'], 'invoice_date': ['invoice_date', 'invoice_amount_inr'], 'payment_date': ['payment_date'], '_status': ('received_date', 'order_status', 'OPEN')},
 'preventive_maintenance': {'actual_date': ['actual_date', 'days_late', 'vibration_before_mm_s', 'vibration_after_mm_s', 'checklist_result'], '_status': ('actual_date', 'compliance_status', 'PLANNED')},
 'maintenance_orders': {'started_at': ['started_at', 'technician_id'], 'finished_at': ['finished_at', 'duration_hours', 'labour_hours', 'parts_cost_inr', 'external_service_cost_inr', 'total_cost_inr'], '_status': ('finished_at', 'status', 'IN PROGRESS')},
 'equipment_downtime': {'ended_at': ['ended_at', 'duration_minutes']},
 'qc_inspections': {'decided_at': ['decided_at'], '_status': ('decided_at', 'decision', 'PENDING')},
 'deviations': {'closed_at': ['closed_at'], '_status': ('closed_at', 'deviation_status', 'OPEN')},
 'purchase_requisitions': {'approved_on': ['approved_on'], 'ordered_on': ['ordered_on', 'purchase_order_id'], 'cancelled_on': ['cancelled_on']},
 'supplier_quotations': {'decided_on': ['decided_on', 'is_selected']},
 'sales_orders': {'delivered_on': ['delivered_on', 'shipment_id', 'delivered_cartons'], 'cancelled_on': ['cancelled_on']},
 'customer_invoices': {'paid_on': ['paid_on', 'paid_inr'], '_status': ('paid_on', 'invoice_status', 'UNPAID')},
 'sales_enquiries': {'closed_on': ['closed_on', 'lost_reason', 'sales_order_id'], '_status': ('closed_on', 'outcome', 'OPEN')},
 'safety_incidents': {'closed_on': ['closed_on', 'lost_days', 'root_cause'], '_status': ('closed_on', 'incident_status', 'OPEN')},
 'safety_actions': {'completed_on': ['completed_on'], '_status': ('completed_on', 'action_status', 'OPEN')},
 'work_permits': {'closed_at': ['closed_at'], '_status': ('closed_at', 'permit_status', 'OPEN')},
 'waste_records': {'disposed_on': ['disposed_on', 'manifest_no'], '_status': ('disposed_on', 'waste_status', 'IN STORE')},
 'compliance_tasks': {'done_on': ['done_on'], '_status': ('done_on', 'task_status', 'OPEN')},
 'capas': {'completed_date': ['completed_date', 'effectiveness_check'], '_status': ('completed_date', 'capa_status', 'OPEN')}}
class Source:
    def __init__(s, dataset, home=HOME):
        s.home = Path(home); s.cfg = json.loads((s.home / 'settings' / 'sources.json').read_text(encoding='utf-8')); s.files = {Path(f).stem: f for f in glob.glob(str(Path(dataset) / '02 Data CSV' / '*' / '*.csv'))} or {Path(f).name[:-7]: f for f in glob.glob(str(Path(dataset) / '*.csv.gz'))}; s.mem = {}      # the published dataset, or the feed folder
        if not s.files: raise SystemExit(f'No CSV files found under {dataset}')
    def table(s, t, day=None):
        if day and f'{t}_{day:%Y-%m}' in s.files: t = f'{t}_{day:%Y-%m}'                                      # the feed keeps the large sensor table in one file per month
        if t not in s.mem: s.mem[t] = pd.read_csv(s.files[t], dtype=object, keep_default_na=False)
        return s.mem[t]
    def cut(s, t, spec, day, days):
        """Rows created or changed in the last `days` days, as they stood at the end of `day`."""
        d = s.table(t, day); c = spec.get('date_column'); end = f'{day} 23:59:59'; lo = (day - dt.timedelta(days=days - 1)).isoformat()
        if t in ('process_parameters', 'spare_parts_usage'):
            key, par, end_c = ('batch_step_id', 'batch_steps', 'finished_at') if t == 'process_parameters' else ('order_id', 'maintenance_orders', 'finished_at'); q = s.table(par); ok = set(q[(q[end_c] != '') & (q[end_c] <= end) & (q[end_c] >= lo)][key]); return d[d[key].isin(ok)][spec['columns']].copy()
        if not c: return d[spec['columns']].copy()
        rule = HIDE.get(t, {}); m = (d[c] >= lo) & (d[c] <= end)
        for e in rule:
            if e != '_status': m |= (d[c] <= end) & (d[e] != '') & (d[e] >= lo) & (d[e] <= end)
        if t == 'purchase_orders': m |= (d[c] <= end) & ((d.received_date == '') | (d.received_date > end))      # open orders stay on the report
        if t == 'capas': chk = pd.to_datetime(d.completed_date, errors='coerce') + pd.Timedelta(days=45); m |= (d[c] <= end) & (chk >= lo) & (chk <= end)      # the effectiveness check comes 45 days after the work is done
        if t == 'batches': m = (d.manufactured_date <= end) & ((d.qa_decision_at == '') | (d.qa_decision_at >= lo))
        if t == 'material_lots':                                                                        # a lot judged this week is sent again even if it came long ago
            ins = s.table('qc_inspections'); m |= (d[c] <= end) & d.material_lot_id.isin(set(ins[(ins.material_lot_id != '') & (ins.decided_at >= lo) & (ins.decided_at <= end)].material_lot_id))
        if t == 'marketing_campaigns': m = d[c] <= end                                                   # the whole list, like master data
        d = d[m].copy()
        for e, hide in rule.items():
            if e == '_status': continue
            late = (d[e] == '') | (d[e] > end); d.loc[late, hide] = ''
        if '_status' in rule: e, col, val = rule['_status']; keep = d[col].isin(['MISSED', 'OVERDUE']); d.loc[(d[e] == '') & ~keep, col] = val
        if t == 'batches':
            fin = s.table('batch_steps').assign(f=lambda x: x.finished_at.where((x.finished_at != '') & (x.finished_at <= end), '9')).groupby('batch_id').f.max(); po = s.table('production_orders').set_index('production_order_id').actual_finish; open_ = d.production_order_id.map(po).pipe(lambda x: (x == '') | (x > end)); und = (d.qa_decision_at == '') | (d.qa_decision_at > end)
            d.loc[und, ['qa_decision_at', 'rejection_reason', 'qa_reviewer_id']] = ''; d.loc[und, 'batch_status'] = 'UNDER TEST'; d.loc[open_, 'batch_status'] = 'IN PROCESS'; d.loc[open_, ['packed_tablets', 'packed_cartons', 'yield_pct', 'rework_count']] = ''
        if t == 'purchase_requisitions': d['requisition_status'] = 'OPEN'; d.loc[d.approved_on != '', 'requisition_status'] = 'APPROVED'; d.loc[d.ordered_on != '', 'requisition_status'] = 'ORDERED'; d.loc[d.cancelled_on != '', 'requisition_status'] = 'CANCELLED'
        if t == 'sales_orders': d['sales_order_status'] = 'OPEN'; d.loc[d.delivered_on != '', 'sales_order_status'] = 'DELIVERED'; d.loc[d.cancelled_on != '', 'sales_order_status'] = 'CANCELLED'
        if t == 'marketing_campaigns': d['campaign_status'] = 'RUNNING'; d.loc[d.starts_on > end, 'campaign_status'] = 'PLANNED'; d.loc[d.ends_on < day.isoformat(), 'campaign_status'] = 'FINISHED'
        if t == 'material_lots':
            u = d.released_date == ''; ins = s.table('qc_inspections').set_index('material_lot_id'); dec = d.material_lot_id.map(ins[ins.index != ''].decided_at).fillna(''); rej = (d.lot_status == 'REJECTED') & (dec != '') & (dec <= end); d.loc[u & ~rej, 'lot_status'] = 'QUARANTINE'
        if t == 'deviations': d.loc[d.closed_at == '', 'root_cause_category'] = 'UNDER INVESTIGATION'
        if t == 'safety_incidents': d.loc[d.closed_on == '', 'root_cause'] = 'UNDER INVESTIGATION'
        if t == 'capas': d.loc[~(pd.to_datetime(d.completed_date, errors='coerce') + pd.Timedelta(days=45) <= end), 'effectiveness_check'] = ''
        if t == 'qc_inspections': r = s.table('qc_results'); bad = set(r[(r.test_result == 'FAIL') & (r.tested_at <= end)].inspection_id); d['is_oos'] = d.inspection_id.isin(bad).astype(int).astype(str)
        return d[spec['columns']]
    def due(s, f, day):
        if f.get('starts_on') and day.isoformat() < f['starts_on']: return False
        w = f['frequency']; return w == 'daily' or (w == 'working_days' and day.weekday() != 6 and day.isoformat() not in s.cfg['closed_days']) or (w == 'weekly:SUN' and day.weekday() == 6) or (w == 'monthly:FIRST' and day.day == 1) or (w == 'monthly:LAST' and (day + dt.timedelta(days=1)).day == 1)
    def last_day(s): return dt.date.fromisoformat(s.table('utility_consumption').usage_date.max()[:10])
    def finance(s, name, day):
        """The files the finance team would send. A month that the dataset holds only in part is never sent as closed; its budget is brought back to the full month."""
        m = day.replace(day=1); end = (m + dt.timedelta(days=32)).replace(day=1) - dt.timedelta(days=1); c = s.table('monthly_costs'); c = c[c.month_start.str[:7] == f'{m:%Y-%m}']; fy = lambda q: (lambda y: f'FY{y}-{(y + 1) % 100:02d}')(q.year - (q.month < 4))
        if not len(c): return None
        import mis; plan = mis.approved_plan(s.home)                                                       # an approved Annual Operating Plan is the budget
        if name == 'finance_close':
            if end > s.last_day(): return None
            if m in plan: b = [plan[m]['cost'][e] for e in c.cost_element]; c = c.assign(budget_inr=[str(x) for x in b], variance_inr=[str(round(float(a) - x, 2)) for a, x in zip(c.actual_inr, b)])
            return {'monthly_costs': c[s.sheet(name, 'monthly_costs')].copy()}
        part = end.day / s.last_day().day if m <= s.last_day() < end else 1.0; y = m.year - (m.month < 4); cost = pd.DataFrame(dict(budget_id=[f'CBG-{m:%Y%m}-{i:02d}' for i in range(1, len(c) + 1)], month_start=m.isoformat(), cost_element=c.cost_element.values, cost_group=c.cost_group.values, budget_inr=[str(round(float(v) * part, 2 if part == 1 else 0)) for v in c.budget_inr], financial_year=fy(m)))
        if m in plan: cost['budget_inr'] = [str(plan[m]['cost'][e]) for e in cost.cost_element]
        d = s.table('dispatches'); d = d[(d.dispatch_date >= f'{y - 1}-04-01') & (d.dispatch_date < f'{y}-04-01')].assign(t=lambda x: x.tablets.astype(float), r=lambda x: x.revenue_inr.astype(float), k=lambda x: (x.dispatch_date.str[5:7].astype(int) - 4) % 12); rows = []
        for p in sorted(d.product_id.unique()):                                                         # last year's volume, evened out over three months, plus 5%; price of its last quarter plus 2%
            q = d[d.product_id == p]; v = q.groupby('k').t.sum().reindex(range(12), fill_value=0.0); z = q[q.k >= 9]; price = round(z.r.sum() / z.t.sum() * 1000 * 1.02, 2)
            for k in range(12): a = dt.date(y + (k > 8), (k + 3) % 12 + 1, 1); n = round((v[(k - 1) % 12] + v[k] + v[(k + 1) % 12]) / 3 * 1.05, -4); rows.append(dict(budget_id=f'SBG-{a:%Y%m}-{p[-3:]}', month_start=a.isoformat(), product_id=p, budget_tablets=str(int(n)), budget_price_inr_per_1000=str(price), budget_revenue_inr=str(round(n / 1000 * price, 2)), financial_year=fy(a)))
        for r in rows:
            a = dt.date.fromisoformat(r['month_start'])
            if a in plan: x = plan[a]['sales'][r['product_id']]; r.update(budget_tablets=str(x['tablets']), budget_price_inr_per_1000=str(x['price']), budget_revenue_inr=str(round(x['tablets'] / 1000 * x['price'], 2)))
        return {'cost_budget': cost, 'sales_budget': pd.DataFrame(rows).sort_values('budget_id')}
    def sheet(s, name, sh): return next(f for f in s.cfg['sources'] if f['name'] == name)['sheets'][sh]['columns']
    def since_last(s, f, day):
        """HR sends no file on Sundays and holidays, so the next file also holds call-outs from those days."""
        n = 1
        while n < 15 and not s.due(f, day - dt.timedelta(days=n)): n += 1
        return n
    def deliver(s, day, faults=None, at='05:20', out=None, only=None):
        out = Path(out or s.home / s.cfg['folders']['landing']); faults = faults or {}; made = []
        for i, f in enumerate(s.cfg['sources']):
            n = f['name']; fault = faults.get(n)
            if not s.due(f, day) or (only and n not in only) or fault == 'missing': continue
            real = day - dt.timedelta(days=1) if fault == 'stale' else day; rnd = random.Random(f'{n}{day}'); stem = f['pattern'].split('(')[0].replace(r'_\d{4}-\d{2}-\d{2}', f'_{real}').rstrip(' \\'); folder = out / f['system'].replace(' ', '_'); folder.mkdir(parents=True, exist_ok=True); plant = 'PH02' if fault == 'wrong_plant' else 'PH01'
            tabs = {}
            if f['frequency'].startswith('monthly'):
                tabs = s.finance(n, real)
                if not tabs: continue
            for sh, spec in () if tabs else f['sheets'].items():
                t = {'scada_equipment': 'sensor_readings_15min', 'scada_rooms': 'environmental_monitoring', 'utilities': 'utility_consumption', 'hr_attendance': 'shift_attendance'}.get(n, sh); tabs[sh] = s.cut(t, spec, real, f['holds_days'] if n != 'hr_attendance' else s.since_last(f, real))
            k = next(iter(tabs))
            if fault == 'renamed_column': old = f['sheets'][k]['columns'][2]; tabs[k] = tabs[k].rename(columns={old: old.replace('_', '') + '1'})
            if fault == 'new_column': tabs[k] = tabs[k].assign(shift_note='')
            if fault == 'few_rows': tabs[k] = tabs[k].head(max(2, len(tabs[k]) // 12))
            p = folder / f"{stem}{' (1)' if fault == 'copy' else ''}.{f['type']}"
            if f['type'] == 'csv':
                sep = ';' if fault == 'semicolon' else ','; text = tabs[k].to_csv(index=False, sep=sep, lineterminator='\n')
                if fault == 'cut': text = text[:int(len(text) * .61)]
                if fault == 'empty': text = ''
                if fault == 'damaged': text = '\x00\x01' + text[:200]
                write(p, text.encode('utf-8'))
            else:
                import openpyxl
                wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'export_info'
                for q in [('plant_id', plant), ('source_system', f['system']), ('data_origin', 'SYNTHETIC'), ('export_for', real.isoformat()), ('created_at', f'{day + dt.timedelta(days=1)} {at}:00')] + [(f'rows_{a}', len(b) + (40 if fault == 'cut' and a == k else 0)) for a, b in tabs.items()]: ws.append(q)
                for a, b in tabs.items():
                    ws = wb.create_sheet(a); ws.append(list(b.columns))
                    for q in b.itertuples(index=False): ws.append([num(x) for x in q])
                tmp = p.with_name('.building_' + p.name); wb.save(tmp); data = tmp.read_bytes(); os.replace(tmp, p)
                if fault == 'damaged': write(p, data[:len(data) // 2])
                if fault == 'empty': write(p, b'')
            if fault != 'downloading': m = dt.datetime.fromisoformat(f'{day + dt.timedelta(days=1)}T{at}') + dt.timedelta(minutes=rnd.randint(0, 35)); os.utime(p, (m.timestamp(), m.timestamp()))
            made.append(p.name)
        return made
def write(p, b):
    with open(p, 'wb') as f: f.write(b)
def num(x):
    if x == '': return None
    try: v = float(x); return int(v) if v == int(v) and '.' not in str(x) else v
    except ValueError: return x
if __name__ == '__main__':
    a = argparse.ArgumentParser(); a.add_argument('--day', required=True); a.add_argument('--dataset', default=str((HOME / 'dataset') if os.path.lexists(HOME / 'dataset') else HOME.parent / 'Pharma Plant Dataset v2')); a.add_argument('--home', default=str(HOME)); a.add_argument('--fault', action='append', default=[], metavar='source=fault'); a.add_argument('--only', action='append', metavar='source'); a = a.parse_args()
    print('\n'.join(Source(a.dataset, a.home).deliver(dt.date.fromisoformat(a.day), dict(x.split('=') for x in a.fault), only=a.only)))
