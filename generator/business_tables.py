#!/usr/bin/env python3
"""Makes the business tables: confirmations, requisitions, quotes, sales orders, invoices, receipts, payments, ledger and marketing.
Nothing stands alone. Every record starts from one that the plant already has: a finished step, a purchase order, a dispatch. SYNTHETIC.

  python3 business_tables.py <folder with the tables, .csv or .csv.gz> [output folder]
"""
import sys
from pathlib import Path
import numpy as np, pandas as pd
IN = Path(sys.argv[1]); OUT = Path(sys.argv[2] if len(sys.argv) > 2 else sys.argv[1]); OUT.mkdir(parents=True, exist_ok=True); D = pd.Timedelta(days=1)
FILE = {f.name.split('.')[0]: f for f in sorted(IN.rglob('*.csv*')) if f.name.endswith(('.csv', '.csv.gz'))}; PLAIN = FILE['batches'].suffix == '.csv'      # the feed is zipped, the dataset is not
def read(t): return pd.read_csv(FILE[t], dtype=str, keep_default_na=False)
num = lambda s: pd.to_numeric(s, errors='coerce'); at = lambda s: pd.to_datetime(s.replace('', None), errors='coerce'); d10 = lambda s: s.dt.strftime('%Y-%m-%d').fillna(''); full = lambda s: s.dt.strftime('%Y-%m-%d %H:%M:%S').fillna('')
rng = lambda n: np.random.default_rng(7100 + n)
def workday(s): return s + pd.to_timedelta((s.dt.weekday == 6).astype(int), unit='D')                    # nothing is booked on a Sunday
def ids(pre, n, w=6): return [f'{pre}-{i:0{w}d}' for i in range(1, n + 1)]
def r2(x): return np.round(np.asarray(x, dtype=float) + 1e-9, 2)
T = {}
START, END = pd.Timestamp('2024-04-01'), at(read('utility_consumption').usage_date).max()
# ---------------------------------------------------------------- operations
s = read('batch_steps'); b = read('batches').set_index('batch_id').production_order_id; g = rng(1); s = s[(s.step_status == 'COMPLETED') & (s.finished_at != '')].reset_index(drop=True); n = len(s); run = num(s.run_hours).fillna(0) * 60; same = s.input_unit == s.output_unit; crew = s.process_stage.map({'DISPENSING': 1.6, 'GRANULATION': 1.5, 'DRYING': .6, 'BLENDING': .8, 'COMPRESSION': 1.2, 'COATING': 1.1, 'PACKAGING': 4.0})
c = pd.DataFrame(dict(batch_step_id=s.batch_step_id, production_order_id=s.batch_id.map(b), equipment_id=s.equipment_id, posted_at=at(s.finished_at) + pd.to_timedelta(g.integers(4, 41, n), unit='m'), yield_qty=s.output_qty, unit=s.output_unit, scrap_qty=np.where(same, r2((num(s.input_qty) - num(s.output_qty)).clip(lower=0).fillna(0)), num(s.rejected_tablets).fillna(0)), scrap_unit=np.where(same, s.input_unit, 'tablets'), setup_minutes=g.integers(12, 46, n), machine_minutes=run.round().astype(int), labour_minutes=(run * crew * g.uniform(.93, 1.08, n)).round().astype(int)))
c = c[c.posted_at < END + D].sort_values(['posted_at', 'batch_step_id']).reset_index(drop=True); c.insert(0, 'confirmation_id', ids('CNF', len(c))); c['posted_at'] = full(c.posted_at); T['production_confirmations'] = c
e = read('equipment'); mach = e[e.process_stage.isin(['DISPENSING', 'GRANULATION', 'DRYING', 'BLENDING', 'COMPRESSION', 'COATING', 'PACKAGING'])].equipment_id.tolist(); days = pd.date_range(START, END); base = START.value // 60_000_000_000
def cover(q, a, z):
    """Minutes of each day that a machine was covered by at least one job."""
    out = {}
    for m, x in q.groupby('equipment_id'):
        f = np.zeros(len(days) * 1440 + 1, dtype=np.int32)
        i, j = [(at(x[k]).astype('datetime64[ns]').astype('int64') // 60_000_000_000 - base).clip(0, len(days) * 1440).to_numpy() for k in (a, z)]
        np.add.at(f, i, 1); np.add.at(f, j, -1); out[m] = (np.cumsum(f)[:-1] > 0).reshape(-1, 1440).sum(1)
    return out
al = read('batch_steps'); al.loc[al.finished_at == '', 'finished_at'] = str(END + D); use = cover(al[al.started_at != ''], 'started_at', 'finished_at'); w = read('equipment_downtime'); pl = cover(w[(w.is_unplanned.isin(['0', 'False'])) & (w.ended_at != '') & w.downtime_category.str.contains('MAINT|SERVICE|PREVENT', case=False)], 'started_at', 'ended_at'); R = []
for m in mach:
    u = use.get(m, np.zeros(len(days), int)); p = np.minimum(pl.get(m, np.zeros(len(days), int)), 1440 - u); R.append(pd.DataFrame(dict(capacity_id=[f'CAP-{x:%Y%m%d}-{m}' for x in days], work_date=days.strftime('%Y-%m-%d'), equipment_id=m, planned_service_minutes=p, available_minutes=1440 - p, used_minutes=u, utilisation_pct=np.round(100 * u / (1440 - p).clip(1), 1))))
T['capacity_daily'] = pd.concat(R).sort_values(['work_date', 'equipment_id']).reset_index(drop=True)
# ---------------------------------------------------------------- procurement
p = read('purchase_orders'); g = rng(2); n = len(p); od = at(p.order_date); ap = od - pd.to_timedelta(g.integers(0, 3, n), unit='D'); cr = ap - pd.to_timedelta(g.integers(1, 7, n), unit='D')
q = pd.DataFrame(dict(created_on=cr, material_id=p.material_id, requested_qty=num(p.ordered_qty), unit=p.unit, needed_by=at(p.promised_date), requested_by=np.where(g.random(n) < .88, 'MRP RUN', 'STORES'), approved_on=ap, ordered_on=od, purchase_order_id=p.purchase_order_id, cancelled_on=pd.NaT))
x = q.sample(frac=.05, random_state=3).copy(); x['created_on'] += pd.to_timedelta(g.integers(3, 25, len(x)), unit='D'); x['needed_by'] = x.created_on + pd.to_timedelta(g.integers(14, 45, len(x)), unit='D'); x['requested_by'] = 'STORES'; x['cancelled_on'] = x.created_on + pd.to_timedelta(g.integers(1, 6, len(x)), unit='D'); x[['approved_on', 'ordered_on']] = pd.NaT; x['purchase_order_id'] = ''
q = pd.concat([q, x[x.cancelled_on <= END]]); q['created_on'] = q.created_on.clip(lower=START); q = q.sort_values(['created_on', 'material_id'], kind='stable').reset_index(drop=True); q.insert(0, 'requisition_id', ids('REQ', len(q), 5))
sup = read('suppliers').set_index('supplier_id'); mat = read('materials').set_index('material_id'); po = p.set_index('purchase_order_id'); R = []; g = rng(3); cat = {k: sorted(v.index) for k, v in sup.groupby('category')}
for r in q[q.purchase_order_id != ''].itertuples():
    o = po.loc[r.purchase_order_id]; win = o.supplier_id; m = mat.loc[r.material_id]; pool = [z for z in dict.fromkeys([m.primary_supplier_id, m.secondary_supplier_id] + cat.get(sup.category[win], [])) if z != win][:1 + (g.random() < .45)]; lead = max(3, (at(pd.Series([o.promised_date]))[0] - r.ordered_on).days); price = float(o.unit_price_inr)
    for z in [win] + pool:
        good = z == win; R.append((r.requisition_id, z, r.created_on + D * int(g.integers(0, (r.ordered_on - r.created_on).days + 1)), price if good else round(price * g.uniform(.985, 1.13), 2), lead if good else int(max(3, lead + g.integers(-2, 13))), r.ordered_on, int(good)))
k = pd.DataFrame(R, columns=['requisition_id', 'supplier_id', 'quoted_on', 'quoted_price_inr', 'quoted_lead_days', 'decided_on', 'is_selected']); k['valid_until'] = k.decided_on + D * 30; k = k.sort_values(['quoted_on', 'requisition_id', 'supplier_id']).reset_index(drop=True); k.insert(0, 'quotation_id', ids('QTN', len(k), 5))
for z in ('quoted_on', 'decided_on', 'valid_until'): k[z] = d10(k[z])
q['requisition_status'] = np.where(q.purchase_order_id != '', 'ORDERED', 'CANCELLED')
for z in ('created_on', 'needed_by', 'approved_on', 'ordered_on', 'cancelled_on'): q[z] = d10(q[z])
T['purchase_requisitions'] = q[['requisition_id', 'created_on', 'material_id', 'requested_qty', 'unit', 'needed_by', 'requested_by', 'approved_on', 'ordered_on', 'purchase_order_id', 'cancelled_on', 'requisition_status']]
T['supplier_quotations'] = k[['quotation_id', 'requisition_id', 'supplier_id', 'quoted_on', 'quoted_price_inr', 'quoted_lead_days', 'valid_until', 'decided_on', 'is_selected']]
# ---------------------------------------------------------------- sales orders
cu = read('customers').set_index('customer_id'); d = read('dispatches'); d['c'] = num(d.cartons); d['v'] = num(d.revenue_inr); h = d.groupby('shipment_id', sort=False).agg(dispatch_date=('dispatch_date', 'first'), customer_id=('customer_id', 'first'), product_id=('product_id', 'first'), cartons=('c', 'sum'), net=('v', 'sum'), price=('price_inr_per_carton', 'first'), np=('product_id', 'nunique'), nk=('price_inr_per_carton', 'nunique')).reset_index(); assert (h.np == 1).all() and (h.nk == 1).all()
g = rng(4); n = len(h); seg = h.customer_id.map(cu.segment); dd = at(h.dispatch_date); lo, hi = seg.map({'EXPORT': 14, 'GOVERNMENT': 7}).fillna(2).astype(int), seg.map({'EXPORT': 36, 'GOVERNMENT': 21}).fillna(9).astype(int); o = h.copy(); o['order_date'] = (dd - pd.to_timedelta(g.integers(lo, hi), unit='D')).clip(lower=START); late = g.random(n) < .11
o['requested_date'] = np.where(late, dd - pd.to_timedelta(g.integers(1, 6, n), unit='D'), dd + pd.to_timedelta(g.integers(0, 4, n), unit='D')); o['requested_date'] = o[['requested_date', 'order_date']].max(axis=1); short = g.random(n) < .035; o['ordered_cartons'] = np.where(short, np.ceil(o.cartons * g.uniform(1.02, 1.12, n) / 10) * 10, o.cartons); o['delivered_on'] = dd; o['cancelled_on'] = pd.NaT
x = o.sample(frac=.02, random_state=5).copy(); x['order_date'] += pd.to_timedelta(g.integers(2, 30, len(x)), unit='D'); x['requested_date'] = x.order_date + pd.to_timedelta(g.integers(5, 20, len(x)), unit='D'); x['cancelled_on'] = x.order_date + pd.to_timedelta(g.integers(1, 5, len(x)), unit='D'); x['delivered_on'] = pd.NaT; x['shipment_id'] = ''; x['cartons'] = np.nan; o = pd.concat([o, x[x.cancelled_on <= END]]).sort_values(['order_date', 'shipment_id'], kind='stable').reset_index(drop=True); o.insert(0, 'sales_order_id', ids('SO', len(o), 5))
so = pd.DataFrame(dict(sales_order_id=o.sales_order_id, order_date=d10(o.order_date), customer_id=o.customer_id, product_id=o.product_id, ordered_cartons=o.ordered_cartons.astype(int), price_inr_per_carton=o.price, order_value_inr=r2(o.ordered_cartons * num(o.price)), requested_date=d10(o.requested_date), delivered_on=d10(o.delivered_on), shipment_id=o.shipment_id, delivered_cartons=o.cartons.map(lambda v: '' if v != v else str(int(v))), cancelled_on=d10(o.cancelled_on), sales_order_status=np.where(o.shipment_id != '', 'DELIVERED', 'CANCELLED'))); T['sales_orders'] = so; order_of = o[o.shipment_id != ''].set_index('shipment_id').sales_order_id
# ---------------------------------------------------------------- invoices, returns, receipts
exp = h.customer_id.map(cu.region) != 'DOMESTIC'; h['rate'] = np.where(exp, 0.0, np.where(dd >= pd.Timestamp('2025-09-22'), 5.0, 12.0)); h = h.sort_values(['dispatch_date', 'shipment_id']).reset_index(drop=True); h['invoice_id'] = ids('INV', len(h)); h['sales_order_id'] = h.shipment_id.map(order_of); term = h.customer_id.map(cu.segment).map({'WHOLESALER': 30, 'RETAIL CHAIN': 30, 'HOSPITAL': 45, 'GOVERNMENT': 60, 'EXPORT': 60}); inv = h.set_index('shipment_id')
L = d.sort_values(['dispatch_date', 'shipment_id', 'dispatch_line_id']).reset_index(drop=True); rate = L.shipment_id.map(inv.rate); L['tax'] = r2(L.v * rate / 100); L['invoice_id'] = L.shipment_id.map(inv.invoice_id); L['line'] = L.groupby('invoice_id').cumcount() + 1
il = pd.DataFrame(dict(invoice_line_id=L.invoice_id + '-' + L.line.map('{:02d}'.format), invoice_id=L.invoice_id, dispatch_line_id=L.dispatch_line_id, product_id=L.product_id, cartons=L.c.astype(int), price_inr_per_carton=L.price_inr_per_carton, net_inr=r2(L.v), gst_pct=rate, gst_inr=L.tax, gross_inr=r2(L.v + L.tax), invoice_date=L.dispatch_date))
S = il.groupby('invoice_id').agg(net=('net_inr', 'sum'), tax=('gst_inr', 'sum')); h['net'] = r2(h.invoice_id.map(S.net)); h['tax'] = r2(h.invoice_id.map(S.tax)); h['gross'] = r2(h.net + h.tax); h['idate'] = at(h.dispatch_date); h['due'] = h.idate + pd.to_timedelta(term, unit='D')
g = rng(6); x = il.sample(frac=.013, random_state=6).copy(); x['returned_on'] = workday(at(x.invoice_date) + pd.to_timedelta(g.integers(4, 24, len(x)), unit='D')); x['rc'] = np.maximum(1, np.round(x.cartons * g.uniform(.005, .05, len(x)))).astype(int); x['reason'] = g.choice(['DAMAGED IN TRANSIT', 'WRONG QUANTITY', 'PACK DEFECT', 'SHORT EXPIRY'], len(x), p=[.52, .26, .15, .07]); x['cn'] = r2(x.rc * num(x.price_inr_per_carton)); x['ct'] = r2(x.cn * x.gst_pct / 100); x = x[x.returned_on <= END].sort_values(['returned_on', 'invoice_line_id']).reset_index(drop=True)
T['customer_returns'] = pd.DataFrame(dict(return_id=ids('RET', len(x), 4), returned_on=d10(x.returned_on), invoice_line_id=x.invoice_line_id, returned_cartons=x.rc, return_reason=x.reason, credit_net_inr=x.cn, credit_gst_inr=x.ct, credit_gross_inr=r2(x.cn + x.ct))); cred = (x.cn + x.ct).groupby(x.invoice_id).sum(); ret = x.groupby('invoice_id').returned_on.max()
g = rng(7); sg = h.customer_id.map(cu.segment); mid = sg.map({'WHOLESALER': 3, 'RETAIL CHAIN': 1, 'HOSPITAL': 7, 'GOVERNMENT': 16, 'EXPORT': 4}); wide = sg.map({'WHOLESALER': 6, 'RETAIL CHAIN': 4, 'HOSPITAL': 8, 'GOVERNMENT': 13, 'EXPORT': 6}); pay = workday(h.due + pd.to_timedelta(np.round(g.normal(mid, wide)).clip(-6, 60).astype(int), unit='D')); back = h.invoice_id.map(ret); pay = workday(pd.concat([pay, back + D], axis=1).max(axis=1)); got = pay <= END; h['credit'] = h.invoice_id.map(cred).fillna(0); h['paid'] = r2(h.gross - h.credit)
T['customer_invoices'] = pd.DataFrame(dict(invoice_id=h.invoice_id, invoice_date=d10(h.idate), sales_order_id=h.sales_order_id, customer_id=h.customer_id, shipment_id=h.shipment_id, net_inr=h.net, gst_inr=h.tax, gross_inr=h.gross, due_date=d10(h.due), paid_on=d10(pay.where(got)), paid_inr=[repr(float(v)) if y else '' for v, y in zip(h.paid, got)], invoice_status=np.where(got, 'PAID', 'UNPAID')))
T['invoice_lines'] = il[['invoice_line_id', 'invoice_id', 'invoice_date', 'dispatch_line_id', 'product_id', 'cartons', 'price_inr_per_carton', 'net_inr', 'gst_pct', 'gst_inr', 'gross_inr']]
z = h[got].assign(on=pay[got]).sort_values(['on', 'invoice_id']).reset_index(drop=True); T['customer_receipts'] = pd.DataFrame(dict(receipt_id=ids('RCP', len(z)), received_on=d10(z.on), customer_id=z.customer_id, invoice_id=z.invoice_id, amount_inr=z.paid, payment_method=np.where(z.customer_id.map(cu.region) != 'DOMESTIC', 'WIRE TRANSFER', np.where(z.paid >= 200000, 'RTGS', 'NEFT'))))
z = p[p.payment_date != ''].sort_values(['payment_date', 'purchase_order_id']).reset_index(drop=True); a = num(z.invoice_amount_inr); T['supplier_payments'] = pd.DataFrame(dict(payment_id=ids('PAY', len(z), 5), paid_on=z.payment_date, supplier_id=z.supplier_id, purchase_order_id=z.purchase_order_id, amount_inr=r2(a), payment_method=np.where(a >= 200000, 'RTGS', 'NEFT')))
# ---------------------------------------------------------------- marketing
g = rng(8); prod = read('products').set_index('product_id').product_name; KIND = [('TRADE FAIR', 'WHOLESALER', (3, 7)), ('DISTRIBUTOR OFFER', 'WHOLESALER', (30, 60)), ('HOSPITAL OUTREACH', 'HOSPITAL', (40, 75)), ('RETAIL DISPLAY', 'RETAIL CHAIN', (30, 60)), ('EXPORT OUTREACH', 'EXPORT', (30, 70)), ('TENDER SUPPORT', 'GOVERNMENT', (25, 50))]; R = []; i = 0
for qs in pd.date_range(START, END, freq='QS'):
    for f in g.permutation(sorted(prod.index))[:3]:
        kd, sgm, (lo_, hi_) = KIND[i % 6]; i += 1; st = workday(pd.Series([qs + D * int(g.integers(3, 35))]))[0]; ln = int(g.integers(lo_, hi_ + 1)); R.append((f'{kd.title()}, {prod[f].split()[0]}, Q{(qs.month - 4) // 3 % 4 + 1} FY{qs.year - (qs.month < 4)}-{(qs.year - (qs.month < 4) + 1) % 100:02d}', kd, f, sgm, st - D * int(g.integers(12, 30)), st, st + D * ln, int(g.integers(20, 71)) * 10000))
m = pd.DataFrame(R, columns=['campaign_name', 'campaign_type', 'product_id', 'target_segment', 'created_on', 'starts_on', 'ends_on', 'budget_inr']); m['created_on'] = m.created_on.clip(lower=START); m = m.sort_values('created_on', kind='stable').reset_index(drop=True); m.insert(0, 'campaign_id', ids('CMP', len(m), 3)); MIX = {'TRADE FAIR': (['EVENT', 'TRAVEL', 'PRINT'], [.6, .25, .15]), 'DISTRIBUTOR OFFER': (['TRADE DISCOUNT', 'PRINT', 'TRAVEL'], [.6, .2, .2]), 'HOSPITAL OUTREACH': (['TRAVEL', 'PRINT', 'MEETINGS'], [.5, .2, .3]), 'RETAIL DISPLAY': (['PRINT', 'DISPLAY UNITS', 'TRAVEL'], [.3, .5, .2]), 'EXPORT OUTREACH': (['TRAVEL', 'DIGITAL', 'MEETINGS'], [.45, .3, .25]), 'TENDER SUPPORT': (['TENDER FEES', 'TRAVEL', 'PRINT'], [.5, .3, .2])}; R = []
for r in m.itertuples():
    ds = [x for x in pd.date_range(r.starts_on, min(r.ends_on, END)) if x.weekday() != 6]; whole = [x for x in pd.date_range(r.starts_on, r.ends_on) if x.weekday() != 6]; tot = r.budget_inr * g.uniform(.82, 1.09); ks, ps = MIX[r.campaign_type]; wt = g.gamma(1.4, 1, len(whole)); wt /= wt.sum()
    for x, f in zip(whole, wt):
        if x <= END and f * tot >= 300: R.append((x, r.campaign_id, g.choice(ks, p=ps), round(f * tot, 2)))
w = pd.DataFrame(R, columns=['spent_on', 'campaign_id', 'spend_type', 'amount_inr']).sort_values(['spent_on', 'campaign_id'], kind='stable').reset_index(drop=True); w['spent_on'] = d10(w.spent_on); w.insert(0, 'spend_id', ids('MSP', len(w), 5)); T['marketing_spend'] = w
def camp(day, f, sgm):
    k = m[(m.starts_on <= day) & (m.ends_on + 21 * D >= day) & (m.product_id == f) & (m.target_segment == sgm)]; return k.campaign_id.iloc[-1] if len(k) else ''
g = rng(9); R = []
for r in o[(o.shipment_id != '')].itertuples():
    sgm = cu.segment[r.customer_id]; day = max(START, r.order_date - D * int(g.integers(2, 13))); k = camp(day, r.product_id, sgm)
    if g.random() < (.85 if k else .3): R.append((day, r.customer_id, r.product_id, r.ordered_cartons, float(r.price), k, r.order_date, 'WON', '', r.sales_order_id))
W = len(R); tmpl = o[o.shipment_id != '']
for r in tmpl.sample(n=int(W * .75), random_state=9, replace=True).itertuples():
    day = r.order_date + D * int(g.integers(-20, 21)); day = max(START, day); shut = day + D * int(g.integers(4, 30))
    if day <= END: R.append((day, r.customer_id, r.product_id, round(r.ordered_cartons * g.uniform(.4, 1.5) / 10) * 10, round(float(r.price) * g.uniform(1.0, 1.06), 2), camp(day, r.product_id, cu.segment[r.customer_id]), shut, 'LOST', g.choice(['PRICE', 'DELIVERY TIME', 'STOCK ELSEWHERE', 'NO REPLY'], p=[.45, .22, .15, .18]), ''))
y = pd.DataFrame(R, columns=['received_on', 'customer_id', 'product_id', 'requested_cartons', 'quoted_price_inr', 'campaign_id', 'closed_on', 'outcome', 'lost_reason', 'sales_order_id']).sort_values(['received_on', 'customer_id'], kind='stable').reset_index(drop=True); y['requested_cartons'] = y.requested_cartons.astype(int).clip(lower=10); y['channel'] = g.choice(['EMAIL', 'PHONE', 'VISIT', 'PORTAL'], len(y), p=[.4, .25, .2, .15]); y.insert(0, 'enquiry_id', ids('ENQ', len(y), 5)); op = y.closed_on > END; y.loc[op, ['lost_reason', 'sales_order_id']] = ''; y.loc[op, 'outcome'] = 'OPEN'; y.loc[op, 'closed_on'] = pd.NaT
for z in ('received_on', 'closed_on'): y[z] = d10(y[z])
T['sales_enquiries'] = y[['enquiry_id', 'received_on', 'channel', 'customer_id', 'product_id', 'campaign_id', 'requested_cartons', 'quoted_price_inr', 'closed_on', 'outcome', 'lost_reason', 'sales_order_id']]
m['campaign_status'] = np.where(m.ends_on < END, 'FINISHED', np.where(m.starts_on <= END, 'RUNNING', 'PLANNED'))
for z in ('created_on', 'starts_on', 'ends_on'): m[z] = d10(m[z])
T['marketing_campaigns'] = m
# ---------------------------------------------------------------- ledger
ACC = [('110000', 'Bank', 'ASSET'), ('120000', 'Customers', 'ASSET'), ('130000', 'Raw and packing material stock', 'ASSET'), ('210000', 'Suppliers', 'LIABILITY'), ('220000', 'GST on sales', 'LIABILITY'), ('230000', 'Expenses owed', 'LIABILITY'), ('300000', 'Owner capital', 'EQUITY'), ('400000', 'Sales, India', 'INCOME'), ('410000', 'Sales, export', 'INCOME'), ('420000', 'Sales returns', 'INCOME'), ('500000', 'Material used', 'EXPENSE'), ('510000', 'Material written off', 'EXPENSE'), ('600000', 'Energy and water', 'EXPENSE'), ('650000', 'Marketing', 'EXPENSE')]; T['gl_accounts'] = pd.DataFrame(ACC, columns=['gl_account', 'account_name', 'account_type']); CC = [('CC-100', 'Production', 'Production'), ('CC-200', 'Utilities', 'Engineering'), ('CC-500', 'Sales and marketing', 'Sales')]; T['cost_centres'] = pd.DataFrame(CC, columns=['cost_centre', 'cost_centre_name', 'responsible_department']); J = []
def book(kind, day, ref, *lines): J.append((day, kind, ref, [x for x in lines if abs(x[2]) >= .005]))
for r in p[p.invoice_date != ''].itertuples(): book('SUPPLIER INVOICE', r.invoice_date, r.purchase_order_id, ('130000', '', float(r.invoice_amount_inr)), ('210000', '', -float(r.invoice_amount_inr)))
for r in T['supplier_payments'].itertuples(): book('SUPPLIER PAYMENT', r.paid_on, r.payment_id, ('210000', '', r.amount_inr), ('110000', '', -r.amount_inr))
for r in h.itertuples(): book('CUSTOMER INVOICE', f'{r.idate:%Y-%m-%d}', r.invoice_id, ('120000', '', r.gross), ('410000' if cu.region[r.customer_id] != 'DOMESTIC' else '400000', 'CC-500', -r.net), ('220000', '', -r.tax))
for r in T['customer_receipts'].itertuples(): book('CUSTOMER RECEIPT', r.received_on, r.receipt_id, ('110000', '', r.amount_inr), ('120000', '', -r.amount_inr))
for r in T['customer_returns'].itertuples(): book('CREDIT NOTE', r.returned_on, r.return_id, ('420000', 'CC-500', r.credit_net_inr), ('220000', '', r.credit_gst_inr), ('120000', '', -r.credit_gross_inr))
mv = read('inventory_movements'); mv = mv[mv.material_id != ''].assign(v=lambda x: num(x.value_inr), d=lambda x: x.posted_at.str[:10]); a = round(mv[mv.movement_type.str[:3] == '561'].v.sum(), 2); book('OPENING BALANCE', f'{START:%Y-%m-%d}', 'OPENING-STOCK', ('130000', '', a), ('300000', '', -a))
for k_, a in mv[mv.movement_type.str[:3] == '551'].groupby('d').v.sum().items(): book('STOCK WRITTEN OFF', k_, f'WOF-{k_}', ('510000', 'CC-100', round(-a, 2)), ('130000', '', round(a, 2)))
mc = read('material_consumption'); v = num(mc.cost_inr).groupby(mc.issued_at.str[:10]).sum()
for k_, a in v.items(): book('MATERIAL USED', k_, f'USE-{k_}', ('500000', 'CC-100', round(a, 2)), ('130000', '', -round(a, 2)))
ut = read('utility_consumption'); v = num(ut.cost_inr).fillna(0).groupby(ut.usage_date.str[:10]).sum()
for k_, a in v.items(): book('ENERGY AND WATER', k_, f'UTL-{k_}', ('600000', 'CC-200', round(a, 2)), ('230000', '', -round(a, 2)))
v = w.groupby('spent_on').amount_inr.sum()
for k_, a in v.items(): book('MARKETING', k_, f'MKT-{k_}', ('650000', 'CC-500', round(a, 2)), ('230000', '', -round(a, 2)))
J.sort(key=lambda x: (x[0], x[1], x[2])); R = []
for i, (day, kind, ref, lines) in enumerate(J, 1):
    if day > f'{END:%Y-%m-%d}' or not lines: continue
    for n_, (acc, cc, a) in enumerate(lines, 1): R.append((f'DOC-{i:06d}-{n_}', f'DOC-{i:06d}', day, kind, ref, acc, cc, round(a, 2) if a > 0 else 0.0, round(-a, 2) if a < 0 else 0.0))
T['journal_entries'] = pd.DataFrame(R, columns=['journal_line_id', 'document_no', 'posted_on', 'document_type', 'reference', 'gl_account', 'cost_centre', 'debit_inr', 'credit_inr'])
if __name__ == '__main__':
    for t, x in T.items(): x.to_csv(OUT / (t + ('.csv' if PLAIN else '.csv.gz')), index=False, compression=None if PLAIN else {'method': 'gzip', 'mtime': 1}, lineterminator='\n'); print(f'{t:26}{len(x):7,}')
