"""Turns the simulated plant into linked tables. Usage: python build.py <output_folder>"""
import sys, os, pickle, collections
import numpy as np, pandas as pd
from config import *
import sim
from sim import DATES, DTYPE, WORK, MON, SEAS_RH, ND

import keyed; from keyed import K, at
X = sim.simulate(); r = K('build', rng('build'))
def places(g, tag, lam, hi):
    """Starting slots of planted sensor faults: first the published period, then the days after it at the same rate."""
    at(tag, 'old')
    for _ in range(int(g.poisson(lam))): yield int(g.integers(0, N0 - hi))
    if EXT:
        at(tag, 'new')
        for _ in range(int(g.poisson(lam * (N - N0) / N0))): yield N0 + int(g.integers(0, N - N0 - hi))
    at(tag)
B, STEPS, PAR, MM, UU = X['B'], X['steps'], X['params'], X['M'], X['U']; ALL = {**MM, **UU}
T, META = collections.OrderedDict(), {}
END_TS = ts(N)
def add(name, group, desc, df, pk, fks=None, date=None):
    df = pd.DataFrame(df).reset_index(drop=True)
    if date:
        k = pd.to_datetime(df[date]); y = np.where(k.dt.month >= 4, k.dt.year, k.dt.year - 1); df['financial_year'] = [f'FY{a}-{str(a + 1)[2:]}' for a in y]
    df['data_origin'] = ORIGIN; T[name] = df; META[name] = dict(group=group, desc=desc, pk=pk, fks=fks or {}); return df
def day(d): return START + pd.Timedelta(days=int(d))
def cut(slot, key): return tsj(slot, key) if slot is not None and slot < N else pd.NaT
def seq(prefix, n, w=6): return [f'{prefix}-{i:0{w}d}' for i in range(1, n + 1)]

# ------------------------------------------------------------------ master data
cal = pd.DataFrame(dict(calendar_date=DATES[:DAYS])); d_ = cal.calendar_date.dt
cal['day_type'] = DTYPE[:DAYS]; cal['month_start'] = d_.to_period('M').dt.start_time; cal['financial_month'] = (d_.month - 4) % 12 + 1; cal['financial_quarter'] = 'Q' + ((cal.financial_month - 1) // 3 + 1).astype(str)
cal['weekday'] = d_.day_name(); cal['season'] = np.select([d_.month.isin([6, 7, 8, 9]), d_.month.isin([11, 12, 1, 2]), d_.month.isin([3, 4, 5])], ['MONSOON', 'WINTER', 'SUMMER'], 'POST-MONSOON')
cal['is_partial_year'] = (cal.calendar_date >= '2026-04-01').astype(int); add('calendar', 'Master Data', 'One row per calendar day', cal, 'calendar_date', date='calendar_date')
add('rooms', 'Master Data', 'Classified and support rooms', [dict(room_id=k, room_name=v[0], cleanroom_class='UNCLASSIFIED' if k in ('R-WHSE', 'R-UTIL', 'R-QCLB') else 'Grade D equivalent', temp_max_c=25.0 if k != 'R-UTIL' else None, rh_max_pct={'R-WHSE': 60., 'R-UTIL': None, 'R-QCLB': 60.}.get(k, 55.), dp_min_pa=10. if v[4] else None) for k, v in ROOMS.items()], 'room_id')
add('products', 'Master Data', 'Finished tablets made at the plant', [dict(product_id=k, product_name=v['name'], dosage_form='Tablet', process_route='WET GRANULATION' if v['wet'] else 'DIRECT COMPRESSION', film_coated=int(v['coat'] > 0), core_weight_mg=v['core'], coated_weight_mg=v['core'] + v['coat'], batch_size_tablets=v['batch'], pack_type='10 x 10 PVC blister carton', shelf_life_months=36 if k != 'FG-104' else 24, hardness_target_n=v['hard'], std_press_rate_k_tab_h=v['press'], transfer_price_inr_per_1000=v['price']) for k, v in PRODUCTS.items()], 'product_id')
add('suppliers', 'Master Data', 'Approved suppliers (fictional)', [dict(supplier_id=k, supplier_name=v[0], category=v[1], qualification_status='APPROVED', payment_terms_days=v[6]) for k, v in SUPPLIERS.items()], 'supplier_id')
add('customers', 'Master Data', 'Customers (fictional)', [dict(customer_id=k, customer_name=v[0], segment=v[1], region=v[2]) for k, v in CUSTOMERS.items()], 'customer_id')
add('materials', 'Master Data', 'Raw and packaging materials', [dict(material_id=k, material_name=v[0], material_type=v[1], unit=v[2], base_price_inr=v[3], shelf_life_days=v[4], standard_lead_time_days=v[5], primary_supplier_id=v[6], secondary_supplier_id=v[7]) for k, v in MATERIALS.items()], 'material_id', {'primary_supplier_id': 'suppliers', 'secondary_supplier_id': 'suppliers'})
bom = [dict(product_id=p, material_id=m, qty_per_batch=round(PRODUCTS[p]['batch'] * q / 1e6, 3), qty_per_1000_tablets=round(q / 1000, 6), unit='kg', issue_stage='DISPENSING') for p, f in FORMULA.items() for m, q in f.items()]
bom += [dict(product_id=p, material_id=m, qty_per_batch=round(PRODUCTS[p]['batch'] / 1000 * q, 3), qty_per_1000_tablets=q, unit=MATERIALS[m][2], issue_stage='PACKAGING') for p in PRODUCTS for m, q in PACK.items()]
bom = pd.DataFrame(bom); bom.insert(0, 'bom_line_id', seq('BOM', len(bom), 3)); add('bill_of_materials', 'Master Data', 'Standard quantity of each material per batch', bom, 'bom_line_id', {'product_id': 'products', 'material_id': 'materials'})
add('equipment', 'Equipment and Maintenance', 'Equipment and asset master', [dict(equipment_id=k, equipment_name=v['desc'], equipment_class=v['cls'], process_stage=v['stage'], room_id=v['room'], criticality=v['crit'], rated_capacity=v['cap'] or None, capacity_unit=v['unit'] or None, rated_power_kw=v['kw'] or None, installed_on=pd.Timestamp(v['inst']), pm_interval_days=v['pmint'], qualification_status='QUALIFIED', has_condition_sensors=int(k in ALL and not k.startswith('WBT'))) for k, v in EQUIP.items()], 'equipment_id', {'room_id': 'rooms'})

# ------------------------------------------------------------------ workforce
emp, n = [], 0
ROLE = {'Production': 'Machine operator', 'Packaging': 'Packaging operator', 'Quality Control': 'Analyst', 'Quality Assurance': 'QA officer', 'Maintenance': 'Technician', 'Warehouse': 'Store assistant'}
for dep, (c, pay) in CREWS.items():
    for i in range(c):
        n += 1; lead = i % 9 == 0
        emp.append(dict(employee_id=f'EMP-{n:03d}', department=dep, role=('Supervisor' if dep not in ('Quality Assurance',) else 'QA manager') if lead else ROLE[dep], crew='ABC'[i % 3], hire_date=pd.Timestamp('2017-05-01') + pd.Timedelta(days=int(r.integers(0, 2300))), monthly_pay_inr=int(round(pay * (1.7 if lead else 1) * r.uniform(.88, 1.15), -2))))
add('employees', 'Workforce', 'Employees by department and crew (no personal names)', emp, 'employee_id'); E = pd.DataFrame(emp)
att, present = [], {}
for d in range(-1, DAYS):
    at('att', d)
    if d >= 0 and DTYPE[d] != 'WORKING': continue
    if d < 0: continue
    wk = d // 7; hot = MON[d] in (10, 11, 5); u = r.random((len(emp), 3)); dt = DATES[d]
    for i, e in enumerate(emp):
        sh = ('A', 'B', 'C')[('ABC'.index(e['crew']) + wk) % 3]
        if e['department'] == 'Warehouse': sh = 'A' if sh == 'C' else sh
        st = 'ABSENT' if u[i, 0] < .018 else 'LEAVE' if u[i, 0] < .018 + (.075 if hot else .048) else 'PRESENT'; ot = 0.0
        if st == 'PRESENT':
            present.setdefault((e['department'], d, sh), []).append(e['employee_id'])
            if u[i, 1] < .06: ot = float([1, 2, 2, 4][int(u[i, 2] * 4)])
        att.append((dt, sh, e['employee_id'], e['department'], st, 8.0 if st == 'PRESENT' else 0.0, ot))
ATT_COLS = 0
def finish_attendance():
  global A
  A = pd.DataFrame(sorted(att, key=lambda a: (a[0], a[2])), columns=['work_date', 'shift', 'employee_id', 'department', 'attendance_status', 'regular_hours', 'overtime_hours']); A.insert(0, 'attendance_id', seq('ATT', len(A)))
  add('shift_attendance', 'Workforce', 'Daily attendance and maintenance call-outs; a working day runs 06:00 to 06:00', A, 'attendance_id', {'employee_id': 'employees', 'work_date': 'calendar'}, 'work_date')
def shift_of(slot):
    s = int(slot) - 24; return s // SPD, 'ABC'[(s % SPD) // 32]
def who(dep, slot, k=0):
    d, sh = shift_of(slot)
    for s2 in (sh, 'A', 'B', 'C'):
        L = present.get((dep, d, s2))
        if L: return L[int(r.integers(len(L)))]
    L = E.employee_id[E.department == dep].tolist(); return L[int(r.integers(len(L)))]

busy = collections.defaultdict(list)
def free_person(dep, a, b, d, sh):
    c = [p for p in present.get((dep, d, sh), []) if all(b < x or a > y for x, y in busy[p])]
    if not c: return None
    lo = min(len(busy[p]) for p in c); c = [p for p in c if len(busy[p]) <= lo + 3]; p = c[int(r.integers(len(c)))]; busy[p].append((a, b)); return p
callout = {}
def technician(t, dur):
    d, sh = shift_of(t); b = min(t + max(dur, 1), 24 + ((t - 24) // 32 + 1) * 32)
    p = free_person('Maintenance', t, b, d, sh)
    if p: return p
    ids = E.employee_id[E.department == 'Maintenance'].tolist(); here = {x for s2 in 'ABC' for x in present.get(('Maintenance', d, s2), [])}
    c = [x for x in ids if x not in here and all(b < u or t > v for u, v in busy[x])]; p = c[int(r.integers(len(c)))]; busy[p].append((t, b)); callout.setdefault((d, p), [sh, 0.0]); callout[d, p][1] = min(12.0, callout[d, p][1] + max(1.0, dur / 4)); return p
# ------------------------------------------------------------------ identifiers
byb = collections.defaultdict(list)
for i, s in enumerate(STEPS): s['i'] = i; byb[s['batch']].append(s)
cnt = collections.Counter()
for b in B:
    a = byb[b['k']][0]['start']; y = fy(ts(a))[4:6]; cnt[y] += 1; b['id'] = f"B{int(y):02d}{cnt[y]:05d}"
B = [b for b in B if byb[b['k']][0]['start'] < N]; BID = {b['k']: b['id'] for b in B}; BK = {b['k']: b for b in B}

# ------------------------------------------------------------------ maintenance orders
mo = []
for e, m in ALL.items():
    for x in m.pm:
        if x['planned'] >= DAYS or (x['start'] is not None and x['start'] >= N): continue
        mo.append(dict(eq=e, t=x['start'] if x['start'] is not None else x['planned'] * SPD + 36, typ=x['kind'], x=x))
    for x in m.bd:
        if x['start'] < N: mo.append(dict(eq=e, t=x['start'], typ='BREAKDOWN', x=x))
for e in ('DGS-01', 'LAB-01', 'LAB-02', 'LAB-03'):
    at('cal', e)
    d = int(r.integers(5, 80))
    while d < DAYS:
        at('cal', e, d)
        a = d + int(r.integers(0, 6))
        while DTYPE[a] != 'WORKING': a += 1
        if a < DAYS: mo.append(dict(eq=e, t=a * SPD + 36, typ='PREVENTIVE' if e == 'DGS-01' else 'CALIBRATION', x=dict(planned=d, start=a * SPD + 36, dur=int(EQUIP[e]['pmh'] * 4), w0=.2, w1=.1, status='COMPLETED')))
        d += EQUIP[e]['pmint']
mo.sort(key=lambda z: (z['t'], z['eq'])); parent, prv, brk_t, spr = [], [], [], []
def vib(e, w): return EQUIP[e]['vib'] * (1 + 1.55 * np.clip(w - .3, 0, 1.4) ** 1.4)
for i, z in enumerate(mo, 1):
    at('mo', z['eq'], z['t'], z['typ'], z['x']['planned'] if 'planned' in z['x'] else None)
    oid = f'MO-{i:05d}'; x = z['x']; x['oid'] = oid; e = z['eq']; miss = x.get('status') == 'MISSED'; endslot = None if miss else z['t'] + x['dur']; infl = 1 + .05 * z['t'] / SPD / 365; parts = 0; done = endslot is not None and endslot < N
    if done:
        k = 0 if z['typ'] == 'CALIBRATION' else int(r.integers(1, 3)) if z['typ'] in ('PREVENTIVE', 'BREAKDOWN') and r.random() < (.75 if z['typ'] == 'BREAKDOWN' else .55) else 4 if z['typ'] == 'OVERHAUL' else 0
        for sp in r.choice(SPARE_CLS[EQUIP[e]['cls']], size=min(k, len(SPARE_CLS[EQUIP[e]['cls']])), replace=False):
            c = round(SPARES[f'SP-{sp:02d}'][1] * infl * r.normal(1, .04), 2); q = 1 if sp in (4, 7, 9) and z['typ'] != 'OVERHAUL' else int(r.integers(1, 4)); parts += c * q; spr.append(dict(order_id=oid, spare_part_id=f'SP-{sp:02d}', quantity=q, unit_cost_inr=c, total_cost_inr=round(c * q, 2)))
    ext = 0 if not done else 1150000 if z['typ'] == 'OVERHAUL' else round(float(r.lognormal(10, .5)), 0) if r.random() < (.12 if z['typ'] == 'BREAKDOWN' else .9 if z['typ'] == 'CALIBRATION' else .05) else 0
    hrs = 0 if not done else round(x['dur'] / 4 * int(r.integers(1, 4 if z['typ'] == 'BREAKDOWN' else 3)), 2); start = None if miss else tsj(z['t'], e); fin_ = tsj(endslot, e) if done else pd.NaT; real = (fin_ - start).total_seconds() / 3600 if done else None; tech = None if miss else technician(z['t'], x['dur'])
    parent.append(dict(order_id=oid, equipment_id=e, order_type=z['typ'], created_at=tsj(z['t'], e) if z['typ'] == 'BREAKDOWN' else day(x['planned']), started_at=start, finished_at=fin_, duration_hours=round(real, 2) if done else None, status='MISSED' if miss else 'CLOSED' if done else 'IN PROGRESS', technician_id=None if miss else tech, labour_hours=hrs, parts_cost_inr=round(parts, 2), external_service_cost_inr=float(ext), total_cost_inr=round(parts + ext, 2)))
    if z['typ'] == 'BREAKDOWN':
        bk = x['batch'] if x['batch'] in BID else None; wrk = int(WORK[z['t']:z['t'] + x['dur']].sum()) / 4; st = EQUIP[e]['stage']; rate = (PRODUCTS[BK[bk]['prod']]['press'] * EQUIP[e]['cap'] / 190 if st == 'COMPRESSION' else PACK_RATE * EQUIP[e]['cap'] / 120) if bk is not None and st in ('COMPRESSION', 'PACKAGING') else None
        resp = int(r.integers(3, 11)) if x['dur'] <= 2 else int(r.integers(8, 28)); brk_t.append(dict(order_id=oid, equipment_id=e, batch_id=BID.get(bk), reported_at=tsj(z['t'], e), response_minutes=resp, repair_hours=round(real - resp / 60, 2) if done else None, failure_mode=x['mode'], cause_category='WEAR' if x['kind'] == 'WEAR' else 'RANDOM FAULT', severity='MAJOR' if x['dur'] > 16 else 'MODERATE' if x['dur'] > 6 else 'MINOR', production_hours_lost=wrk, estimated_tablets_lost=None if rate is None else int(wrk * rate * 1000)))
    else:
        late = None if miss else z['t'] // SPD - x['planned']
        prv.append(dict(order_id=oid, equipment_id=e, plan_type=z['typ'], planned_date=day(x['planned']), actual_date=None if miss else day(z['t'] // SPD), days_late=late, compliance_status='MISSED' if miss else 'ON TIME' if late <= 7 else 'LATE', vibration_before_mm_s=None if miss or z['typ'] == 'CALIBRATION' or e == 'DGS-01' else round(vib(e, x['w0']) * r.normal(1, .03), 2), vibration_after_mm_s=None if not done or z['typ'] == 'CALIBRATION' or e == 'DGS-01' else round(vib(e, x['w1']) * r.normal(1, .03), 2), checklist_result=None if not done else 'PASS' if r.random() < .94 else 'PASS WITH OBSERVATION'))
add('maintenance_orders', 'Equipment and Maintenance', 'Every maintenance order: preventive, breakdown, overhaul and calibration', parent, 'order_id', {'equipment_id': 'equipment', 'technician_id': 'employees'}, 'created_at')
add('preventive_maintenance', 'Equipment and Maintenance', 'Plan compliance for each planned order', prv, 'order_id', {'order_id': 'maintenance_orders', 'equipment_id': 'equipment'}, 'planned_date')
for (d, p), (sh, h) in callout.items():
    old = next((k for k, a in enumerate(att) if a[2] == p and a[0] == DATES[d]), None) if DTYPE[d] == 'WORKING' else None
    if old is not None: att.pop(old)
    att.append((DATES[d], sh, p, 'Maintenance', 'CALL-OUT', 0.0, round(h * 4) / 4))
finish_attendance()
CALW = [(z['eq'], z['t'], z['t'] + z['x']['dur']) for z in mo if z['typ'] == 'CALIBRATION']
def free_slot(t, eq=None):
    while not WORK[t] or any(e == eq and a - 1 <= t <= b + 1 for e, a, b in CALW): t += 1
    return t
add('spare_parts', 'Equipment and Maintenance', 'Spare part master', [dict(spare_part_id=k, spare_part_name=v[0], base_cost_inr=v[1]) for k, v in SPARES.items()], 'spare_part_id')
spr = pd.DataFrame(spr); spr.insert(0, 'usage_id', seq('SPU', len(spr), 5)); add('spare_parts_usage', 'Equipment and Maintenance', 'Spare parts used on each order', spr, 'usage_id', {'order_id': 'maintenance_orders', 'spare_part_id': 'spare_parts'})

# ------------------------------------------------------------------ purchase orders, lots, incoming QC
S_ = [X['rm'], X['pm']]; po, lots = [], []
for z, s in enumerate(S_):
    for p in s.po:
        if p['day'] < DAYS: po.append((p['day'], z, p))
    for L in s.lots:
        if L['recv'] < DAYS: L['z'] = z; lots.append(L)
po.sort(key=lambda a: (a[0], a[2]['mat'])); PID = {(z, p['k']): f'PUR-{i:05d}' for i, (_, z, p) in enumerate(po, 1)}
lots.sort(key=lambda L: (L['recv'], L['mat'])); ch = collections.Counter()
for L in lots:
    ch[L['mat']] += 1; L['id'] = f"{L['mat']}-L{ch[L['mat']]:03d}"
gl = {(L['z'], L['po']): L for L in lots if L['po'] is not None}; rows = []
for d, z, p in po:
    at('po', z, p['k'])
    L = gl.get((z, p['k'])); M_ = MATERIALS[p['mat']]; got = p['got'] if L else None; amt = None if not L or L['bad'] else round(p['got'] * p['price'], 2); idt = None if amt is None else p['recv'] + 2
    pay = None if idt is None else idt + SUPPLIERS[p['sup']][6] + int(r.integers(-3, 9))
    rows.append(dict(purchase_order_id=PID[z, p['k']], order_date=day(d), supplier_id=p['sup'], material_id=p['mat'], ordered_qty=p['qty'], unit=M_[2], unit_price_inr=p['price'], order_value_inr=round(p['qty'] * p['price'], 2), promised_date=day(p['due']), received_date=day(p['recv']) if L else pd.NaT, received_qty=got, days_late=max(0, p['recv'] - p['due']) if L else None, order_status='OPEN' if not L else 'RETURNED TO SUPPLIER' if L['bad'] and L['rel'] < DAYS else 'RECEIVED', invoice_amount_inr=amt if idt is not None and idt < DAYS else None, invoice_date=day(idt) if idt is not None and idt < DAYS else pd.NaT, payment_date=day(pay) if pay is not None and pay < DAYS else pd.NaT))
add('purchase_orders', 'Procurement and Inventory', 'Purchase orders with receipt, invoice and payment dates', rows, 'purchase_order_id', {'supplier_id': 'suppliers', 'material_id': 'materials'}, 'order_date')
insp, res, dev = [], [], []
def result(iid, test, val, lo, hi, unit, run, ok, at, analyst, eq=None, note=None): res.append(dict(inspection_id=iid, test_name=test, test_run=run, result_value=None if val is None else round(float(val), 3), lower_limit=lo, upper_limit=hi, unit=unit, test_result='PASS' if ok else 'FAIL', tested_at=at, analyst_id=analyst, instrument_id=eq, remark=note))
rows = []
for L in lots:
    at('lot', L['z'], L['k'])
    typ = MATERIALS[L['mat']][1]; dec = None if L['opening'] else L['rel'] if L['rel'] < DAYS else None; L['insp'] = None
    if not L['opening']:
        L['insp'] = iid = f"QCI-R{len(insp) + 1:05d}"; at0 = L['recv'] * SPD + 60; an0 = who('Quality Control', at0); DL = L['rel'] * SPD + int(r.integers(36, 60)); hp = f"LAB-0{int(r.integers(1, 3))}"; tq = DL
        while tq > L['rel'] * SPD + 30: tq = free_slot(at0 + int(r.integers(20, (L['rel'] - L['recv']) * SPD - 40)), hp)
        an = who('Quality Control', tq); tst = tsj(tq, L['id'])
        insp.append(dict(inspection_id=iid, inspection_type='INCOMING MATERIAL', material_lot_id=L['id'], batch_id=None, sampled_at=tsj(at0, L['id']), decided_at=tsj(DL, L['id']) if dec is not None else pd.NaT, decision='PENDING' if dec is None else 'REJECTED' if L['bad'] else 'APPROVED', analyst_id=an0, is_oos=int(L['bad'] and dec is not None)))
        if dec is not None:
            bad = L['bad']
            if typ == 'API':
                b1 = bad and r.random() < .5; result(iid, 'Assay', r.uniform(96.6, 97.9) if b1 else L['pot'], 98.0, 102.0, '%', 1, not b1, tst, an, hp); result(iid, 'Loss on drying', L['moist'], None, .8, '%', 1, True, tst, an); result(iid, 'Particle size D90', r.uniform(152, 170) if bad and not b1 else L['d90'], None, 150.0, 'micron', 1, not (bad and not b1), tst, an); result(iid, 'Total impurities', min(r.gamma(4, .03), .46), None, .5, '%', 1, True, tst, an, hp)
            elif typ in ('EXCIPIENT', 'COATING'): result(iid, 'Loss on drying', r.uniform(7.1, 9) if bad else L['moist'], None, 7.0, '%', 1, not bad, tst, an); result(iid, 'Microbial count', r.lognormal(3, .8) if r.random() else 0, None, 1000., 'cfu/g', 1, True, tst, an)
            else: result(iid, 'Print and visual defects', r.uniform(1.1, 3) if bad else min(r.gamma(2, .12), .94), None, 1.0, '%', 1, not bad, tst, an); result(iid, 'Dimension deviation', min(abs(r.normal(0, .25)), .93), None, 1.0, 'mm', 1, True, tst, an)
            if bad: dev.append(dict(t=DL + 4, batch=None, lot=L['id'], eq=None, typ='SUPPLIER QUALITY', desc=f"{MATERIALS[L['mat']][0]} lot failed incoming inspection", sev='MAJOR', cause='SUPPLIER', order=None))
    rows.append(dict(material_lot_id=L['id'], material_id=L['mat'], supplier_id=L['sup'], purchase_order_id=None if L['po'] is None else PID[L['z'], L['po']], received_date=day(L['recv']), manufactured_date=day(L['made']), expiry_date=day(L['exp']), received_qty=L['qty'], unit=MATERIALS[L['mat']][2], unit_price_inr=L['price'], lot_status='RELEASED' if L['opening'] or (dec is not None and not L['bad']) else 'QUARANTINE' if dec is None else 'REJECTED', released_date=day(L['rel']) if (L['opening'] or dec is not None) and not L['bad'] else pd.NaT, is_opening_stock=int(L['opening']), api_d90_micron=None if L['d90'] is None else round(L['d90'], 1), api_potency_pct=None if L['pot'] is None else round(L['pot'], 2)))
add('material_lots', 'Procurement and Inventory', 'Each received lot, its supplier and release status', rows, 'material_lot_id', {'material_id': 'materials', 'supplier_id': 'suppliers', 'purchase_order_id': 'purchase_orders'}, 'received_date'); LOTDF = T['material_lots']

# ------------------------------------------------------------------ finished-product testing and release
for b in B:
    at('test', b['k'])
    f = b['final']; v = PRODUCTS[b['prod']]; b['rel'] = None; b['status'] = None; b['insp'] = None
    if f >= N: b['status'] = 'IN PROCESS'; continue
    if b['reject'] and b['reject'][0] == 'IN-PROCESS': b['relp'] = f + int(r.integers(3, 9)) * SPD; b['fail'] = b['reject'][2]
    else:
        b['insp'] = iid = f"QCI-F{b['id'][1:]}"; at0 = free_slot(f + 2); an = who('Quality Control', at0); qd = int(r.integers(3, 7)); tslot = f + int(r.integers(SPD, qd * SPD)); hp = f"LAB-0{int(r.integers(1, 3))}"; hd = b['hard'] / v['hard'] - 1
        vals = [('Assay', r.normal(100, .6) + .35 * (b['pot'] - 99.6), 95., 105., '%', hp), ('Content uniformity AV', 4.1 + 3.1 * max(b['rsd'] - 2, 0) + 2.4 * max(b['wr'] - 1.1, 0) + r.gamma(2, .7), None, 15., 'AV', hp),
                ('Dissolution', min(101., 94 - .34 * (b['d90'] - 96) - 16 * hd - 1.4 * (b['lod'] - 2.1) - 2.0 * max(b['ep'] - 2.5, 0) + r.normal(0, 1.9)), 80., None, '%', 'LAB-03'), ('Related substances', .1 + r.gamma(3, .025), None, .5, '%', hp),
                ('Water content', b['lod'] + .5 + r.normal(0, .12), None, 5., '%', None), ('Microbial count', r.lognormal(2.6, .9), None, 1000., 'cfu/g', None)]
        vals = [(x[0], round(float(x[1]), 3), *x[2:]) for x in vals]
        fail = [x for x in vals if (x[2] is not None and x[1] < x[2]) or (x[3] is not None and x[1] > x[3])]; lab = (not fail) and r.random() < .009; late = tslot < N
        extra = int(r.integers(6, 16)) if fail or lab else 0; tz = [free_slot(max(tslot, at0 + 4) + int(r.integers(0, 40)), x[5]) for x in vals]; late = max(tz) < N; rz = free_slot(max(tz) + 3 * SPD, (fail or vals)[0][5]); dq0 = max(f // SPD + qd + extra + 1, max(tz) // SPD + 1, rz // SPD + 1 if fail or lab else 0)
        while DTYPE[min(dq0, ND - 1)] != 'WORKING': dq0 += 1
        dslot = dq0 * SPD + int(r.integers(35, 66))
        for i, x in enumerate(vals):
            if not late: break
            bad = x in fail; val = x[1]; lx = lab and i == 0
            if lx: val = r.choice([r.uniform(92.6, 94.8), r.uniform(105.2, 107)])
            result(iid, *x[:1], val, *x[2:5], 1, not (bad or lx), tsj(tz[i], b['id']), who('Quality Control', tz[i]), x[5], 'Invalidated: laboratory error confirmed' if lx and dslot < N else None)
            if (bad or lx) and rz < N: result(iid, x[0], x[1] if lx else x[1] + (-1 if x[2] is not None and x[1] < x[2] else 1) * abs(r.normal(0, .3)), *x[2:5], 2, not bad if lx else False, tsj(rz, b['id']), who('Quality Control', rz), x[5], 'Retest after investigation')
        if late and (fail or lab): b['dev'].append(('OOS', tz[next((i for i, x in enumerate(vals) if x in fail), 0)] + 2, f"{(fail or vals)[0][0]} out of specification", 'LAB-03' if fail and fail[0][0] == 'Dissolution' else hp, 'CRITICAL' if fail else 'MINOR')); b['oos'] = 'CONFIRMED' if fail else 'LAB ERROR'
        b['fail'] = f"{fail[0][0]} out of specification" if fail else None; b['relp'] = dslot + int(r.integers(1, 4)) * SPD; b['qcd'] = dslot; b['oosf'] = int(late and bool(fail or lab)); b['an'] = an; b['at0'] = at0; b['late'] = late
    at('minor', b['k'])
    for tp_, pr_, tx_ in (('LINE CLEARANCE', .028, ['Label from previous batch found at line clearance', 'Cleaning status tag missing', 'Component left on line after changeover']), ('SAMPLING', .017, ['Sample taken later than planned', 'Sample label incomplete']), ('MATERIAL HANDLING', .020, ['Container count did not match on first check', 'Damaged drum found at issue', 'Spillage during transfer'])):
        if r.random() < pr_: b['dev'].append((tp_, f + int(r.integers(3, 30)), str(r.choice(tx_)), None, 'MINOR'))
    if r.random() < .085: b['dev'].append(('DOCUMENTATION', f + 6, r.choice(['Missing signature in batch record', 'Late entry in batch record', 'Wrong date entered in batch record']), None, 'MINOR'))
    for s in byb[b['k']]:
        if s['lost'] > 16 and s['stage'] in ('GRANULATION', 'DRYING', 'COATING'): b['dev'].append(('EQUIPMENT', s['end'], f"{EQUIP[s['eq']]['desc']} stopped for {s['lost'] / 4:.1f} h with product inside", s['eq'], 'MAJOR'))
    for tp, t, ds, eq, sv in b['dev']:
        at('dev', b['k'], tp, str(ds), eq)
        o = next((x['oid'] for x in (ALL[eq].bd if eq in ALL else []) if x['batch'] == b['k'] and x['start'] <= t and tp == 'EQUIPMENT' and 'oid' in x), None)
        cause = {'DOCUMENTATION': 'HUMAN ERROR', 'LINE CLEARANCE': 'HUMAN ERROR', 'SAMPLING': 'HUMAN ERROR', 'MATERIAL HANDLING': 'HUMAN ERROR' if r.random() < .6 else 'PROCESS', 'EQUIPMENT': 'EQUIPMENT'}.get(tp) or ('LABORATORY' if tp == 'OOS' and b.get('oos') == 'LAB ERROR' else 'MATERIAL' if (tp == 'OOS' and b.get('d90', 0) > 108) else 'EQUIPMENT' if max((s['wear'] for s in byb[b['k']] if s['eq'] == eq), default=0) > .5 else 'PROCESS')
        dd = dict(t=t, batch=b['k'], lot=None, eq=eq, typ=tp, desc=ds, sev=sv, cause=cause, order=o); dd['close'] = (t // SPD + int(r.integers(2, 7) if sv == 'MINOR' else r.integers(3, 14 if sv != 'CRITICAL' else 22))) * SPD + int(r.integers(36, 67))
        if tp in ('OOS',): dd['close'] = max(dd['close'], b['qcd'])
        b['relp'] = max(b['relp'], (dd['close'] // SPD + 1) * SPD + 44); dev.append(dd)
    at('rel', b['k'])
    while DTYPE[min(b['relp'] // SPD, ND - 1)] != 'WORKING': b['relp'] += SPD
    b['relp'] = b['relp'] // SPD * SPD + int(r.integers(36, 68))
    if b['relp'] < N: b['rel'] = b['relp']; b['status'] = 'REJECTED' if b['fail'] else 'RELEASED'
    else: b['status'] = 'UNDER TEST'
    if b['insp']: q = b['qcd'] < N; insp.append(dict(inspection_id=b['insp'], inspection_type='FINISHED PRODUCT', material_lot_id=None, batch_id=b['id'], sampled_at=tsj(b['at0'], b['id']), decided_at=tsj(b['qcd'], b['id']) if q else pd.NaT, decision='PENDING' if not q else 'REJECTED' if b['fail'] else 'APPROVED', analyst_id=b['an'], is_oos=b['oosf'])) if b['at0'] < N else None
# ------------------------------------------------------------------ room conditions; every excursion gets a deviation
from scipy.signal import lfilter
def ar(g, n, phi, sd): return lfilter([1], [1, -phi], g.normal(0, sd * np.sqrt(1 - phi ** 2), n))
stamps = pd.date_range(START, periods=N, freq='15min'); gr_ = K('rooms', rng('rooms')); at('rooms'); rows = []
hr = np.arange(0, N, 16); sr = SEAS_RH[:DAYS].repeat(SPD)
for k, v in ROOMS.items():
    if v[1] is None: continue
    dn = np.isin(UU[v[1]].state[:N], (3, 4)); ex = lfilter([.10], [1, -.90], dn.astype(float)); rh = v[3] + 1.5 * sr + ar(gr_, N, .97, 1.5) + ex * (16 + 9 * sr); te = v[2] + ar(gr_, N, .97, .45) + ex * 3.6; dp = v[4] * (1 - .8 * ex) + ar(gr_, N, .9, .7)
    rows.append(pd.DataFrame(dict(reading_at=stamps[hr], room_id=k, temperature_c=te[hr].round(2), relative_humidity_pct=rh[hr].round(1), differential_pressure_pa=dp[hr].round(1) if v[4] else None, is_excursion=((te[hr] > 25) | (rh[hr] > (60 if k in ('R-WHSE', 'R-QCLB') else 55)) | ((dp[hr] < 10) if v[4] else False)).astype(int))))
Q = pd.concat(rows).sort_values(['reading_at', 'room_id']).reset_index(drop=True); at('roomgap'); n0_ = int((Q.reading_at < END0 + pd.Timedelta(days=1)).sum()); ms = gr_.choice(n0_, 110, replace=False)
if EXT: ms = np.concatenate([ms, n0_ + gr_.choice(len(Q) - n0_, int(110 * (len(Q) - n0_) / n0_), replace=False)])
Q.loc[ms, ['temperature_c', 'relative_humidity_pct']] = np.nan; Q.loc[ms, 'is_excursion'] = 0; Q.insert(0, 'reading_id', np.arange(1, len(Q) + 1))
Q_ROOM = Q
for k, v in ROOMS.items():
    x = ((Q_ROOM[(Q_ROOM.room_id == k) & (Q_ROOM.is_excursion == 1)].reading_at - START).dt.total_seconds() // 900).astype(int).tolist(); prev_ = -999
    for t in x:
        at('room', k, t)
        if t - prev_ > 48:
            hit = next((y for y in UU[v[1]].bd + UU[v[1]].pm if y.get('oid') and y['start'] is not None and y['start'] <= t < y['start'] + y['dur'] + 40), None); brk = hit is not None and 'mode' in hit
            dev.append(dict(t=t + int(r.integers(1, 9)), batch=None, lot=None, eq=v[1] if hit else None, room=k, typ='ENVIRONMENT', desc=f"{v[0]} room out of limits" + (' after air handler breakdown' if brk else ' during air handler service' if hit else ''), sev='MAJOR' if k not in ('R-WHSE', 'R-QCLB') else 'MINOR', cause='EQUIPMENT' if brk else 'PLANNED WORK' if hit else 'WEATHER OR ROOM LOAD', order=hit['oid'] if hit else None))
        prev_ = t
dev = sorted((z for z in dev if z['t'] < N), key=lambda z: z['t']); rows, capa = [], []
for i, z in enumerate(dev, 1):
    at('devrow', z['typ'], z['batch'], z['lot'], z.get('room'), str(z['desc']), z['t'])
    z['id'] = f'DEV-{i:05d}'; c = z.get('close') or (z['t'] // SPD + int(r.integers(5, 40))) * SPD + int(r.integers(36, 67)); z['close'] = c; cl = c < N; cid = None
    if z['sev'] != 'MINOR' and r.random() < (.75 if z['sev'] == 'CRITICAL' else .42) and cl:
        cid = f'CAPA-{len(capa) + 1:04d}'; due = c // SPD + int(r.integers(25, 80)); fin = due + int(r.normal(-2, 11)); fin = max(fin, c // SPD + 5)
        act = {'EQUIPMENT': 'Shorten preventive maintenance interval and replace worn part', 'MATERIAL': 'Tighten particle size limit with supplier', 'PROCESS': 'Revise process parameter range and retrain operators', 'SUPPLIER': 'Supplier audit and corrective action request', 'LABORATORY': 'Retrain analyst and review test method', 'HUMAN ERROR': 'Retrain operators and simplify the form', 'PLANNED WORK': 'Plan air handler service outside production hours', 'WEATHER OR ROOM LOAD': 'Review room humidity set points for the monsoon'}[z['cause']]
        capa.append(dict(capa_id=cid, deviation_id=z['id'], action_type='CORRECTIVE' if r.random() < .6 else 'PREVENTIVE', action_description=act, owner_department={'EQUIPMENT': 'Maintenance', 'MATERIAL': 'Quality Assurance', 'SUPPLIER': 'Quality Assurance', 'LABORATORY': 'Quality Control'}.get(z['cause'], 'Production'), opened_date=day(c // SPD), due_date=day(due), completed_date=day(fin) if fin < DAYS else pd.NaT, capa_status='CLOSED' if fin < DAYS else 'OVERDUE' if due < DAYS else 'OPEN', effectiveness_check=None if fin + 45 >= DAYS else 'EFFECTIVE' if r.random() < .86 else 'NOT EFFECTIVE', cost_inr=float(round(r.lognormal(10.2, .8), -2))))
    rows.append(dict(deviation_id=z['id'], raised_at=tsj(z['t'], z['id']), deviation_type=z['typ'], severity=z['sev'], batch_id=BID.get(z['batch']), material_lot_id=z['lot'], equipment_id=z['eq'], room_id=z.get('room'), maintenance_order_id=z['order'], description=z['desc'], root_cause_category=z['cause'] if cl else 'UNDER INVESTIGATION', closed_at=tsj(c, z['id']) if cl else pd.NaT, deviation_status='CLOSED' if cl else 'OPEN', raised_by=who('Quality Assurance', z['t'])))
DEVROWS = rows
# ------------------------------------------------------------------ inventory of finished goods and dispatch
fg = collections.defaultdict(list); disp = []; rel = collections.defaultdict(list)
for b in B:
    if b['status'] == 'RELEASED' and b['packed']: rel[b['rel'] // SPD].append(b)
for d in range(DAYS):
    for b in rel[d]: fg[b['prod']].append([b, b['packed'] // 100])
    if DTYPE[d] not in ('WORKING',): continue
    for p in PRODUCTS:
        at('ship', d, p)
        st = [x for x in fg[p] if x[1] > 0 and x[0]['rel'] // SPD < d]; tot = sum(x[1] for x in st)
        if tot < 800 or r.random() > .40 * (1.15 if tot > 90000 else 1): continue
        q = int(max(200, round(tot * r.uniform(.12, .42), -2))); c = r.choice(list(CUSTOMERS), p=[.24, .15, .17, .1, .16, .07, .07, .04]); sid = f"SHP-{d:04d}{p[-1]}"
        for x in st:
            if q <= 0: break
            a = min(q, x[1]); x[1] -= a; q -= a; pr = PRODUCTS[p]['price'] / 10 * (1 + .035 * d / 365) * (1.12 if CUSTOMERS[c][1] == 'EXPORT' else .93 if CUSTOMERS[c][1] == 'GOVERNMENT' else 1)
            disp.append(dict(shipment_id=sid, dispatch_date=day(d), customer_id=c, product_id=p, batch_id=x[0]['id'], cartons=a, tablets=a * 100, price_inr_per_carton=round(pr, 2), revenue_inr=round(a * round(pr, 2), 2)))
D = pd.DataFrame(disp); D.insert(0, 'dispatch_line_id', seq('DSP', len(D), 5))

# ------------------------------------------------------------------ production tables
rows = []
for i, q in enumerate(X['plan']):
    m0 = q['month'].start_time; bs = [b for b in B if ts(byb[b['k']][0]['start']).to_period('M') == q['month'] and b['prod'] == q['prod']]; part = q['month'] == END.to_period('M') and END != END.to_period('M').end_time.normalize()
    n_ = q['n'] if not part else int(round(q['n'] * (sum(DTYPE[k] == 'WORKING' for k in range(DAYS) if DATES[k].to_period('M') == q['month']) / q['wd'])))
    pk = [b for b in B if b['packed'] and b['final'] < N and ts(b['final'] - 1).to_period('M') == q['month'] and b['prod'] == q['prod']]; plt = n_ * PRODUCTS[q['prod']]['batch']
    rows.append(dict(plan_id=f'PLN-{i + 1:04d}', month_start=m0, product_id=q['prod'], planned_batches=n_, planned_tablets=plt, started_batches=len(bs), packed_batches=len(pk), packed_tablets=sum(b['packed'] for b in pk), plan_attainment_pct=round(100 * sum(b['packed'] for b in pk) / plt, 1), is_partial_month=int(part)))
add('production_plan', 'Production and Quality', 'Monthly plan against actual by product', rows, 'plan_id', {'product_id': 'products', 'month_start': 'calendar'}, 'month_start')
ordr, bmr = [], []
for i, b in enumerate(B, 1):
    at('batch', b['k'])
    ss = byb[b['k']]; s0 = ss[0]['start']; f = b['final']; v = PRODUCTS[b['prod']]; b['po'] = f'PRO-{i:05d}'
    ordr.append(dict(production_order_id=b['po'], product_id=b['prod'], order_quantity_tablets=v['batch'], plan_month=b['month'].start_time, planned_start=ts(b['planned']), actual_start=tsj(s0, ss[0]['eq']), actual_finish=cut(f, ss[-1]['eq']), start_delay_hours=round((s0 - b['planned']) / 4, 2), delay_reason=None if s0 - b['planned'] < 48 else 'MATERIAL SHORTAGE' if any(w['batch'] == b['k'] for w in X['waits']) else 'CAPACITY BACKLOG', order_status='COMPLETED' if f < N else 'IN PROCESS', priority='HIGH' if r.random() < .12 else 'NORMAL'))
    c = [s for s in ss if s['stage'] == 'COMPRESSION' and s['end'] < N]; theo = v['batch']; pkd = b['packed'] if f < N else None
    bmr.append(dict(batch_id=b['id'], production_order_id=b['po'], product_id=b['prod'], batch_size_kg=round(b['core_kg'], 2), theoretical_tablets=theo, manufactured_date=ts(s0).normalize(), expiry_date=(ts(s0) + pd.DateOffset(months=36 if b['prod'] != 'FG-104' else 24)).normalize(), packed_tablets=pkd, packed_cartons=None if pkd is None else pkd // 100, yield_pct=None if not pkd else round(pkd / theo * 100, 2), rework_count=len(b['rework']) if f < N else None, qa_decision_at=tsj(b['rel'], b['id']) if b['rel'] else pd.NaT, batch_status=b['status'], rejection_reason=b.get('fail') if b['status'] == 'REJECTED' else None, qa_reviewer_id=who('Quality Assurance', b['rel']) if b['rel'] else None))
add('production_orders', 'Production and Quality', 'One production order per batch', ordr, 'production_order_id', {'product_id': 'products'}, 'actual_start')
add('batches', 'Production and Quality', 'Batch manufacturing record header and final status', bmr, 'batch_id', {'production_order_id': 'production_orders', 'product_id': 'products', 'qa_reviewer_id': 'employees'}, 'manufactured_date')
OPS, segs = collections.defaultdict(list), []
for s in STEPS:
    if s['start'] >= N or s['batch'] not in BID: continue
    a, z_ = s['start'], min(s['end'], N)
    while a < z_:
        b_ = min(z_, 24 + ((a - 24) // 32 + 1) * 32)
        if WORK[a]: segs.append((a, b_, s))
        a = b_
for a, b_, s in sorted(segs, key=lambda q: (q[0], q[2]['i'])):
    at('seg', a, s['i'])
    d, sh = shift_of(a); o = free_person('Packaging' if s['stage'] == 'PACKAGING' else 'Production', a, b_, d, sh); assert o, 'no free operator'; OPS[s['i']].append((a, b_, sh, o, d))
rows, keep, no = [], {}, collections.Counter()
for s in sorted(STEPS, key=lambda s: (s['batch'], s['start'])):
    at('step', s['i'])
    if s['start'] >= N or s['batch'] not in BID: continue
    no[s['batch']] += 1; done = s['end'] < N; sid = f"{BID[s['batch']]}-S{no[s['batch']]:02d}"; keep[s['i']] = sid; dep = 'Packaging' if s['stage'] == 'PACKAGING' else 'Production'; s['sid'] = sid; m = MM[s['eq']]; seg = m.state[s['start']:s['end']]
    s['runh'] = float((seg == 1).sum() / 4)
    rows.append(dict(batch_step_id=sid, batch_id=BID[s['batch']], step_no=no[s['batch']], process_stage=s['stage'], is_rework=int(s['rework']), equipment_id=s['eq'], started_at=tsj(s['start'], s['eq']), finished_at=cut(s['end'], s['eq']), run_hours=s['runh'] if done else None, breakdown_hours=s['lost'] / 4 if done else None, input_qty=round(s['qin'], 3) if done else None, input_unit=s['ui'] if done else None, output_qty=round(s['qout'], 3) if done else None, output_unit=s['uo'] if done else None, rejected_tablets=s.get('rej') if done else None, step_status='COMPLETED' if done else 'IN PROGRESS', operator_id=OPS[s['i']][0][3], verified_by=who('Quality Assurance', s['start'])))
add('batch_steps', 'Production and Quality', 'Each process step of each batch, with quantities', rows, 'batch_step_id', {'batch_id': 'batches', 'equipment_id': 'equipment', 'operator_id': 'employees', 'verified_by': 'employees'}, 'started_at')
ho = [dict(batch_step_id=keep[s['i']], handover_no=k + 1, work_date=DATES[d], shift=sh, operator_id=o, from_at=tsj(a, s['eq']) if a == s['start'] else ts(a), to_at=(tsj(b_, s['eq']) if s['end'] < N else pd.NaT) if b_ == min(s['end'], N) else ts(b_)) for s in STEPS if s['i'] in keep for k, (a, b_, sh, o, d) in enumerate(OPS[s['i']])]
ho = pd.DataFrame(ho); ho.insert(0, 'assignment_id', seq('ASN', len(ho))); add('batch_step_operators', 'Production and Quality', 'Operator on each step in each shift, including handovers', ho, 'assignment_id', {'batch_step_id': 'batch_steps', 'operator_id': 'employees', 'work_date': 'calendar'}, 'work_date')
P = [dict(batch_step_id=keep[p['step']], batch_id=BID[p['batch']], parameter_name=p['name'], measured_value=p['val'], lower_limit=p['lo'], upper_limit=p['hi'], unit=p['unit'], within_limits=int(p['lo'] <= p['val'] <= p['hi'])) for p in PAR if p['step'] in keep and STEPS[p['step']]['end'] < N]
P = pd.DataFrame(P); P.insert(0, 'parameter_id', seq('PRM', len(P))); add('process_parameters', 'Production and Quality', 'In-process readings and limits for each step', P, 'parameter_id', {'batch_step_id': 'batch_steps', 'batch_id': 'batches'})
rows = []
for b in B:
    if b['final'] >= N: continue
    ss = byb[b['k']]; c = [s for s in ss if s['stage'] == 'COMPRESSION'][0]; co = sum(s['rej'] for s in ss if s['stage'] == 'COATING'); pk = [s for s in ss if s['stage'] == 'PACKAGING']; th = PRODUCTS[b['prod']]['batch']; cr = c['rej']; pr = sum(s.get('rej', 0) for s in pk); smp = sum(s.get('samples', 0) for s in pk); inproc = 0 if b['packed'] else c['qout']
    rows.append(dict(batch_id=b['id'], product_id=b['prod'], completed_on=ts(b['final']).normalize() if b['final'] < N else day(DAYS - 1), theoretical_tablets=th, compression_reject_tablets=cr, coating_reject_tablets=co, packaging_reject_tablets=pr, in_process_scrap_tablets=inproc, qc_sample_tablets=smp, packed_tablets=b['packed'], process_loss_tablets=th - cr - co - pr - inproc - smp - b['packed'], yield_pct=round(b['packed'] / th * 100, 2), saleable_tablets=b['packed'] if b['status'] == 'RELEASED' else 0 if b['status'] == 'REJECTED' else None, cycle_time_hours=round((b['final'] - ss[0]['start']) / 4, 2)))
add('production_output', 'Production and Quality', 'Tablet balance for each completed batch', rows, 'batch_id', {'batch_id': 'batches', 'product_id': 'products', 'completed_on': 'calendar'}, 'completed_on')
rows = []
for s in STEPS:
    at('pack', s['i'])
    if s['stage'] != 'PACKAGING' or s['i'] not in keep or s['end'] >= N: continue
    rate = PACK_RATE * (1.12 if PRODUCTS[BK[s['batch']]['prod']]['core'] < 300 else 1) * EQUIP[s['eq']]['cap'] / 120
    rows.append(dict(packaging_id=f"PKG-{keep[s['i']]}", batch_step_id=keep[s['i']], batch_id=BID[s['batch']], equipment_id=s['eq'], started_at=tsj(s['start'], s['eq']), finished_at=tsj(s['end'], s['eq']), input_tablets=int(s['qin']), packed_tablets=int(s['qout']), blisters=int(s['qout'] // 10), cartons=int(s['qout'] // 100), rejected_tablets=int(s['rej']), reject_pct=round(100 * s['rej'] / s['qin'], 3), line_speed_k_tab_h=round(s['qout'] / 1000 / max(s['runh'], .25), 1), standard_speed_k_tab_h=round(rate, 1), label_reconciliation_pct=round(float(np.clip(r.normal(99.9, .06), 99.6, 100)), 2), serialised_lot=BID[s['batch']]))
add('packaging_operations', 'Production and Quality', 'Blister and carton line results', rows, 'packaging_id', {'batch_step_id': 'batch_steps', 'batch_id': 'batches', 'equipment_id': 'equipment'}, 'started_at')
iss = []
for z, s in enumerate(S_):
    for q in s.issues:
        if q['slot'] < N and q['batch'] in BID: L = s.lots[q['lot']]; iss.append((q['slot'], q['batch'], q['mat'], L, q['qty']))
iss.sort(key=lambda a: (a[0], a[1], a[2])); STD = {(a, b): q for a, b, q in bom[['product_id', 'material_id', 'qty_per_batch']].itertuples(index=False)}
SEQ = {(s['batch'], s['start']): s['eq'] for s in STEPS}
C = pd.DataFrame([dict(batch_id=BID[b], material_id=m, material_lot_id=L['id'], issued_at=tsj(t, SEQ[b, t]), quantity=q, unit=MATERIALS[m][2], unit_price_inr=L['price'], cost_inr=round(q * L['price'], 2)) for t, b, m, L, q in iss]); C.insert(0, 'consumption_id', seq('CON', len(C)))
add('material_consumption', 'Procurement and Inventory', 'Material lots used in each batch', C, 'consumption_id', {'batch_id': 'batches', 'material_id': 'materials', 'material_lot_id': 'material_lots'}, 'issued_at')
q = pd.DataFrame(insp); q['s'] = q.sampled_at; q = q.sort_values('s').drop(columns='s'); add('qc_inspections', 'Production and Quality', 'Quality inspections of incoming lots and finished batches', q, 'inspection_id', {'material_lot_id': 'material_lots', 'batch_id': 'batches', 'analyst_id': 'employees'}, 'sampled_at')
R = pd.DataFrame(res); R = R[R.inspection_id.isin(q.inspection_id)].sort_values('tested_at', kind='stable').reset_index(drop=True); R.insert(0, 'result_id', seq('RES', len(R))); add('qc_results', 'Production and Quality', 'Each laboratory test and retest', R, 'result_id', {'inspection_id': 'qc_inspections', 'analyst_id': 'employees', 'instrument_id': 'equipment'}, 'tested_at')

add('deviations', 'Production and Quality', 'Quality deviations, root causes and closure', DEVROWS, 'deviation_id', {'batch_id': 'batches', 'material_lot_id': 'material_lots', 'equipment_id': 'equipment', 'room_id': 'rooms', 'maintenance_order_id': 'maintenance_orders', 'raised_by': 'employees'}, 'raised_at')
add('capas', 'Production and Quality', 'Corrective and preventive actions', capa, 'capa_id', {'deviation_id': 'deviations'}, 'opened_date')
devof = collections.defaultdict(list)
for z in dev:
    if z['batch'] is not None: devof[z['batch']].append(z)
matc = C.groupby('batch_id').cost_inr.sum(); rows = []
for b in B:
    if b['final'] >= N: continue
    for s in byb[b['k']]:
        if s['rework']:
            k = {'DRYING': 'RE-DRYING', 'COATING': 'RE-COATING', 'PACKAGING': 'RE-PACKING'}[s['stage']]; z = [q for q in devof[b['k']] if q['typ'] == 'IPC_FAILURE' and {'DRYING': 'Loss', 'COATING': 'Coating', 'PACKAGING': 'Blister'}[s['stage']] in q['desc']]
            rows.append((s['end'], dict(event_type='REWORKED', batch_id=b['id'], process_stage=s['stage'], reason=k, event_at=tsj(s['end'], s['eq']), affected_tablets=PRODUCTS[b['prod']]['batch'] if s['ui'] == 'kg' else int(s['qin']), material_value_lost_inr=0.0, deviation_id=z[0]['id'] if z else None)))
    if b['status'] == 'REJECTED':
        z = [q for q in devof[b['k']] if q['sev'] == 'CRITICAL']; rows.append((b['rel'], dict(event_type='REJECTED', batch_id=b['id'], process_stage='FINISHED PRODUCT TEST' if b['packed'] else 'COMPRESSION', reason=b['fail'], event_at=tsj(b['rel'], b['id']), affected_tablets=b['packed'] or b['good_comp'], material_value_lost_inr=round(matc[b['id']], 2), deviation_id=z[0]['id'] if z else None)))
rows = [q for _, q in sorted(rows, key=lambda q: q[0])]; rr = pd.DataFrame(rows); rr.insert(0, 'event_id', seq('RRB', len(rr), 4)); add('rejected_reworked_batches', 'Production and Quality', 'Each batch rejection or rework', rr, 'event_id', {'batch_id': 'batches', 'deviation_id': 'deviations'}, 'event_at')
add('dispatches', 'Sales', 'Finished cartons sent to customers, by batch', D, 'dispatch_line_id', {'customer_id': 'customers', 'product_id': 'products', 'batch_id': 'batches'}, 'dispatch_date')
g = C.groupby(['batch_id', 'material_lot_id'], as_index=False).agg(quantity=('quantity', 'sum'), unit=('unit', 'first'), event_date=('issued_at', 'min')); t1 = pd.DataFrame(dict(batch_id=g.batch_id, direction='BACKWARD', material_lot_id=g.material_lot_id, dispatch_line_id=None, customer_id=None, quantity=g.quantity, unit=g.unit, event_date=g.event_date.dt.normalize()))
t2 = pd.DataFrame(dict(batch_id=D.batch_id, direction='FORWARD', material_lot_id=None, dispatch_line_id=D.dispatch_line_id, customer_id=D.customer_id, quantity=D.cartons.astype(float), unit='carton', event_date=D.dispatch_date)); tr = pd.concat([t1.astype(object), t2.astype(object)]).sort_values(['batch_id', 'direction', 'event_date'], kind='stable'); tr['event_date'] = pd.to_datetime(tr.event_date); tr['quantity'] = tr.quantity.astype(float); tr.insert(0, 'trace_id', seq('TRC', len(tr)))
add('batch_traceability', 'Production and Quality', 'Links each batch back to material lots and forward to customers', tr, 'trace_id', {'batch_id': 'batches', 'material_lot_id': 'material_lots', 'dispatch_line_id': 'dispatches', 'customer_id': 'customers'}, 'event_date')

# ------------------------------------------------------------------ inventory ledger
SC = {p: round(sum(q * MATERIALS[m][3] for m, q in FORMULA[p].items()) / 1e4 + sum(q * MATERIALS[m][3] for m, q in PACK.items()) / 10, 2) for p in PRODUCTS}; mv = []
def move(t, typ, mat, prod, lot, batch, disp_, qty, unit, val, tm=None): mv.append((t, typ, mat, prod, lot, batch, disp_, qty, unit, val, tm if tm is not None else tsj(t, f'{lot}{batch}{disp_}')))
for L in lots:
    u = MATERIALS[L['mat']][2]; move(L['recv'] * SPD + 50, '561 OPENING STOCK' if L['opening'] else '101 GOODS RECEIPT', L['mat'], None, L['id'], None, None, L['qty'], u, round(L['qty'] * L['price'], 2))
    if L['bad'] and L['rel'] < DAYS: move(L['rel'] * SPD + 76, '122 RETURN TO SUPPLIER', L['mat'], None, L['id'], None, None, -L['qty'], u, -round(L['qty'] * L['price'], 2))
for t, b, m, L, q_ in iss: move(t, '261 ISSUE TO BATCH', m, None, L['id'], BID[b], None, -q_, MATERIALS[m][2], -round(q_ * L['price'], 2), tm=tsj(t, SEQ[b, t]))
for b in B:
    if b['packed'] and b['final'] < N:
        c = b['packed'] // 100; move(b['final'], '101 RECEIPT FROM PRODUCTION', None, b['prod'], None, b['id'], None, c, 'carton', round(c * SC[b['prod']], 2))
        if b['status'] == 'REJECTED': move(b['rel'], '551 SCRAP', None, b['prod'], None, b['id'], None, -c, 'carton', -round(c * SC[b['prod']], 2))
for q_ in D.itertuples(): move(((q_.dispatch_date - START).days) * SPD + 60, '601 DISPATCH', None, q_.product_id, None, q_.batch_id, q_.dispatch_line_id, -q_.cartons, 'carton', -round(q_.cartons * SC[q_.product_id], 2))
mv.sort(key=lambda a: (a[0], a[-1])); V = pd.DataFrame(mv, columns=['slot', 'movement_type', 'material_id', 'product_id', 'material_lot_id', 'batch_id', 'dispatch_line_id', 'quantity', 'unit', 'value_inr', 'tm'])
I = V.assign(d=V.slot // SPD, item=V.material_id.fillna(V.product_id)); V.insert(0, 'movement_id', seq('MVT', len(V))); V.insert(1, 'posted_at', V.tm); V = V.drop(columns=['slot', 'tm'])
add('inventory_movements', 'Procurement and Inventory', 'Every receipt, issue, return, scrap and dispatch; issues are negative', V, 'movement_id', {'material_id': 'materials', 'product_id': 'products', 'material_lot_id': 'material_lots', 'batch_id': 'batches', 'dispatch_line_id': 'dispatches'}, 'posted_at')
I['inq'] = I.quantity.clip(lower=0); I['outq'] = -I.quantity.clip(upper=0); idx = pd.MultiIndex.from_product([list(MATERIALS) + list(PRODUCTS), range(DAYS)], names=['item', 'd']); G = I.groupby(['item', 'd'])[['inq', 'outq', 'value_inr']].sum().reindex(idx, fill_value=0.0).reset_index()
G['close'] = (G.inq - G.outq).groupby(G['item']).cumsum().round(3); G['cv'] = G.value_inr.groupby(G['item']).cumsum().round(2); G['open'] = G.groupby('item').close.shift(1).fillna(0)
G.loc[G.close.abs() < .0005, 'close'] = 0.0; ism = G['item'].isin(list(MATERIALS)); use = G.groupby('item').outq.transform(lambda s: s.rolling(30, min_periods=7).mean())
inv = pd.DataFrame(dict(inventory_id=seq('INV', len(G)), stock_date=START + pd.to_timedelta(G.d, unit='D'), material_id=np.where(ism, G['item'], None), product_id=np.where(ism, None, G['item']), opening_qty=G.open, received_qty=G.inq.round(3), issued_qty=G.outq.round(3), closing_qty=G.close, unit=[MATERIALS[i][2] if i in MATERIALS else 'carton' for i in G['item']], closing_value_inr=G.cv, days_of_cover=(G.close / use.where(use > 0)).round(1)))
add('inventory_daily', 'Procurement and Inventory', 'Daily stock balance for each material and product (all statuses)', inv, 'inventory_id', {'material_id': 'materials', 'product_id': 'products', 'stock_date': 'calendar'}, 'stock_date')

# ------------------------------------------------------------------ downtime and equipment performance
rows = []
for e, m in ALL.items():
    for x in m.bd:
        if x['start'] < N: rows.append((x['start'], x['start'] + x['dur'], e, 'BREAKDOWN', x['mode'], 1, BID.get(x['batch']), x['oid'], x['dur']))
    for x in m.pm:
        if x.get('oid') and x['start'] is not None: rows.append((x['start'], x['start'] + x['dur'], e, 'PLANNED MAINTENANCE', x['kind'].title(), 0, None, x['oid'], x['dur']))
    if e in MM:
        z = np.flatnonzero(m.state[:N] == 2); bb = m.batch[z]
        for k in dict.fromkeys(bb.tolist()):
            w = z[bb == k]; rows.append((w[0], w[-1] + 1, e, 'CHANGEOVER AND CLEANING', 'Major product changeover' if len(w) > (4 if EQUIP[e]['stage'] != 'DISPENSING' else 3) else 'Same product batch changeover', 0, BID.get(k), None, len(w)))
SSR = {'BLISTER LINE': ['Carton jam cleared', 'Blister jam cleared', 'Foil splice', 'Leaflet misfeed', 'Camera reject alarm', 'Hopper refill wait'], 'TABLET PRESS': ['Hopper level alarm', 'Weight control stop', 'Dust extraction alarm', 'Tablet chute blocked']}; rs = K('short', rng('short stops'))
for e, m in MM.items():
    for t, mn, bb in m.ms:
        at('short', e, t)
        if t >= N or bb not in BID: continue
        a0, a1 = J(e, t), 15 + J(e, t + 1); mn = min(mn, a1 - a0)
        if mn < 1 or t + 1 >= N: continue
        o = a0 + int(rs.integers(0, a1 - a0 - mn + 1)); q0 = ts(t) + pd.Timedelta(minutes=o); names = SSR[EQUIP[e]['cls']]
        rows.append((t, t + 1, e, 'SHORT STOP', names[int(rs.integers(len(names)))], 1, BID[bb], None, mn, q0, q0 + pd.Timedelta(minutes=mn)))
rows.sort(key=lambda a: (a[0], a[2])); dt = pd.DataFrame([dict(equipment_id=a[2], downtime_category=a[3], downtime_reason=a[4], is_unplanned=a[5], started_at=a[9] if len(a) > 9 else tsj(a[0], a[2]), ended_at=a[10] if len(a) > 9 else cut(a[1], a[2]), duration_minutes=None if a[1] >= N and len(a) < 10 else int(a[8]) if len(a) > 9 else int((tsj(a[1], a[2]) - tsj(a[0], a[2])).total_seconds() // 60) if a[8] == a[1] - a[0] else a[8] * 15, batch_id=a[6], maintenance_order_id=a[7]) for a in rows]); dt.insert(0, 'downtime_id', seq('DWT', len(dt), 5))
add('equipment_downtime', 'Equipment and Maintenance', 'All machine stops: breakdowns, short stops, maintenance and changeovers', dt, 'downtime_id', {'equipment_id': 'equipment', 'batch_id': 'batches', 'maintenance_order_id': 'maintenance_orders'}, 'started_at')
bd_ = pd.DataFrame(brk_t); add('breakdown_maintenance', 'Equipment and Maintenance', 'Failure details for each breakdown order', bd_, 'order_id', {'order_id': 'maintenance_orders', 'equipment_id': 'equipment', 'batch_id': 'batches'}, 'reported_at')
qual = np.ones(max(s['batch'] for s in STEPS) + 2)
qual_by = {st: qual.copy() for st in ('COMPRESSION', 'COATING', 'PACKAGING')}
for s in STEPS:
    if s['stage'] in qual_by and s.get('rej') is not None and not s['rework']: qual_by[s['stage']][s['batch']] = s['qout'] / (s['qout'] + s['rej'])
W = WORK[:N].reshape(DAYS, SPD); rows = []
for e in PROC:
    m = MM[e]; st = m.state[:N].reshape(DAYS, SPD); sp = m.spd[:N].reshape(DAYS, SPD); un = m.unit[:N].reshape(DAYS, SPD); stage = EQUIP[e]['stage']; ql = (qual_by[stage][m.batch[:N]] if stage in qual_by else np.ones(N)).reshape(DAYS, SPD); sch = W.sum(1)
    ru, ch_, pm_, bk_ = [((st == k) & W).sum(1) for k in (1, 2, 3, 4)]; sps = sp.sum(1); qq = np.where(sps > 0, (sp * ql).sum(1) / np.where(sps > 0, sps, 1), np.nan)
    for d in range(DAYS):
        busy = ru[d] + ch_[d] + bk_[d]; av = ru[d] / busy if busy else None; pf = sps[d] / ru[d] if ru[d] else None; qu = qq[d] if ru[d] else None
        rows.append((DATES[d], e, sch[d] / 4, ru[d] / 4, ch_[d] / 4, pm_[d] / 4, bk_[d] / 4, max(sch[d] - ru[d] - ch_[d] - pm_[d] - bk_[d], 0) / 4, int(round(un[d].sum())) if stage in ('COMPRESSION', 'PACKAGING') else None, None if not sch[d] else round(ru[d] / sch[d] * 100, 2), None if av is None else round(av * 100, 2), None if pf is None else round(min(pf, 1) * 100, 2), None if qu is None else round(qu * 100, 2), None if not ru[d] else round(av * min(pf, 1) * qu * 100, 2)))
pf = pd.DataFrame(rows, columns=['performance_date', 'equipment_id', 'scheduled_hours', 'run_hours', 'changeover_hours', 'maintenance_hours', 'breakdown_hours', 'idle_hours', 'good_tablets', 'utilisation_pct', 'availability_pct', 'performance_pct', 'quality_pct', 'oee_pct']); pf.insert(0, 'performance_id', seq('PRF', len(pf)))
add('equipment_performance_daily', 'Equipment and Maintenance', 'Daily hours, output and OEE for process equipment', pf, 'performance_id', {'equipment_id': 'equipment', 'performance_date': 'calendar'}, 'performance_date')

# ------------------------------------------------------------------ sensors, energy, utilities, rooms
hh = np.arange(N) / 4; doy = np.array([d.dayofyear for d in DATES[:DAYS]]).repeat(SPD); g = K('sensor', rng('sensor')); at('amb')
amb = 26 + 6.5 * np.sin(2 * np.pi * (doy - 105) / 365) + 3.6 * np.sin(2 * np.pi * (hh % 24 - 9) / 24) + ar(g, N, .995, 1.8)
SENS = [e for e in ALL if not e.startswith('WBT')]; sensor, energy, dq = {}, {}, []
gaps = np.zeros(N, bool)
def gapstarts():
    for _ in range(64): yield int(g.integers(0, N0 - 40))
    if EXT:
        for _ in range(int(64 * (N - N0) / N0)): yield N0 + int(g.integers(0, N - N0 - 40))
for a in gapstarts():
    l = int(g.integers(2, 7)) * 4; a = a // 4 * 4; gaps[a:a + l] = True; dq.append(dict(issue_type='MISSING READINGS', table_name='sensor_readings', equipment_id=None, started_at=ts(a), ended_at=ts(a + l), detail='Historian network gap: no rows stored for any machine'))
for e in ALL:
    at('sensor', e)
    p, m = EQUIP[e], ALL[e]; st = m.state[:N]; w = pd.Series(m.wear[:N]).ffill().bfill().to_numpy(float); run = st == 1; wx = np.clip(w - .3, 0, 1.4); cls = p['cls']; seas = (amb - 26) / 12
    load = {'CHILLER': .60 + .16 * seas, 'AIR COMPRESSOR': np.full(N, .72), 'AIR HANDLER': .66 + .05 * seas, 'BOILER': np.full(N, .6), 'WATER SYSTEM': np.full(N, .55)}.get(cls, np.full(N, .62)); load = np.clip(load * (1 + ar(g, N, .9, .06)), .2, 1.05)
    kw = np.where(run, p['kw'] * load * (1 + .11 * wx), np.where(st == 2, .22 * p['kw'], np.where(st == 0, .05 * p['kw'], .01 * p['kw']))); energy[e] = kw / 4
    if e not in SENS: continue
    vb = np.where(run, p['vib'] * (1 + 1.55 * wx ** 1.4) * np.exp(ar(g, N, .85, .07)), np.abs(g.normal(.12, .03, N))); tgt = (amb if p['room'] == 'R-UTIL' else 23.0) + np.where(run, p['rise'] * (load / .62) * (1 + .42 * wx), 0); tp = lfilter([.22], [1, -.78], tgt - tgt[0]) + tgt[0] + g.normal(0, .35, N); volt = 415 * (1 + ar(g, N, .97, .018)); pf_ = np.clip(.60 + .36 * load - .05 * wx + ar(g, N, .9, .02), .55, .96); cur = np.where(kw > .3, kw * 1000 / (1.732 * volt * pf_), 0) * g.normal(1, .015, N); mins = run * 15; ch_ = np.flatnonzero(np.diff(run.astype(int))) + 1
    for i in ch_: mins[i] += -J(e, i) if run[i] else J(e, i)
    q = np.zeros(N, np.int8)
    for a in places(g, ('spike', e), 26, 0):
        k = int(g.integers(0, 3)); arr = (vb, tp, cur)[k]; arr[a] = [g.uniform(25, 49), g.choice([-40., 850.]), g.uniform(900, 1200)][k]; q[a] = 2; dq.append(dict(issue_type='SPIKE', table_name='sensor_readings', equipment_id=e, started_at=ts(a), ended_at=ts(a + 1), detail=f"{['vibration_mm_s', 'temperature_c', 'motor_current_a'][k]} outside physical range"))
    for a in places(g, ('frozen', e), 5, 100):
        l = int(g.integers(24, 96)); tp[a:a + l] = tp[a]; q[a:a + l] = np.maximum(q[a:a + l], 1); dq.append(dict(issue_type='FROZEN SENSOR', table_name='sensor_readings', equipment_id=e, started_at=ts(a), ended_at=ts(a + l), detail='temperature_c repeats the same value'))
    for a in places(g, ('blank', e), 9, 60):
        a = a // 4 * 4; l = int(g.integers(1, 10)) * 4; k = int(g.integers(0, 3)); arr = (vb, tp, cur)[k]; arr[a:a + l] = np.nan; dq.append(dict(issue_type='MISSING VALUE', table_name='sensor_readings', equipment_id=e, started_at=ts(a), ended_at=ts(a + l), detail=['vibration_mm_s', 'temperature_c', 'motor_current_a'][k] + ' blank'))
    sensor[e] = (mins, vb, tp, cur, kw, q)
stamps = pd.date_range(START, periods=N, freq='15min'); hs = stamps[::4]; FLAG = np.array(['GOOD', 'SUSPECT', 'BAD'])
def frame(lo, hi, hourly):
    out = []
    for e, (run, vb, tp, cur, kw, q) in sensor.items():
        if hourly:
            f = lambda a: np.nanmean(np.where(np.isfinite(a), a, np.nan).reshape(-1, 4), axis=1)
            with np.errstate(all='ignore'):
                import warnings; warnings.simplefilter('ignore'); d = pd.DataFrame(dict(reading_at=hs, equipment_id=e, running_minutes=run.reshape(-1, 4).sum(1), vibration_mm_s=f(vb).round(3), temperature_c=f(tp).round(2), motor_current_a=f(cur).round(2), power_kw=f(kw).round(2), signal_quality=FLAG[q.reshape(-1, 4).max(1)]))
            d = d[~gaps[::4]]
        else:
            sl = slice(lo, hi); d = pd.DataFrame(dict(reading_at=stamps[sl], equipment_id=e, running_minutes=run[sl], vibration_mm_s=vb[sl].round(3), temperature_c=tp[sl].round(2), motor_current_a=cur[sl].round(2), power_kw=kw[sl].round(2), signal_quality=FLAG[q[sl]])); d = d[~gaps[sl]]
        out.append(d)
    d = pd.concat(out).sort_values(['reading_at', 'equipment_id'], kind='stable'); at('dup', hourly); n0_ = int((d.reading_at < END0 + pd.Timedelta(days=1)).sum()); pk_ = g.choice(n0_, int(n0_ * .0008), replace=False)
    if EXT: pk_ = np.concatenate([pk_, n0_ + g.choice(len(d) - n0_, int((len(d) - n0_) * .0008), replace=False)])
    u = d.iloc[np.sort(pk_)]; d = pd.concat([d, u]).sort_values(['reading_at', 'equipment_id'], kind='stable').reset_index(drop=True); return d, len(u)
H, nu = frame(0, N, True); H.insert(0, 'reading_id', np.arange(1, len(H) + 1)); add('sensor_readings_hourly', 'SCADA and Utilities', 'Hourly average condition readings for 24 machines', H, 'reading_id', {'equipment_id': 'equipment'}, 'reading_at'); dq.append(dict(issue_type='DUPLICATE ROW', table_name='sensor_readings_hourly', equipment_id=None, started_at=START, ended_at=END_TS, detail=f'{nu} readings sent twice (same machine and time, new reading_id)'))
lo = (pd.Timestamp('2026-10-01') - START).days * SPD; F, nu = frame(lo, N, False); F.insert(0, 'reading_id', np.arange(1, len(F) + 1)); add('sensor_readings_15min', 'SCADA and Utilities', '15-minute readings from 1 October 2026; averages match the hourly table', F, 'reading_id', {'equipment_id': 'equipment'}, 'reading_at'); dq.append(dict(issue_type='DUPLICATE ROW', table_name='sensor_readings_15min', equipment_id=None, started_at=ts(lo), ended_at=END_TS, detail=f'{nu} readings sent twice (same machine and time, new reading_id)'))
Q = Q_ROOM; add('environmental_monitoring', 'SCADA and Utilities', 'Room temperature, humidity and pressure every four hours', Q, 'reading_id', {'room_id': 'rooms'}, 'reading_at'); dq.append(dict(issue_type='MISSING VALUE', table_name='environmental_monitoring', equipment_id=None, started_at=START, ended_at=END_TS, detail='110 temperature and humidity readings blank'))
ED = {e: x.reshape(DAYS, SPD).sum(1) for e, x in energy.items()}; en = pd.concat([pd.DataFrame(dict(energy_date=DATES[:DAYS], equipment_id=e, run_hours=(ALL[e].state[:N] == 1).reshape(DAYS, SPD).sum(1) / 4, energy_kwh=x.round(2))) for e, x in ED.items()]).sort_values(['energy_date', 'equipment_id']).reset_index(drop=True); en.insert(0, 'energy_id', seq('ENG', len(en))); add('equipment_energy_daily', 'SCADA and Utilities', 'Electricity used by each metered machine per day', en, 'energy_id', {'equipment_id': 'equipment', 'energy_date': 'calendar'}, 'energy_date')
metered = sum(energy.values()); base = (np.where(WORK[:N], 78, 41) * (1 + ar(g, N, .9, .05))) / 4; tot = metered + base; outg = np.zeros(N, bool); no_ = 0
while no_ < 118:
    a = int(g.integers(0, N0 - 20))
    if g.random() < {4: .8, 5: .9, 6: 1, 7: 1, 8: .9, 9: .7}.get(int(MON[a // SPD]), .35): outg[a:a + int(np.clip(g.lognormal(1.1, .7), 1, 16))] = True; no_ += 1
for _ in range(int(170 * (N - N0) / N0) if EXT else 0):
    a = N0 + int(g.integers(0, N - N0 - 20))
    if g.random() < {4: .8, 5: .9, 6: 1, 7: 1, 8: .9, 9: .7}.get(int(MON[a // SPD]), .35): outg[a:a + int(np.clip(g.lognormal(1.1, .7), 1, 16))] = True
f = lambda a: a.reshape(DAYS, SPD).sum(1); el, dg = f(tot * ~outg), f(tot * outg); runs = lambda st: sum(f((MM[e].state[:N] == 1).astype(float)) for e in STAGE_EQ[st]); clean = sum(f((MM[e].state[:N] == 2).astype(float)) for e in PROC)
steam = (runs('DRYING') * 58 + runs('COATING') * 44 + runs('GRANULATION') * 10 + 1450 - 260 * (np.array([amb[i * SPD:(i + 1) * SPD].mean() for i in range(DAYS)]) - 26) / 6) * g.normal(1, .04, DAYS); pw = (clean * 95 + runs('GRANULATION') * 22 + 2600) * g.normal(1, .05, DAYS); air = sum(f((UU[e].state[:N] == 1).astype(float)) for e in ('CMP-01', 'CMP-02')) * 540 / 4 * .72 * g.normal(1, .02, DAYS)
yf = np.array([min(d // 365, 3) for d in range(DAYS)]); dies = dg * .275; gas = steam * .078; wat = (pw * 1.55 + steam * .18 + 21000 + 5200 * (np.array(DTYPE[:DAYS]) == 'WORKING')) / 1000 * g.normal(1, .03, DAYS)
U_ = [('GRID ELECTRICITY', el, 'kWh', [7.85, 8.1, 8.4], 1), ('GENERATOR ELECTRICITY', dg, 'kWh', [0, 0, 0], 0), ('DIESEL', dies, 'L', [91, 92.5, 94.2], 1), ('NATURAL GAS', gas, 'SCM', [52, 53.5, 56], 1), ('RAW WATER', wat, 'KL', [62, 65, 68], 1), ('STEAM', steam, 'kg', [0, 0, 0], 0), ('PURIFIED WATER', pw, 'L', [0, 0, 0], 0), ('COMPRESSED AIR', air, 'Nm3', [0, 0, 0], 0)]; rows = []
for nme, a, u, rt, buy in U_:
    rate = np.array(rt + [round(rt[-1] * 1.03, 2)], float)[yf]; a = np.maximum(a, 0).round(2); rows.append(pd.DataFrame(dict(usage_date=DATES[:DAYS], utility_type=nme, consumption=a, unit=u, is_purchased=buy, rate_inr=np.where(buy, rate, np.nan), cost_inr=(a * rate).round(2))))
UT = pd.concat(rows).sort_values(['usage_date', 'utility_type']).reset_index(drop=True); UT.insert(0, 'utility_id', seq('UTL', len(UT))); add('utility_consumption', 'SCADA and Utilities', 'Daily use of each utility; only purchased utilities carry a cost', UT, 'utility_id', {'usage_date': 'calendar'}, 'usage_date')

# ------------------------------------------------------------------ cost
pays = E.monthly_pay_inr.sum(); hrly = pays / len(E) / 208; mon = lambda s: pd.to_datetime(s).dt.to_period('M'); MOS = pd.period_range('2024-04', END.to_period('M'), freq='M'); BMON = {b['id']: ts(byb[b['k']][0]['start']).to_period('M') for b in B}
c_ = C.assign(m=mon(C.issued_at), pk=C.material_id.str.startswith('PM')); rmv = c_[~c_.pk].groupby('m').cost_inr.sum(); pmv = c_[c_.pk].groupby('m').cost_inr.sum(); ut = UT.assign(m=mon(UT.usage_date)).groupby(['m', 'utility_type']).cost_inr.sum().unstack(); mt = pd.DataFrame(parent); mt = mt.assign(m=mon(mt.started_at)).groupby('m').total_cost_inr.sum(); ot = A.assign(m=mon(A.work_date)).groupby('m').overtime_hours.sum(); nb = pd.Series(list(BMON.values())).value_counts(); cap = pd.DataFrame(capa); capm = cap.assign(m=mon(cap.opened_date)).groupby('m').cost_inr.sum(); rows = []
for i, m in enumerate(MOS):
    at('cost', str(m))
    y = i // 12; fr = END.day / m.days_in_month if m == MOS[-1] else 1.0; act = {'RAW MATERIAL': rmv.get(m, 0), 'PACKAGING MATERIAL': pmv.get(m, 0), 'LABOUR': pays * 1.18 * 1.065 ** y * fr + ot.get(m, 0) * hrly * 2 * 1.065 ** y, 'ELECTRICITY': ut.loc[m, 'GRID ELECTRICITY'], 'FUEL AND WATER': ut.loc[m, ['DIESEL', 'NATURAL GAS', 'RAW WATER']].sum(), 'MAINTENANCE': mt.get(m, 0), 'QUALITY AND LABORATORY': (380000 * fr + nb.get(m, 0) * 5200) * 1.05 ** y * r.normal(1, .04) + capm.get(m, 0), 'DEPRECIATION': 2350000 * fr, 'PLANT OVERHEAD': 1750000 * 1.05 ** y * fr * r.normal(1, .05)}
    ps = [q for q in X['plan'] if q['month'] == m]; pb = {k: sum(q['n'] * sum(a * MATERIALS[z][3] for z, a in FORMULA[q['prod']].items()) * PRODUCTS[q['prod']]['batch'] / 1e6 for q in ps) * 1.04 ** y * fr for k in ('RAW MATERIAL',)}; pb['PACKAGING MATERIAL'] = sum(q['n'] * PRODUCTS[q['prod']]['batch'] / 1000 for q in ps) * sum(a * MATERIALS[z][3] for z, a in PACK.items()) * 1.04 ** y * fr
    for k, v in act.items():
        bud = pb.get(k) or {'LABOUR': pays * 1.18 * 1.06 ** y * fr * 1.02, 'ELECTRICITY': 330000 * 8 * 1.03 ** y * fr, 'FUEL AND WATER': 690000 * 1.03 ** y * fr, 'MAINTENANCE': 1150000 * 1.05 ** y * fr, 'QUALITY AND LABORATORY': 1000000 * 1.05 ** y * fr, 'DEPRECIATION': 2350000 * fr, 'PLANT OVERHEAD': 1750000 * 1.05 ** y * fr}[k]
        rows.append(dict(month_start=m.start_time, cost_element=k, cost_group='MATERIAL' if 'MATERIAL' in k else 'CONVERSION', budget_inr=round(bud, 2), actual_inr=round(float(act[k]), 2), variance_inr=round(float(act[k]) - round(bud, 2), 2)))
MC = pd.DataFrame(rows); MC.insert(0, 'cost_line_id', seq('CST', len(MC), 4)); add('monthly_costs', 'Finance', 'Budget and actual cost by month and element', MC, 'cost_line_id', {'month_start': 'calendar'}, 'month_start')
conv = MC[MC.cost_group == 'CONVERSION'].groupby(MC.month_start.dt.to_period('M')).actual_inr.sum(); rh = {b['id']: max(.25, sum(float((MM[s['eq']].state[s['start']:min(s['end'], N)] == 1).sum()) / 4 for s in byb[b['k']] if s['start'] < N)) for b in B}; RH = pd.Series(rh); BM = pd.Series(BMON); sh = RH / RH.groupby(BM).transform('sum'); cc = (sh * BM.map(conv).astype(float)).round(2)
for m, ix in BM.groupby(BM).groups.items(): cc[ix[-1]] = round(cc[ix[-1]] + round(conv[m] - cc[ix].sum(), 2), 2)
cr_ = C.assign(pk=C.material_id.str.startswith('PM')).pivot_table(index='batch_id', columns='pk', values='cost_inr', aggfunc='sum').reindex(RH.index).fillna(0); pkd = pd.Series({b['id']: (b['packed'] if b['final'] < N else 0) for b in B}); bc = pd.DataFrame(dict(batch_id=RH.index, product_id=[b['prod'] for b in B], cost_month=[m.start_time for m in BM], process_hours=RH.values, raw_material_cost_inr=cr_[False].round(2).values, packaging_cost_inr=cr_[True].round(2).values, conversion_cost_inr=cc.values)); bc['total_cost_inr'] = (bc.raw_material_cost_inr + bc.packaging_cost_inr + bc.conversion_cost_inr).round(2); bc['cost_per_1000_tablets_inr'] = np.where(pkd.values > 0, (bc.total_cost_inr / np.maximum(pkd.values, 1) * 1000).round(2), np.nan)
add('batch_costs', 'Finance', 'Actual material cost and allocated conversion cost per batch', bc, 'batch_id', {'batch_id': 'batches', 'product_id': 'products', 'cost_month': 'calendar'}, 'cost_month')

# ------------------------------------------------------------------ audit trail and data quality log
rows = []
for b in B:
    at('aud', b['k'])
    s0 = byb[b['k']][0]; bs = [s for s in byb[b['k']] if 'sid' in s and s['end'] < N]; rows.append((s0['start'], who('Production', s0['start']), 'BATCH RECORD', b['id'], 'CREATE', None, None, None, None, 'Batch record issued'))
    for s in bs:
        at('audstep', s['i'])
        if r.random() < .035:
            v0 = r.uniform(10, 90); t = min(s['end'] + int(r.integers(1, 12)), N - 1); rows.append((t, who('Packaging' if s['stage'] == 'PACKAGING' else 'Production', s['start']), 'BATCH STEP', s['sid'], 'MODIFY', r.choice(['room_check_time', 'cleaning_check', 'comment', 'container_count']), str(int(v0)), str(int(v0 + r.choice([-1, 1, 2, 10]))), r.choice(['Typing error', 'Wrong unit entered', 'Late entry explained', 'Transcription error']), 'Change signed and dated'))
    if b['rel']: rows.append((b['rel'], T['batches'].qa_reviewer_id[T['batches'].batch_id == b['id']].iat[0], 'BATCH RECORD', b['id'], 'APPROVE' if b['status'] == 'RELEASED' else 'REJECT', 'batch_status', 'UNDER TEST', b['status'], None, 'QA disposition signature'))
rows.sort(key=lambda a: a[0]); au = pd.DataFrame(rows, columns=['s', 'user_id', 'record_type', 'record_id', 'action', 'field_name', 'old_value', 'new_value', 'change_reason', 'signature_meaning']); au.insert(0, 'audit_id', seq('AUD', len(au))); at('audmin'); au.insert(1, 'action_at', [ts(k) + pd.Timedelta(minutes=int(z)) for k, z in zip(au.s, r.integers(0, 14, len(au)))]); add('audit_trail', 'Production and Quality', 'Who created, changed and approved batch records', au.drop(columns='s'), 'audit_id', {'user_id': 'employees'}, 'action_at')
dqd = pd.DataFrame(dq).sort_values('started_at').reset_index(drop=True); dqd.insert(0, 'issue_id', seq('DQI', len(dqd), 4)); add('data_quality_log', 'Answer Key', 'Every data fault placed in the sensor and room tables on purpose', dqd, 'issue_id', {'equipment_id': 'equipment'})
pickle.dump((dict(T), META), open('/tmp/pharma_ext.pkl' if EXT else '/tmp/pharma.pkl', 'wb')); keyed.save(); pickle.dump(keyed.MISS, open('/tmp/miss.pkl', 'wb'))
for k, v in T.items(): print(f'{k:32s}{len(v):>9,}{v.shape[1]:>4}')
print(T['batches'].batch_status.value_counts().to_dict(), T['batches'].rejection_reason.value_counts().to_dict()); print(T['deviations'].deviation_type.value_counts().to_dict())
m_ = T['monthly_costs']; print((m_.groupby(['financial_year', 'cost_element'])[['budget_inr', 'actual_inr']].sum() / 1e6).round(1).to_string()); print('rev', (T['dispatches'].groupby('financial_year').revenue_inr.sum() / 1e6).round(1).to_dict(), 'closing neg', (T['inventory_daily'].closing_qty < 0).sum())
