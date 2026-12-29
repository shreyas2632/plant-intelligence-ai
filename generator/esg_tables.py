#!/usr/bin/env python3
"""Makes the safety, environment and ESG tables. SYNTHETIC.
Nothing stands alone: hours come from attendance, permits from maintenance orders, carbon and water from the meters, waste from rejected tablets and batches.

  python3 esg_tables.py <folder with the tables, .csv or .csv.gz> [output folder]

Every draw is made from the record's own key, so a longer run never changes the past. No employee number is written: an injury is health data.
"""
import sys, zlib, math
from pathlib import Path
import numpy as np, pandas as pd
IN = Path(sys.argv[1]); OUT = Path(sys.argv[2] if len(sys.argv) > 2 else sys.argv[1]); D = pd.Timedelta(days=1); H = pd.Timedelta(hours=1)
FILE = {f.name.split('.')[0]: f for f in sorted(IN.rglob('*.csv*')) if f.name.endswith(('.csv', '.csv.gz'))}; PLAIN = FILE['batches'].suffix == '.csv'
def read(t): return pd.read_csv(FILE[t], dtype=str, keep_default_na=False)
num = lambda s: pd.to_numeric(s, errors='coerce'); at = lambda s: pd.to_datetime(s.replace('', None), errors='coerce'); d10 = lambda s: pd.to_datetime(s).dt.strftime('%Y-%m-%d').fillna(''); full = lambda s: pd.to_datetime(s).dt.strftime('%Y-%m-%d %H:%M:%S').fillna('')
rng = lambda *k: np.random.default_rng([8200, zlib.crc32(repr(k).encode())]); pick = lambda g, d: list(d)[int(g.choice(len(d), p=np.array(list(d.values()), float) / sum(d.values())))]
def number(d, col, pre, w): d.insert(0, col, [f'{pre}-{i:0{w}d}' for i in range(1, len(d) + 1)]); return d
T = {}; u = read('utility_consumption'); u['day'] = at(u.usage_date); START, END = pd.Timestamp('2024-04-01'), u.day.max(); days = pd.date_range(START, END); LAST = END + D - pd.Timedelta(seconds=1)
at_ = read('shift_attendance'); at_['h'] = num(at_.regular_hours).fillna(0) + num(at_.overtime_hours).fillna(0); at_['o'] = num(at_.overtime_hours).fillna(0); at_['day'] = at(at_.work_date.str[:10]); hrs = at_.groupby(['day', 'shift'])[['h', 'o']].sum(); plant = at_.groupby('day').h.sum(); OT = .0166      # the usual share of overtime
staff = read('employees').department.value_counts(); open_day = {d for d in days if d.weekday() != 6 and plant.get(d, 0) > 500}
def next_open(d):
    d = pd.Timestamp(d).normalize()
    while d not in open_day and d <= END: d += D
    return d
eq = read('equipment').set_index('equipment_id'); wo = read('maintenance_orders'); wo['a'], wo['z'] = at(wo.started_at), at(wo.finished_at); wo = wo[wo.a.notna()]; bad = wo[wo.order_type == 'BREAKDOWN'].groupby(wo.a.dt.normalize()).equipment_id.apply(list)
# ---------------------------------------------------------------- safety: events
ROOM = {'R-DISP': ('Production', .11), 'R-GRAN': ('Production', .16), 'R-COMP': ('Production', .15), 'R-COAT': ('Production', .08), 'R-PACK': ('Packaging', .24), 'R-QCLB': ('Quality Control', .07), 'R-WHSE': ('Warehouse', .10), 'R-UTIL': ('Maintenance', .09)}
HAZ = {'R-DISP': {'MANUAL HANDLING': 4, 'DUST': 4, 'SLIP OR TRIP': 1}, 'R-GRAN': {'DUST': 3, 'HOT SURFACE': 2, 'SLIP OR TRIP': 2, 'MOVING MACHINE PART': 2}, 'R-COMP': {'MOVING MACHINE PART': 4, 'DUST': 2, 'NOISE': 2, 'MANUAL HANDLING': 1}, 'R-COAT': {'HOT SURFACE': 3, 'SLIP OR TRIP': 2, 'CHEMICAL': 1}, 'R-PACK': {'MOVING MACHINE PART': 5, 'HOT SURFACE': 2, 'MANUAL HANDLING': 2, 'SLIP OR TRIP': 1}, 'R-QCLB': {'CHEMICAL': 5, 'BROKEN GLASS': 3, 'ELECTRICAL': 1}, 'R-WHSE': {'FORKLIFT': 4, 'MANUAL HANDLING': 4, 'FALL FROM HEIGHT': 1}, 'R-UTIL': {'ELECTRICAL': 4, 'HOT SURFACE': 3, 'FALL FROM HEIGHT': 2, 'NOISE': 1}}
SAY = {'MOVING MACHINE PART': 'Hand close to a moving part', 'HOT SURFACE': 'Contact with a hot surface', 'MANUAL HANDLING': 'Lifting or moving a heavy load', 'DUST': 'Powder in the air at the work place', 'SLIP OR TRIP': 'Wet floor or object on the walkway', 'NOISE': 'Work without ear protection', 'CHEMICAL': 'Contact with a chemical', 'BROKEN GLASS': 'Cut by broken glassware', 'ELECTRICAL': 'Damaged cable or open panel', 'FORKLIFT': 'Forklift close to a person', 'FALL FROM HEIGHT': 'Work at height without a fixed line'}
CAUSE = {'MOVING MACHINE PART': {'GUARD OPEN OR MISSING': 5, 'SHORT CUT TAKEN': 3, 'NOT TRAINED': 1}, 'HOT SURFACE': {'NO INSULATION OR SIGN': 4, 'GLOVES NOT WORN': 3}, 'DUST': {'EXTRACTION WEAK': 5, 'MASK NOT WORN': 2}, 'ELECTRICAL': {'POOR MAINTENANCE': 4, 'NO ISOLATION': 2}, 'FORKLIFT': {'NO MARKED WALKWAY': 3, 'SPEED': 3}}
RATE = {'UNSAFE CONDITION': 11.0, 'NEAR MISS': 6.5, 'FIRST AID': 1.25, 'MEDICAL TREATMENT': .20, 'LOST TIME': .10, 'SPILL': .45, 'FIRE': .035}      # a month in the whole plant; more on nights and on days with much overtime
R = []
for d in days:
    grow = min(1.5, .75 + .6 * (d - START).days / 900); safe = max(.72, 1.12 - .3 * (d - START).days / 900)                    # people report more near misses over time, and fewer get hurt
    for sh, (a, night) in {'A': (6, .9), 'B': (14, .95), 'C': (22, 1.35)}.items():
        if (d, sh) not in hrs.index: continue
        h, o = hrs.loc[(d, sh)]; g = rng('shift', f'{d:%Y%m%d}', sh); over = min(2.6, max(.6, 1 + 1.1 * ((o / h if h else 0) / OT - 1))); w = h / 372 / 26 / 3 * night * over
        for kind, r in RATE.items():
            f = grow if kind in ('UNSAFE CONDITION', 'NEAR MISS') else safe
            for _ in range(g.poisson(r * w * f)):
                when = d + a * H + pd.Timedelta(minutes=int(g.integers(5, 475))); today = [m for m in bad.get(d, []) if m in eq.index]; machine = ''
                if today and g.random() < .38: machine = today[int(g.integers(len(today)))]; room = eq.room_id[machine]
                else: room = pick(g, {k: v[1] for k, v in ROOM.items()})
                hz = pick(g, HAZ[room]); hz = 'CHEMICAL' if kind == 'SPILL' else 'ELECTRICAL' if kind == 'FIRE' else hz
                if hz == 'MOVING MACHINE PART' and not machine: q = [m for m in eq.index if eq.room_id[m] == room]; machine = q[int(g.integers(len(q)))]
                hurt = kind in ('FIRST AID', 'MEDICAL TREATMENT', 'LOST TIME'); late = g.exponential({'UNSAFE CONDITION': 5, 'NEAR MISS': 9}.get(kind, .7)); R.append(dict(happened_at=when, reported_at=when + pd.Timedelta(minutes=int(min(late * 60, 4000)) + 6), shift=sh, room_id=room, equipment_id=machine, person_group=('CONTRACTOR' if g.random() < (.3 if room in ('R-UTIL', 'R-WHSE') else .08) else 'EMPLOYEE') if hurt else 'NOBODY HURT', department=ROOM[room][0], incident_type='INJURY' if hurt else kind, severity=kind if hurt else 'NO INJURY', hazard=hz, description={'SPILL': 'Spill on the floor, cleaned up', 'FIRE': 'Smoke from a panel, put out at once'}.get(kind, SAY[hz]), days_=int(g.integers(2, 19)) if kind == 'LOST TIME' else 0, cause_=pick(g, CAUSE.get(hz, {'WORK PLACE NOT TIDY': 4, 'NOT TRAINED': 2, 'WRONG TOOL': 2}))))
x = pd.DataFrame(R).sort_values(['reported_at', 'happened_at', 'room_id'], kind='stable'); x = x[x.reported_at <= LAST].reset_index(drop=True); number(x, 'incident_id', 'INC', 5)
DO = {'GUARD OPEN OR MISSING': ('Fit an interlocked guard', 'ENGINEERING'), 'EXTRACTION WEAK': ('Repair the dust extraction', 'ENGINEERING'), 'NO INSULATION OR SIGN': ('Insulate and mark the hot surface', 'ENGINEERING'), 'NO MARKED WALKWAY': ('Mark the walkway for people', 'ENGINEERING'), 'POOR MAINTENANCE': ('Replace the damaged part', 'ENGINEERING'), 'NO ISOLATION': ('Check lock and tag before work', 'PROCEDURE'), 'SHORT CUT TAKEN': ('Talk through the safe way of working', 'PROCEDURE'), 'SPEED': ('Set a speed limit in the store', 'PROCEDURE'), 'NOT TRAINED': ('Train the shift again', 'TRAINING'), 'WORK PLACE NOT TIDY': ('Daily tidy-up check by the supervisor', 'PROCEDURE'), 'WRONG TOOL': ('Provide the right tool', 'ENGINEERING'), 'GLOVES NOT WORN': ('Provide heat gloves', 'PROTECTIVE EQUIPMENT'), 'MASK NOT WORN': ('Check the fit of the masks', 'PROTECTIVE EQUIPMENT')}
A = []; shut = []
for r in x.itertuples():
    g = rng('act', f'{r.happened_at}', r.room_id, r.hazard, r.incident_type); rep = r.reported_at.normalize(); hard = r.severity != 'NO INJURY' or r.incident_type in ('SPILL', 'FIRE'); n = (1 + (g.random() < .5) if hard else int(g.random() < (.62 if r.incident_type == 'NEAR MISS' else .5))); done = [rep + D * int(g.integers(1, 9))]
    for i in range(n):
        say, level = DO[r.cause_] if i == 0 else ('Tell all shifts what happened', 'TRAINING'); op = min(next_open(rep + D * int(g.integers(0, 4))), END + 9 * D); due = op + D * int({'LOST TIME': 14, 'MEDICAL TREATMENT': 14}.get(r.severity, 21 if hard else 30)) + D * int(g.integers(0, 8)); slow = .12 + .10 * (level == 'ENGINEERING'); end = due + D * int(1 + g.exponential(13)) if g.random() < slow else op + D * int(1 + g.integers(0, max(1, (due - op).days))); end = max(op, end - D * int(end.weekday() == 6)); done.append(end); A.append((r.incident_id, say, level, 'Maintenance' if level == 'ENGINEERING' else r.department, op, due, end))
    if r.days_: done.append(r.happened_at.normalize() + D * (r.days_ + 1))
    shut.append(max(done) + D * int(g.integers(0, 4)))
x['closed_on'] = shut; x['lost_days'] = x.days_.where(x.closed_on <= END, 0); x['root_cause'] = x.cause_; op = x.closed_on > END; x.loc[op, 'closed_on'] = pd.NaT; x.loc[op, 'root_cause'] = 'UNDER INVESTIGATION'; x['incident_status'] = np.where(op, 'OPEN', 'CLOSED'); x['happened_at'] = full(x.happened_at); x['reported_at'] = full(x.reported_at); x['closed_on'] = d10(x.closed_on)
T['safety_incidents'] = x[['incident_id', 'happened_at', 'reported_at', 'shift', 'room_id', 'equipment_id', 'person_group', 'department', 'incident_type', 'severity', 'hazard', 'description', 'root_cause', 'lost_days', 'closed_on', 'incident_status']]
a = pd.DataFrame(A, columns=['incident_id', 'action_text', 'control_level', 'owner_department', 'opened_on', 'due_date', 'completed_on']); a = a[a.opened_on <= END].sort_values(['opened_on', 'incident_id'], kind='stable').reset_index(drop=True); a.loc[a.completed_on > END, 'completed_on'] = pd.NaT; a['action_status'] = np.where(a.completed_on.isna(), 'OPEN', 'DONE'); [a.__setitem__(c, d10(a[c])) for c in ('opened_on', 'due_date', 'completed_on')]; T['safety_actions'] = number(a, 'safety_action_id', 'SAC', 5)
# ---------------------------------------------------------------- safety: permits from real maintenance jobs, rounds, exposure, training
R = []
for r in wo.itertuples():
    g = rng('ptw', r.order_id); util = eq.process_stage[r.equipment_id] == 'UTILITY'; hot = r.equipment_id[:3] in ('BLR', 'DGS'); p = {'BREAKDOWN': .3, 'PREVENTIVE': .34, 'OVERHAUL': 1, 'CALIBRATION': 0}.get(r.order_type, .2) + .25 * util
    if g.random() >= p: continue
    kind = pick(g, {'HOT WORK': 3, 'ELECTRICAL ISOLATION': 3, 'CONFINED SPACE': 1.5} if hot else {'ELECTRICAL ISOLATION': 5, 'WORK AT HEIGHT': 3, 'HOT WORK': 1} if util else {'ELECTRICAL ISOLATION': 7, 'HOT WORK': 1, 'WORK AT HEIGHT': .6}); long = ((r.z if pd.notna(r.z) else LAST) - r.a) / H; until = r.a + 8 * H * max(1, math.ceil((long + .8) / 8)); end = r.z + pd.Timedelta(minutes=int(g.integers(8, 46))) if pd.notna(r.z) else pd.NaT
    if pd.notna(end) and g.random() < .045: end = until + pd.Timedelta(minutes=int(g.integers(10, 260)))
    R.append((r.order_id, r.equipment_id, kind, r.a, until, end if pd.notna(end) and end <= LAST else pd.NaT, int(g.random() < .975)))
p = pd.DataFrame(R, columns=['order_id', 'equipment_id', 'permit_type', 'issued_at', 'valid_until', 'closed_at', 'isolation_checked']).sort_values(['issued_at', 'order_id']).reset_index(drop=True); p['permit_status'] = np.where(p.closed_at.isna(), 'OPEN', 'CLOSED'); [p.__setitem__(c, full(p[c])) for c in ('issued_at', 'valid_until', 'closed_at')]; T['work_permits'] = number(p, 'permit_id', 'PTW', 5)
R = []
for wk in pd.date_range(START, END, freq='7D'):
    for i, room in enumerate(ROOM):
        d = wk + D * (i % 6); g = rng('round', f'{wk:%Y%m%d}', room)
        if d in open_day: k = 24; base = .055 if room in ('R-PACK', 'R-WHSE') else .038; miss = int(g.binomial(k, base * max(.7, 1.15 - .4 * (d - START).days / 900))); R.append((d, room, k, k - miss, round(100 * (k - miss) / k, 1)))
s = pd.DataFrame(R, columns=['inspected_on', 'room_id', 'points_checked', 'points_ok', 'score_pct']).sort_values(['inspected_on', 'room_id']).reset_index(drop=True); s['inspected_on'] = d10(s.inspected_on); T['safety_inspections'] = number(s, 'safety_round_id', 'SRD', 5)
R = []; DUST = {'R-DISP': 1.75, 'R-GRAN': 1.7, 'R-COMP': 1.35, 'R-COAT': .7, 'R-PACK': .45}; LOUD = {'R-GRAN': 80, 'R-COMP': 82.2, 'R-PACK': 79, 'R-UTIL': 83}
for m in pd.date_range(START, END, freq='MS'):
    for agent, tab, lim, unit, spread in (('RESPIRABLE DUST', DUST, 3.0, 'mg/m3', .24), ('NOISE', LOUD, 85.0, 'dB(A)', 1.3)):
        for room, mid in tab.items():
            g = rng('air', f'{m:%Y%m}', room, agent); d = next_open(m + D * int(g.integers(2, 20))); v = round(float(mid * np.exp(g.normal(0, spread)) if agent != 'NOISE' else g.normal(mid, spread)), 2 if agent != 'NOISE' else 1)
            if d <= END: R.append((d, room, agent, v, lim, unit, int(v <= lim)))
w = pd.DataFrame(R, columns=['measured_on', 'room_id', 'agent', 'measured_value', 'plant_limit', 'unit', 'within_limit']).sort_values(['measured_on', 'room_id', 'agent']).reset_index(drop=True); w['measured_on'] = d10(w.measured_on); T['workplace_monitoring'] = number(w, 'exposure_id', 'EXP', 5)
TOPIC = ['Fire and evacuation', 'Machine guarding', 'Lock and tag', 'Chemical handling', 'Safe lifting', 'Dust and masks', 'First aid', 'Waste sorting']; R = []
for j, m in enumerate(pd.date_range(START, END, freq='MS')):
    for i, dep in enumerate(sorted(staff.index)):
        g = rng('train', f'{m:%Y%m}', dep); d = next_open(m + D * int(g.integers(1, 26))); inv = max(4, int(round(staff[dep] * g.uniform(.3, .55)))) if staff[dep] > 12 else int(staff[dep]); got = int(g.binomial(inv, .92))
        if d <= END: R.append((d, TOPIC[(j + i) % 8], dep, inv, got, float(g.choice([1, 1.5, 2]))))
t = pd.DataFrame(R, columns=['held_on', 'topic', 'department', 'invited', 'attended', 'hours_each']).sort_values(['held_on', 'department']).reset_index(drop=True); t['held_on'] = d10(t.held_on); T['safety_training'] = number(t, 'training_id', 'TRN', 5)
# ---------------------------------------------------------------- environment: carbon and water from the meters
GRID = {2024: .710, 2025: .675}; FUEL = {'NATURAL GAS': 2.02, 'DIESEL': 2.68}             # kg CO2e a unit. Grid: CEA CO2 Baseline Database, the year's average. Gas: 56.1 kg/GJ x 36 MJ/SCM. Diesel: 74.1 kg/GJ x 43 MJ/kg x 0.84 kg/L
e = u[u.utility_type.isin(['GRID ELECTRICITY', *FUEL])].copy(); fy = e.day.dt.year - (e.day.dt.month < 4); e['k'] = np.where(e.utility_type == 'GRID ELECTRICITY', fy.map(lambda y: GRID.get(y, GRID[2025])), e.utility_type.map(FUEL)); e['q'] = num(e.consumption); e = e.sort_values(['day', 'utility_type']).reset_index(drop=True)
T['emission_records'] = number(pd.DataFrame(dict(emission_date=d10(e.day), utility_id=e.utility_id, emission_source=e.utility_type, scope=np.where(e.utility_type == 'GRID ELECTRICITY', 2, 1), activity_qty=e.q, unit=e.unit, factor_kg_co2e=e.k, co2e_kg=(e.q * e.k).round(2))), 'emission_id', 'EMI', 6)
z = u[u.utility_type == 'RAW WATER'].sort_values('day'); R = []
for r in z.itertuples():
    g = rng('etp', f'{r.day:%Y%m%d}'); raw = float(r.consumption); re = raw * min(.27, .14 + .11 * (r.day - START).days / 1000) * g.uniform(.85, 1.15); out = (raw - re) * g.uniform(.70, .78); load = np.exp(g.normal(0, .17)) * (1.45 if g.random() < .022 else 1); cod = 148 * load; R.append((r.day, r.utility_id, raw, round(re, 2), round(out, 2), round(float(g.normal(7.3, .28)), 2), round(cod, 1), round(cod * g.uniform(.095, .125), 1), round(52 * load * g.uniform(.8, 1.2), 1)))
f = pd.DataFrame(R, columns=['effluent_date', 'utility_id', 'raw_water_kl', 'reused_kl', 'discharged_kl', 'ph', 'cod_mg_l', 'bod_mg_l', 'tss_mg_l']); f['within_limits'] = ((f.ph.between(5.5, 9)) & (f.cod_mg_l <= 250) & (f.bod_mg_l <= 30) & (f.tss_mg_l <= 100)).astype(int); f['effluent_date'] = d10(f.effluent_date); T['effluent_daily'] = number(f, 'effluent_id', 'EFF', 6)
# ---------------------------------------------------------------- environment: waste
pr = read('products').set_index('product_id'); mg = num(pr.coated_weight_mg); b = read('batches'); W = []; add = lambda d, kind, cls, kg, batch='', route='': W.append((pd.Timestamp(d).normalize(), kind, cls, round(float(kg), 1), batch, route))
for r in b[b.batch_status == 'REJECTED'].itertuples(): add(at(pd.Series([r.qa_decision_at]))[0] + D, 'REJECTED BATCH', 'HAZARDOUS', (float(r.packed_tablets or 0) or .97 * float(r.theoretical_tablets)) * mg[r.product_id] / 1e6, r.batch_id, 'INCINERATION')
s = read('batch_steps'); s = s[(s.finished_at != '') & (num(s.rejected_tablets) > 0)]; kg = num(s.rejected_tablets) * s.batch_id.map(b.set_index('batch_id').product_id).map(mg) / 1e6
for d, v in kg.groupby(at(s.finished_at).dt.normalize()).sum().items(): add(d, 'TABLET REJECTS', 'HAZARDOUS', v, route='INCINERATION')
mt = read('materials').set_index('material_id'); c = read('material_consumption'); c = c[c.unit.eq('kg') & c.material_id.map(mt.material_type).eq('PACKAGING')]; q = num(c.quantity).groupby(at(c.issued_at).dt.normalize()).sum().reindex(days, fill_value=0); raw = num(z.consumption); raw.index = z.day
for wk in pd.date_range(START + 5 * D, END, freq='7D'):
    g = rng('waste', f'{wk:%Y%m%d}'); v = q[wk - 5 * D:wk + D].sum()
    if v: add(wk, 'FILM AND FOIL SCRAP', 'NON-HAZARDOUS', v * g.uniform(.055, .085), route='RECYCLING')
    add(wk, 'PAPER AND CARTONS', 'NON-HAZARDOUS', g.uniform(150, 260), route='RECYCLING'); add(wk, 'GENERAL WASTE', 'NON-HAZARDOUS', g.uniform(70, 130), route='LANDFILL'); add(wk, 'LABORATORY CHEMICALS', 'HAZARDOUS', g.uniform(7, 16), route='INCINERATION')
for m in pd.date_range(START, END, freq='MS'):
    g = rng('sludge', f'{m:%Y%m}'); d = m + 26 * D
    if d <= END: add(d, 'EFFLUENT PLANT SLUDGE', 'HAZARDOUS', raw[m:d].sum() * g.uniform(.17, .24), route='CO-PROCESSING')
oil = wo[(wo.order_type.isin(['PREVENTIVE', 'OVERHAUL'])) & wo.z.notna() & wo.equipment_id.str[:3].isin(['TCP', 'CMP', 'DGS', 'RMG'])]
for r in oil.itertuples(): add(r.z, 'USED OIL', 'HAZARDOUS', rng('oil', r.order_id).uniform(3, 14), route='RECYCLING')
w = pd.DataFrame(W, columns=['generated_on', 'waste_type', 'hazard_class', 'quantity_kg', 'batch_id', 'disposal_route']); w = w[(w.generated_on <= END) & (w.quantity_kg > 0)].sort_values(['generated_on', 'waste_type', 'batch_id'], kind='stable').reset_index(drop=True); trips = []; d = START + 38 * D; i = 0
while d <= END + 90 * D:
    g = rng('truck', i)
    if i not in (9, 17, 26): trips.append(d)                                                                                       # three pick-ups did not come: the waste stood longer than the 90 days that the rule allows
    d = d + D * int(g.integers(40, 53)); i += 1
def gone(r):
    if r.hazard_class == 'HAZARDOUS': return next((t for t in trips if t >= r.generated_on + 2 * D), pd.NaT)
    return r.generated_on + D * (9 + (r.generated_on.dayofyear % 5))
w['disposed_on'] = pd.to_datetime([gone(r) for r in w.itertuples()]); w.loc[w.disposed_on > END, 'disposed_on'] = pd.NaT; w['manifest_no'] = [f'MNF-{r.disposed_on:%y%m%d}-{r.disposal_route[:3]}' if pd.notna(r.disposed_on) and r.hazard_class == 'HAZARDOUS' else '' for r in w.itertuples()]; w['waste_status'] = np.where(w.disposed_on.isna(), 'IN STORE', 'DISPOSED'); [w.__setitem__(k, d10(w[k])) for k in ('generated_on', 'disposed_on')]; T['waste_records'] = number(w, 'waste_id', 'WST', 5)
# ---------------------------------------------------------------- governance
JOBS = [('Hazardous waste annual return (Form 4)', 'ENVIRONMENT', 'Y', (6, 30), 'Maintenance', 45), ('Environmental statement (Form V)', 'ENVIRONMENT', 'Y', (9, 30), 'Maintenance', 45), ('Boiler inspection', 'SAFETY', 'Y', (11, 20), 'Maintenance', 40), ('Health check of all staff', 'SAFETY', 'Y', (1, 31), 'Quality Assurance', 60), ('Energy audit', 'ENVIRONMENT', 'Y', (2, 15), 'Maintenance', 60), ('Pressure vessel examination', 'SAFETY', 'H', 15, 'Maintenance', 30), ('Lifting equipment examination', 'SAFETY', 'H', 25, 'Maintenance', 30), ('Fire drill', 'SAFETY', 'Q', 20, 'Quality Assurance', 25), ('Stack and ambient air test', 'ENVIRONMENT', 'Q', 25, 'Maintenance', 25), ('Safety committee meeting', 'GOVERNANCE', 'Q', 28, 'Production', 25), ('Drinking water test', 'SAFETY', 'Q', 15, 'Quality Control', 20), ('Fire extinguisher check', 'SAFETY', 'M', 24, 'Warehouse', 20), ('Ethics and complaints line review', 'GOVERNANCE', 'Q', 10, 'Quality Assurance', 20)]; R = []
for name, area, f, when, own, lead in JOBS:
    for m in pd.date_range(START, END + 62 * D, freq='MS'):
        if f == 'Y' and m.month != when[0] or f == 'H' and m.month not in (5, 11) or f == 'Q' and m.month not in (2, 5, 8, 11): continue
        due = m + D * ((when[1] if f == 'Y' else when) - 1); op = max(START, due - D * lead); g = rng('law', name, f'{m:%Y%m}'); end = due + D * int(1 + g.exponential(8)) if g.random() < .09 else due - D * int(g.integers(0, max(2, int(lead * .7)))); end = max(op, end)
        if op <= END: R.append((name, area, own, op, due, end if end <= END else pd.NaT))
k = pd.DataFrame(R, columns=['obligation', 'area', 'owner_department', 'opened_on', 'due_date', 'done_on']).sort_values(['opened_on', 'obligation']).reset_index(drop=True); k['task_status'] = np.where(k.done_on.isna(), 'OPEN', 'DONE'); [k.__setitem__(c, d10(k[c])) for c in ('opened_on', 'due_date', 'done_on')]; T['compliance_tasks'] = number(k, 'compliance_id', 'CPL', 4)
R = []
for i, sup in enumerate(sorted(read('suppliers').supplier_id)):
    base = rng('sup', sup).uniform(58, 86, 4) - (np.array([17, 6, 9, 3]) if sup == 'SUP-02' else np.array([22, 14, 16, 8]) if sup == 'SUP-11' else 0)
    for y in range(2024, END.year + 1):
        d = next_open(pd.Timestamp(y, 5, 6) + D * 15 * i); g = rng('esg', sup, y); v = np.clip(np.round(base + 2.2 * (y - 2024) + g.normal(0, 3, 4)), 5, 98).astype(int); m = round(float(v.mean()), 1)
        if d <= END: R.append((d, sup, *v, m, 'GOOD' if m >= 70 else 'IMPROVE' if m >= 55 else 'HIGH RISK', d + 365 * D))
v = pd.DataFrame(R, columns=['assessed_on', 'supplier_id', 'environment_score', 'labour_score', 'safety_score', 'ethics_score', 'overall_score', 'rating', 'next_due']).sort_values(['assessed_on', 'supplier_id']).reset_index(drop=True); [v.__setitem__(c, d10(v[c])) for c in ('assessed_on', 'next_due')]; T['supplier_esg_reviews'] = number(v, 'esg_review_id', 'SER', 4)
if __name__ == '__main__':
    OUT.mkdir(parents=True, exist_ok=True)
    for t, x in T.items(): x.to_csv(OUT / (t + ('.csv' if PLAIN else '.csv.gz')), index=False, compression=None if PLAIN else {'method': 'gzip', 'mtime': 1}, lineterminator='\n'); print(f'{t:26}{len(x):7,}')
