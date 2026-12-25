"""Makes the feed: the tables that the daily files are cut from, with the published dataset first and the later days after it.
Usage: python feed_pack.py <published dataset folder> <output folder>.  Record numbers that were already published stay as they are."""
import sys, os, glob, json, pickle
import numpy as np, pandas as pd
from fields import FIELDS
OLD, OUT = sys.argv[1:3]; T, META = pickle.load(open('/tmp/pharma_ext.pkl', 'rb')); CFG = json.load(open(sys.argv[3])); LAST0 = '2026-12-22 23:59:59'; os.makedirs(OUT, exist_ok=True); START15 = '2026-12-14'
NAMES = {'scada_equipment': 'sensor_readings_15min', 'scada_rooms': 'environmental_monitoring', 'utilities': 'utility_consumption', 'hr_attendance': 'shift_attendance'}
want = sorted({NAMES.get(f['name'], sh) for f in CFG['sources'] for sh in f['sheets'] if sh not in ('cost_budget', 'sales_budget')})
KEY = {'batch_step_operators': ['batch_step_id', 'handover_no'], 'process_parameters': ['batch_step_id', 'parameter_name'], 'equipment_downtime': ['equipment_id', 'started_at', 'downtime_category'], 'audit_trail': ['record_id', 'action', 'user_id', 'field_name', 'old_value']}
ORDER = {'batch_step_operators': 'from_at', 'equipment_downtime': 'started_at', 'audit_trail': 'action_at'}
isdt = lambda s: str(s.dtype).startswith('datetime')
def text(n, d):
    """Written the same way as the published files."""
    old = pd.read_csv(files[n], dtype=str, keep_default_na=False, nrows=60000); w = {}
    for c in d.columns:
        s = d[c]
        if isdt(s): w[c] = s.dt.strftime('%Y-%m-%d' if FIELDS[c][1] == 'date' and old[c].str.len().max() == 10 else '%Y-%m-%d %H:%M:%S').fillna(''); continue
        if s.dtype == object:
            v = s.dropna()
            if len(v) and all(isinstance(x, (int, float, np.integer, np.floating)) for x in v): s = pd.to_numeric(s)
        if pd.api.types.is_numeric_dtype(s):
            whole = not old[c].str.contains('.', regex=False).any(); w[c] = s.round().astype('Int64').astype(str).replace('<NA>', '') if whole else s.astype(float).map(lambda x: '' if x != x else repr(x))
        else: w[c] = s.map(lambda x: '' if x is None or x != x else str(x))
    return pd.DataFrame(w)
files = {os.path.basename(f)[:-4]: f for f in glob.glob(OLD + '/02 Data CSV/*/*.csv')}; report = []
for n in want:
    d = text(n, T[n]); old = pd.read_csv(files[n], dtype=str, keep_default_na=False); pk = META[n]['pk']
    if n in KEY:
        k = KEY[n]; f = lambda q: list(zip(*[q[c] for c in k], q.groupby(k).cumcount())); ids = dict(zip(f(old), old[pk])); d['_o'] = [ids.get(x) for x in f(d)]; new = d._o.isna(); assert old[pk].isin(d._o).all(), (n, 'published rows lost', int((~old[pk].isin(d._o)).sum())); pre, wd, m = old[pk].iat[0].split('-')[0], len(old[pk].iat[0].split('-')[1]), int(old[pk].str.split('-').str[1].astype(int).max())
        o = d[new].sort_values(ORDER[n], kind='stable').index if n in ORDER else d[new].index; d.loc[o, '_o'] = [f'{pre}-{i:0{wd}d}' for i in range(m + 1, m + 1 + len(o))]; d[pk] = d._o; d = d.drop(columns='_o')
    d = d.sort_values(pk, key=lambda s: pd.to_numeric(s, errors='coerce') if n in ('sensor_readings_15min', 'environmental_monitoring') else s, kind='stable') if n not in ('qc_inspections',) else d
    a, b = old.set_index(pk), d.set_index(pk); assert b.index.is_unique, n; b0 = b.reindex(a.index); diff = {}
    for c in a.columns:
        e = (a[c] != '') & (a[c] != b0[c]); 
        if e.any(): diff[c] = int(e.sum())
    late = 0; report.append((n, len(old), len(d), diff)); print(n, len(old), '->', len(d), diff)
    if n == 'sensor_readings_15min': d = d[d.reading_at >= START15]
    put = lambda q, m: q.to_csv(f'{OUT}/{m}.csv.gz', index=False, compression={'method': 'gzip', 'mtime': 1}, lineterminator='\n')
    if n == 'sensor_readings_15min': [put(q, f'{n}_{m}') for m, q in d.groupby(d.reading_at.str[:7])]
    else: put(d, n)
json.dump({'starts_after': '2026-12-22', 'last_day': '2027-12-31', 'data': 'SYNTHETIC', 'made_by': 'plant model of the dataset, run on past 22 December 2026'}, open(f'{OUT}/about.json', 'w'), indent=1)
