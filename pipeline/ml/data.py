"""Reads the master database and builds tables for analysis. Every feature is stamped with the time it became known.

Rule used everywhere: a prediction made at time T may use only facts known before T.
"""
import json, sqlite3, warnings
from pathlib import Path
import numpy as np, pandas as pd
warnings.filterwarnings('ignore', category=pd.errors.PerformanceWarning)
HOME = Path(__file__).resolve().parent.parent
DATES = {'started_at', 'finished_at', 'reading_at', 'reported_at', 'created_at', 'actual_start', 'actual_finish', 'planned_start', 'sampled_at', 'decided_at', 'tested_at', 'qa_decision_at', 'raised_at', 'closed_at', 'issued_at', 'posted_at', 'ended_at', 'manufactured_date', 'expiry_date', 'received_date', 'released_date', 'order_date', 'promised_date', 'dispatch_date', 'work_date', 'usage_date', 'planned_date', 'actual_date', 'plan_month', 'month_start', 'calendar_date', 'invoice_date', 'payment_date', 'installed_on', 'from_at', 'to_at', 'hour'}

def history(home, csv=None):
    """Hourly sensor values from before the live feed began. Cleaned once from the first full file and kept in its own small database."""
    p = Path(home) / '6_analysis' / 'sensor_history.db'
    if csv:
        d = pd.read_csv(csv); d = d[d.reading_at < '2026-10-01'].drop_duplicates(['equipment_id', 'reading_at']); lim = {'vibration_mm_s': (0, 20), 'temperature_c': (-5, 150), 'motor_current_a': (0, 400)}
        for c, (a, b) in lim.items(): d.loc[~d[c].between(a, b), c] = np.nan
        d = d.sort_values(['equipment_id', 'reading_at'])
        for c in ('vibration_mm_s', 'temperature_c'):                                                  # the same value 4 hours or longer means a stuck sensor
            k = ((d[c] != d.groupby('equipment_id')[c].shift()) | d[c].isna()).cumsum(); d.loc[d.groupby(k)[c].transform('size') >= 4, c] = np.nan
        d = d.rename(columns={'reading_at': 'hour'})[['hour', 'equipment_id', 'running_minutes', 'vibration_mm_s', 'temperature_c', 'motor_current_a', 'power_kw']]; p.parent.mkdir(exist_ok=True); c = sqlite3.connect(p); c.execute('PRAGMA journal_mode=MEMORY'); d.to_sql('sensor_hourly_history', c, index=False, if_exists='replace'); c.commit(); c.close(); return len(d)
    if not p.exists(): raise FileNotFoundError('Sensor history is missing. Run once: python3 ml/run.py setup --dataset "<dataset folder>"')
    c = sqlite3.connect(p); d = pd.read_sql('SELECT * FROM sensor_hourly_history', c); c.close(); return d

class Plant:
    def __init__(s, home=HOME, until=None):
        s.home = Path(home); s.db = sqlite3.connect(s.home / '5_master' / 'master.db'); s.mem = {}; s.now = pd.Timestamp(until) if until else pd.Timestamp(s.db.execute('SELECT MAX(reading_at) FROM sensor_readings_15min').fetchone()[0]).normalize() + pd.Timedelta(days=1)
    def __call__(s, t):
        if t not in s.mem:
            d = pd.read_sql(f'SELECT * FROM {t}', s.db); d = d[[c for c in d if not c.startswith('_') and c not in ('financial_year',)]]
            for c in d.columns:
                if c in DATES: d[c] = pd.to_datetime(d[c])
                elif d[c].dtype == object or str(d[c].dtype) in ('str', 'string'):
                    n = pd.to_numeric(d[c], errors='coerce')
                    if d[c].notna().any() and n.notna().sum() == d[c].notna().sum(): d[c] = n
            if t == 'calendar' and len(d):                                                             # the next 60 days: Sundays off, public holidays are not known here
                k = pd.DataFrame({'calendar_date': pd.date_range(d.calendar_date.max() + pd.Timedelta(days=1), periods=60)}); u = d.groupby(d.calendar_date.dt.weekday).day_type.agg(lambda v: v.mode()[0]); k['day_type'] = k.calendar_date.dt.weekday.map(u); d = pd.concat([d, k], ignore_index=True)
            s.mem[t] = d
        return s.mem[t].copy()

    # ------------------------------------------------------------ sensors, one row per machine and hour
    def sensors(s):
        if 'hourly' not in s.mem:
            a = history(s.home); b = pd.read_sql('SELECT * FROM v_sensor_hourly', s.db); d = pd.concat([a, b[a.columns]], ignore_index=True); d['hour'] = pd.to_datetime(d.hour); s.mem['hourly'] = d.drop_duplicates(['equipment_id', 'hour'], keep='last').sort_values(['equipment_id', 'hour']).reset_index(drop=True)
        return s.mem['hourly'].copy()

    # ------------------------------------------------------------ maintenance calendar of each machine
    def failures(s):
        o = s('maintenance_orders'); b = s('breakdown_maintenance'); d = o[o.order_type == 'BREAKDOWN'].merge(b.drop(columns=['equipment_id']), on='order_id', how='left'); return d.sort_values('created_at').reset_index(drop=True)
    def services(s): o = s('maintenance_orders'); d = o[(o.order_type.isin(['PREVENTIVE', 'OVERHAUL'])) & (o.status == 'CLOSED')]; return d.sort_values('finished_at').reset_index(drop=True)
    def machine_days(s):
        """One row per machine and day at midnight, with what was known at that moment and what happened in the next 7 days."""
        if 'machine_days' in s.mem: return s.mem['machine_days'].copy()
        h = s.sensors(); f = s.failures(); v = s.services(); eq = s('equipment').set_index('equipment_id'); out = []
        for e, g in h.groupby('equipment_id'):
            g = g.set_index('hour').asfreq('h'); on = g.running_minutes.fillna(0) > 30; x = pd.DataFrame(index=g.index); run = g[['vibration_mm_s', 'temperature_c', 'motor_current_a', 'power_kw']].where(on)
            for c, n in (('vibration_mm_s', 'vib'), ('temperature_c', 'temp'), ('motor_current_a', 'amp'), ('power_kw', 'kw')):
                m1 = run[c].rolling('24h', min_periods=2).mean(); m7 = run[c].rolling('168h', min_periods=8).mean(); m28 = run[c].rolling('672h', min_periods=24).mean(); x[n + '_1d'] = m1; x[n + '_7d'] = m7; x[n + '_28d'] = m28; x[n + '_rise'] = m7 / m28 - 1; x[n + '_sd7'] = run[c].rolling('168h', min_periods=8).std(); x[n + '_max1d'] = run[c].rolling('24h', min_periods=2).max()
            x['run_h_1d'] = g.running_minutes.fillna(0).rolling('24h').sum() / 60; x['run_h_7d'] = g.running_minutes.fillna(0).rolling('168h').sum() / 60; cum = g.running_minutes.fillna(0).cumsum() / 60
            x['amp_per_kw'] = x.amp_7d / x.kw_7d; x['starts_7d'] = (on & ~on.shift(fill_value=False)).rolling('168h').sum(); r5 = g[on]                                                                                    # last running hours only: a machine that stood still keeps its last known condition
            for c, n in (('vibration_mm_s', 'vib'), ('temperature_c', 'temp'), ('motor_current_a', 'amp'), ('power_kw', 'kw')):
                q = r5[c].dropna(); keep = lambda z: z.reindex(x.index, method='ffill') if len(z) else pd.Series(np.nan, index=x.index)
                for k in (4, 12, 48): x[f'{n}_last{k}'] = keep(q.rolling(k, min_periods=2).mean())
                x[n + '_slope'] = keep(q.rolling(12, min_periods=4).mean() - q.rolling(72, min_periods=12).mean()); x[n + '_low'] = keep(q.rolling(2000, min_periods=100).quantile(.1))
            x['vib_ratio'] = x.vib_last12 / x.vib_low; x['temp_above_low'] = x.temp_last12 - x.temp_low
            days = x.index[x.index.hour == 23]; x = x.loc[days]; x.index = days + pd.Timedelta(hours=1)          # taken at midnight, when the 23:00 hour is complete
            ft = f[f.equipment_id == e].created_at.sort_values().values; st = v[v.equipment_id == e].finished_at.sort_values().values; oh = v[(v.equipment_id == e) & (v.order_type == 'OVERHAUL')].finished_at.sort_values().values; t = x.index.values
            def since(a): i = np.searchsorted(a, t, side='left'); r = np.full(len(t), np.nan); ok = i > 0; r[ok] = (t[ok] - a[i[ok] - 1]) / np.timedelta64(1, 'D'); return r
            c = cum.reindex(x.index - pd.Timedelta(hours=1)).values
            def run_since(a): i = np.searchsorted(a, t, side='left'); r = np.full(len(t), np.nan); ok = i > 0; base = cum.reindex(pd.DatetimeIndex(a).floor('h'), method='ffill').values if len(a) else np.array([]); r[ok] = c[ok] - base[i[ok] - 1]; return r
            x['days_since_fail'] = since(ft); x['days_since_service'] = since(st); x['run_h_since_service'] = run_since(st); x['run_h_since_fail'] = run_since(ft); fin = np.sort(np.concatenate([f[(f.equipment_id == e) & f.finished_at.notna()].finished_at.values, st])); x['run_h_since_repair'] = run_since(fin); x['days_since_overhaul'] = since(oh)
            for w in (30, 90): x[f'fails_{w}d'] = np.searchsorted(ft, t, side='left') - np.searchsorted(ft, t - np.timedelta64(w, 'D'), side='left')
            for w in (7,): x[f'fails_next_{w}d'] = np.searchsorted(ft, t + np.timedelta64(w, 'D'), side='left') - np.searchsorted(ft, t, side='left')
            worn = f[(f.equipment_id == e) & (f.cause_category == 'WEAR')].created_at.sort_values().values
            for w in (3, 7): x[f'wear_next_{w}d'] = np.searchsorted(worn, t + np.timedelta64(w, 'D'), side='left') - np.searchsorted(worn, t, side='left')
            big = f[(f.equipment_id == e) & (f.severity != 'MINOR')].created_at.sort_values().values; x['big_fails_next_7d'] = np.searchsorted(big, t + np.timedelta64(7, 'D'), side='left') - np.searchsorted(big, t, side='left')
            x['equipment_id'] = e; x['equipment_class'] = eq.loc[e, 'equipment_class']; x['age_years'] = (x.index - pd.Timestamp(eq.loc[e, 'installed_on'])).days / 365.25; x['t'] = x.index; out.append(x.reset_index(drop=True))
        d = pd.concat(out, ignore_index=True); d['month'] = d.t.dt.month; s.mem['machine_days'] = d; return d.copy()

    # ------------------------------------------------------------ one row per batch, as known when packing starts
    def batch_table(s):
        if 'batch_table' in s.mem: return s.mem['batch_table'].copy()
        b = s('batches'); p = s('products'); b = b.merge(p[['product_id', 'process_route', 'film_coated', 'core_weight_mg', 'hardness_target_n']], on='product_id'); st = s('batch_steps'); st = st[st.is_rework == 0]; wide = {}
        for stage, g in st.groupby('process_stage'):
            g = g.sort_values('started_at').drop_duplicates('batch_id').set_index('batch_id'); k = stage.lower()[:5]; wide[k + '_machine'] = g.equipment_id; wide[k + '_start'] = g.started_at; wide[k + '_end'] = g.finished_at; wide[k + '_hours'] = g.run_hours; wide[k + '_stop_h'] = g.breakdown_hours; wide[k + '_yield'] = g.output_qty / g.input_qty; wide[k + '_operator'] = g.operator_id
            if stage == 'COMPRESSION': wide['compr_reject_pct'] = 100 * g.rejected_tablets / (g.output_qty + g.rejected_tablets)
        d = b.set_index('batch_id').join(pd.DataFrame(wide)); q = s('process_parameters'); q['n'] = q.parameter_name.str.lower().str.replace('[^a-z0-9]+', '_', regex=True); q['stage'] = q.batch_step_id.str[-3:]; d = d.join(q.sort_values('batch_step_id').drop_duplicates(['batch_id', 'n']).pivot(index='batch_id', columns='n', values='measured_value')); d['rework_steps'] = s('batch_steps').groupby('batch_id').is_rework.sum()
        lim = q[q.parameter_name.isin(['Hardness', 'Average tablet weight', 'Total dispensed weight'])].assign(mid=lambda x: (x.lower_limit + x.upper_limit) / 2)
        for n, g in lim.groupby('n'): g = g.drop_duplicates('batch_id').set_index('batch_id'); d[n + '_off_pct'] = 100 * (g.measured_value / g.mid - 1)
        c = s('material_consumption'); l = s('material_lots'); m = s('materials').set_index('material_id'); c['type'] = c.material_id.map(m.material_type); r = s('qc_results').merge(s('qc_inspections')[['inspection_id', 'material_lot_id']], on='inspection_id'); r = r[r.material_lot_id.notna() & (r.test_run == 1)]; lt = r.pivot_table(index='material_lot_id', columns='test_name', values='result_value', aggfunc='first')
        api = c[c.type == 'API'].merge(l[['material_lot_id', 'supplier_id', 'received_date', 'manufactured_date', 'api_d90_micron', 'api_potency_pct', 'unit_price_inr']].rename(columns={'unit_price_inr': 'lot_price'}), on='material_lot_id').merge(lt[['Loss on drying']].rename(columns={'Loss on drying': 'api_lod'}), left_on='material_lot_id', right_index=True, how='left'); api['w'] = api.quantity; g = api.groupby('batch_id')
        def wm(col): return (api[col] * api.w).groupby(api.batch_id).sum() / api.w.where(api[col].notna()).groupby(api.batch_id).sum()
        for col in ('api_d90_micron', 'api_potency_pct', 'api_lod', 'lot_price'): d[col] = wm(col)
        main = api.sort_values('w').drop_duplicates('batch_id', keep='last').set_index('batch_id'); d['api_supplier'] = main.supplier_id; d['api_lot'] = main.material_lot_id; d['api_material'] = main.material_id; d['api_age_days'] = (main.issued_at - main.manufactured_date).dt.days; d['api_lots_mixed'] = g.material_lot_id.nunique()
        ex = c[c.type == 'EXCIPIENT'].merge(lt[['Loss on drying']], left_on='material_lot_id', right_index=True, how='left'); d['excipient_lod'] = (ex['Loss on drying'] * ex.quantity).groupby(ex.batch_id).sum() / ex.quantity.where(ex['Loss on drying'].notna()).groupby(ex.batch_id).sum()
        env = s('environmental_monitoring'); env = env.sort_values('reading_at')
        for k, room in (('dispe', 'R-DISP'), ('granu', 'R-GRAN'), ('dryin', 'R-GRAN'), ('compr', 'R-COMP'), ('coati', 'R-COAT')):
            e = env[env.room_id == room][['reading_at', 'temperature_c', 'relative_humidity_pct']].dropna()
            z = d[[k + '_start']].dropna().sort_values(k + '_start').reset_index(); z = pd.merge_asof(z, e, left_on=k + '_start', right_on='reading_at', tolerance=pd.Timedelta('9h')).set_index('batch_id'); d[k + '_rh'] = z.relative_humidity_pct; d[k + '_room_t'] = z.temperature_c
        md = s.machine_days()[['equipment_id', 't', 'vib_7d', 'days_since_service', 'run_h_since_service', 'fails_30d']].sort_values('t')
        for k in ('compr', 'dryin', 'granu', 'coati'):
            z = d[[k + '_start', k + '_machine']].dropna().sort_values(k + '_start').reset_index(); z = pd.merge_asof(z, md, left_on=k + '_start', right_on='t', left_by=k + '_machine', right_by='equipment_id', tolerance=pd.Timedelta('2D')).set_index('batch_id')
            for c2 in ('vib_7d', 'days_since_service', 'run_h_since_service'): d[f'{k}_{c2}'] = z[c2]
        for a, bb, n in (('dispe_end', 'granu_start', 'wait_before_granu'), ('granu_end', 'dryin_start', 'wait_before_dry'), ('blend_end', 'compr_start', 'wait_before_press')): d[n] = (d[bb] - d[a]).dt.total_seconds() / 3600
        res = s('qc_results').merge(s('qc_inspections')[['inspection_id', 'batch_id', 'inspection_type']], on='inspection_id'); res = res[(res.inspection_type == 'FINISHED PRODUCT')]; inval = res.remark.fillna('').str.startswith('Invalidated'); ok = res[~inval].sort_values('test_run').drop_duplicates(['batch_id', 'test_name'], keep='first'); y = ok.pivot(index='batch_id', columns='test_name', values='result_value'); y.columns = ['y_' + c.lower().replace(' ', '_') for c in y.columns]; d = d.join(y)
        k = s('packaging_operations').drop_duplicates('batch_id').set_index('batch_id'); d['pack_reject_pct'] = k.reject_pct; d['pack_speed'] = k.line_speed_k_tab_h; d['known_at'] = d.compr_end.where(d.film_coated == 0, d.coati_end); d['rejected'] = np.where(d.batch_status == 'REJECTED', 1, np.where(d.batch_status == 'RELEASED', 0, np.nan)); d['month'] = d.manufactured_date.dt.month; d = d.reset_index(); s.mem['batch_table'] = d; return d.copy()
