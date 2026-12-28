"""Predictive analysis. Every task: train on the past, test on later quarters never seen, compare with the best simple rule."""
import numpy as np, pandas as pd, warnings
from sklearn.ensemble import HistGradientBoostingClassifier as GBC, HistGradientBoostingRegressor as GBR, RandomForestClassifier as RFC, RandomForestRegressor as RFR
from sklearn.linear_model import LogisticRegression, RidgeCV
from sklearn.pipeline import make_pipeline
from sklearn.compose import make_column_transformer
from sklearn.preprocessing import SplineTransformer, OneHotEncoder, StandardScaler, OrdinalEncoder
from sklearn.impute import SimpleImputer
from sklearn.metrics import roc_auc_score, average_precision_score, brier_score_loss
from scipy import stats
warnings.filterwarnings('ignore'); H = pd.Timedelta(hours=1); DAY = pd.Timedelta(days=1)

# ---------------------------------------------------------------- what we try to predict
def steps_frame(P):
    s = P('batch_steps'); s = s[s.step_status == 'COMPLETED'].copy(); s['y'] = (s.finished_at - s.started_at).dt.total_seconds() / 3600; b = P('batches').set_index('batch_id'); s['product_id'] = s.batch_id.map(b.product_id); s['kg'] = s.batch_id.map(b.batch_size_kg); md = P.machine_days()[['equipment_id', 't', 'vib_7d', 'vib_rise', 'fails_30d', 'days_since_service', 'days_since_fail']].sort_values('t'); s = s.sort_values('started_at'); s = pd.merge_asof(s, md, left_on='started_at', right_on='t', by='equipment_id', tolerance=2 * DAY); s['hour'] = s.started_at.dt.hour; s['weekday'] = s.started_at.dt.weekday
    s['last5'] = s.groupby(['equipment_id', 'product_id']).y.transform(lambda v: v.shift().rolling(5, min_periods=1).median()); s['t'] = s.started_at; s['known'] = s.finished_at; return s
def open_orders(P, d):
    """Cartons that customers had ordered and not yet received on each Monday. Without the sales order file the forecast works as before."""
    try: o = P('sales_orders')
    except Exception: return None
    if not len(o): return None
    o = o.assign(**{c: pd.to_datetime(o[c]) for c in ('order_date', 'delivered_on', 'cancelled_on')}); return np.array([float(o.ordered_cartons[(o.product_id == p) & (o.order_date < t) & ~(o.delivered_on < t) & ~(o.cancelled_on < t)].sum()) for p, t in zip(d.product_id, d.t)])
def weekly(P, table, date, group, value, weeks=4):
    """Total of the next 4 weeks, seen from every Monday."""
    d = P(table); d['w'] = d[date].dt.to_period('W-SUN').dt.start_time; full = pd.date_range(d.w.min(), P.now - 7 * DAY, freq='W-MON'); tail = full[-1:] + 7 * DAY; z = d.groupby([group, 'w'])[value].sum().abs().unstack(0).reindex(full).fillna(0).reindex(full.append(tail)); out = []
    cal = P('calendar').set_index('calendar_date'); work = (cal.day_type == 'WORKING').astype(float).resample('W-MON', closed='left', label='left').sum()
    for g in z:
        v = z[g]; f = pd.DataFrame({'t': v.index}); s = v.values.astype(float); f['y'] = [s[i:i + weeks].sum() if i + weeks <= len(s) else np.nan for i in range(len(s))]
        for k in (1, 2, 3, 4): f[f'lag{k}'] = pd.Series(s).shift(k)
        for k in (4, 8, 13, 26): f[f'mean{k}'] = pd.Series(s).shift(1).rolling(k, min_periods=min(k, 4)).mean() * weeks
        f['year_ago'] = [s[i - 52:i - 52 + weeks].sum() if i >= 52 else np.nan for i in range(len(s))]; f['trend'] = f.mean4 / f.mean13; f['workdays'] = [work.reindex(pd.date_range(x, periods=weeks, freq='7D')).sum() for x in f.t]; f['month'] = f.t.dt.month; f[group] = g; f['scale'] = f.mean13; out.append(f)
    d = pd.concat(out); d['known'] = d.t + weeks * 7 * DAY; return d[d.mean13.notna() & (d.mean13 > 0)]
QUAL_LATE = ['api_d90_micron', 'api_potency_pct', 'api_lod', 'api_age_days', 'excipient_lod', 'blend_uniformity_rsd', 'end_point_power', 'wet_mixing_time', 'binder_addition_time', 'inlet_air_temperature', 'loss_on_drying', 'main_compression_force', 'turret_speed', 'hardness_off_pct', 'friability', 'weight_variation_rsd', 'average_tablet_weight_off_pct', 'compr_reject_pct', 'spray_rate', 'exhaust_air_temperature', 'coating_weight_gain', 'blending_time', 'compr_vib_7d', 'compr_days_since_service', 'dryin_rh', 'compr_rh', 'coati_rh', 'wait_before_press', 'rework_steps']
MAKING = ['TABLET PRESS', 'BLISTER LINE', 'COATER', 'DRYER', 'GRANULATOR', 'BLENDER']
FW = [f'{a}_{b}' for a in ('vib', 'temp', 'amp', 'kw') for b in ('last4', 'last12', 'last48', 'slope', 'low')] + ['vib_ratio', 'temp_above_low', 'run_h_1d', 'run_h_7d', 'run_h_since_repair', 'fails_90d']
QUAL_EARLY = ['api_d90_micron', 'api_potency_pct', 'api_lod', 'api_age_days', 'excipient_lod', 'lot_price', 'dispe_rh', 'api_lots_mixed']
def tasks(P):
    b = P.batch_table(); T = []
    def add(name, plain, d, y, num, cat, simple, t='t', known='known', kind='number', unit='', when='', use='', by=None): d = d.copy(); d['_t'], d['_known'], d['_y'] = pd.to_datetime(d[t]), pd.to_datetime(d[known]), d[y].astype(float); T.append(dict(name=name, plain=plain, d=d[d._t.notna()].sort_values('_t').reset_index(drop=True), num=num, cat=cat, simple=simple, kind=kind, unit=unit, when=when, use=use, by=by or cat[:1]))
    by_prod = [['product_id']]
    b['known'] = b.qa_decision_at.fillna(pd.Timestamp('2100-01-01')); b['start'] = b.dispe_start
    add('dissolution_early', 'Tablet dissolution, before production starts', b, 'y_dissolution', QUAL_EARLY, ['product_id', 'api_supplier'], by_prod, 'start', unit='%', when='when raw material is weighed', use='Choose another lot, or adjust, before 12 to 60 hours of work are spent')
    add('dissolution_late', 'Tablet dissolution, before packing', b, 'y_dissolution', QUAL_LATE, ['product_id', 'api_supplier', 'compr_machine', 'granu_machine'], by_prod, 'known_at', unit='%', when='after pressing and coating', use='Hold a weak batch before it is packed')
    add('content_uniformity', 'Content uniformity (AV), before packing', b, 'y_content_uniformity_av', QUAL_LATE, ['product_id', 'compr_machine', 'blend_machine'], by_prod, 'known_at', unit='AV', when='after pressing', use='Hold a weak batch before it is packed')
    add('assay', 'Assay (active content), before packing', b, 'y_assay', QUAL_LATE, ['product_id', 'api_supplier'], by_prod, 'known_at', unit='%', when='after pressing', use='Release planning')
    add('water', 'Water in tablets, before packing', b, 'y_water_content', QUAL_LATE, ['product_id', 'dryin_machine'], by_prod, 'known_at', unit='%', when='after pressing', use='Shelf life')
    add('drying', 'Moisture left after drying', b, 'loss_on_drying', ['api_lod', 'excipient_lod', 'dryin_rh', 'dryin_room_t', 'end_point_power', 'binder_addition_time', 'dryin_vib_7d', 'dryin_days_since_service', 'dryin_run_h_since_service', 'month', 'wait_before_dry'], ['product_id', 'dryin_machine'], by_prod, 'dryin_start', 'dryin_end', unit='%', when='when drying starts', use='Set drying time for the day')
    b['prev_wv'] = b.sort_values('compr_start').groupby('compr_machine').weight_variation_rsd.transform(lambda v: v.shift().rolling(5, min_periods=1).mean())
    add('weight_variation', 'Tablet weight variation of the next batch', b, 'weight_variation_rsd', ['prev_wv', 'compr_vib_7d', 'compr_days_since_service', 'compr_run_h_since_service', 'api_d90_micron', 'loss_on_drying', 'core_weight_mg', 'compr_rh'], ['product_id', 'compr_machine'], [['product_id'], ['product_id', 'compr_machine']], 'compr_start', 'compr_end', unit='% RSD', when='before pressing starts', use='Move the batch to a better press, or service first')
    add('pack_reject', 'Tablets rejected in packing', b, 'pack_reject_pct', ['hardness_off_pct', 'friability', 'weight_variation_rsd', 'coating_weight_gain', 'compr_reject_pct', 'pack_speed'][:5], ['product_id', 'packa_machine'], [['product_id'], ['product_id', 'packa_machine']], 'packa_start', 'packa_end', unit='%', when='before packing starts', use='Material and cost planning')
    r = b[b.known_at.notna() & ~(b.weight_variation_rsd > 3) & ~(b.hardness_off_pct < -25)].copy(); r['lab_fail'] = np.where(r.y_dissolution.isna() & r.y_content_uniformity_av.isna(), np.nan, ((r.y_dissolution < 80) | (r.y_content_uniformity_av > 15)).astype(float))      # batches that already failed at the press are not a forecast
    add('batch_reject', 'Batch will fail in the laboratory', r, 'lab_fail', QUAL_LATE, ['product_id', 'api_supplier', 'compr_machine'], [[], ['product_id']], 'known_at', kind='yes/no', when='after pressing and coating', use='Test the riskiest batches first, and hold them')
    m = P.machine_days(); mk = m.equipment_class.isin(MAKING)
    for w, c in ((7, 'fails_next_7d'), (7, 'wear_next_7d'), (3, 'wear_next_3d')): m['k_' + c] = m.t + w * DAY; m['y_' + c] = np.where(m['k_' + c] <= P.now, (m[c] > 0).astype(float), np.nan)
    simple = [['equipment_id'], ['equipment_class']]; ec = ['equipment_id', 'equipment_class']
    add('breakdown', 'Any breakdown within 7 days, all machines', m, 'y_fails_next_7d', FW + ['fails_30d', 'days_since_fail', 'run_h_since_service', 'days_since_service', 'temp_7d', 'age_years', 'starts_7d'], ec, simple, known='k_fails_next_7d', kind='yes/no', when='every morning', use='Technician planning', by=['equipment_id']); T[-1]['hows'] = ('linear', 'spline', 'boosting')
    add('wear_breakdown', 'Wear breakdown within 7 days, production machines', m[mk], 'y_wear_next_7d', FW, ec, simple, known='k_wear_next_7d', kind='yes/no', when='every morning', use='Service the machine before it stops', by=['equipment_id'])
    add('wear_breakdown_3d', 'Wear breakdown within 3 days, production machines', m[mk], 'y_wear_next_3d', FW, ec, simple, known='k_wear_next_3d', kind='yes/no', when='every morning', use='Move the service to the next free shift', by=['equipment_id'])
    s = steps_frame(P); add('step_time', 'How long a production step takes', s, 'y', ['kg', 'last5', 'vib_7d', 'vib_rise', 'fails_30d', 'days_since_service', 'days_since_fail', 'hour', 'weekday'], ['process_stage', 'product_id', 'equipment_id'], [['process_stage', 'product_id'], ['equipment_id', 'product_id']], unit='hours', when='when the step starts', use='Hour-by-hour schedule', by=['process_stage'])
    b['lead'] = (b.packa_end - b.dispe_start).dt.total_seconds() / 3600; gone = b.packa_end.fillna(b.qa_decision_at).fillna(pd.Timestamp('2100-01-01')); b['busy'] = [((b.dispe_start < x) & (gone > x)).sum() if pd.notna(x) else np.nan for x in b.dispe_start]; b['wd'] = b.dispe_start.dt.weekday; z = b[['product_id', 'packa_end', 'lead']].dropna().sort_values('packa_end'); z['prev_lead'] = z.groupby('product_id').lead.transform(lambda v: v.rolling(8, min_periods=2).median()); b = pd.merge_asof(b[b.start.notna()].sort_values('start'), z[['product_id', 'packa_end', 'prev_lead']].rename(columns={'packa_end': 'pe'}), left_on='start', right_on='pe', by='product_id', allow_exact_matches=False)
    add('lead_time', 'Hours from weighing to packed', b, 'lead', ['busy', 'wd', 'batch_size_kg', 'prev_lead', 'month'], ['product_id'], by_prod, 'start', 'packa_end', unit='hours', when='when raw material is weighed', use='Promise dates')
    b['qa_days'] = (b.qa_decision_at - b.packa_end).dt.total_seconds() / 86400; b['known2'] = b.qa_decision_at; q = b[b.packa_end.notna()].copy(); q['queue'] = [((q.packa_end < x) & (q.qa_decision_at.fillna(P.now) > x)).sum() for x in q.packa_end]; q['wd'] = q.packa_end.dt.weekday
    add('release_time', 'Days from packed to QA decision', q, 'qa_days', ['queue', 'wd', 'month', 'hardness_off_pct', 'api_d90_micron', 'rework_steps', 'blend_uniformity_rsd'], ['product_id'], [[], ['product_id']], 'packa_end', 'known2', unit='days', when='when packing ends', use='Customer dispatch dates')
    o = P('purchase_orders'); o['t'] = o.order_date; o['known'] = o.received_date.fillna(pd.Timestamp('2100-01-01')); o['lead'] = (o.promised_date - o.order_date).dt.days; o['month'] = o.order_date.dt.month; o = o.sort_values('order_date'); hist = o[['supplier_id', 'received_date', 'days_late']].dropna().sort_values('received_date'); hist['sup_late'] = hist.groupby('supplier_id').days_late.transform(lambda v: v.rolling(8, min_periods=2).mean()); o = pd.merge_asof(o, hist[['supplier_id', 'received_date', 'sup_late']].rename(columns={'received_date': 'rd'}), left_on='t', right_on='rd', by='supplier_id', allow_exact_matches=False)
    add('supplier_delay', 'Days a delivery will be late', o, 'days_late', ['lead', 'ordered_qty', 'order_value_inr', 'month', 'sup_late'], ['supplier_id', 'material_id'], [[], ['supplier_id']], unit='days', when='when the order is placed', use='Safety stock and chasing')
    l = P('material_lots'); l = l[(l.is_opening_stock == 0) & (l.lot_status != 'QUARANTINE')].copy(); l['y'] = (l.released_date - l.received_date).dt.days; l['t'] = l.received_date; l['known'] = l.released_date; l['type'] = l.material_id.map(P('materials').set_index('material_id').material_type); l['wd'] = l.t.dt.weekday; l['month'] = l.t.dt.month; l['queue'] = [((l.received_date < x) & (l.released_date > x)).sum() for x in l.received_date]
    add('lot_release', 'Days to release an incoming lot', l, 'y', ['wd', 'month', 'queue', 'received_qty'], ['type', 'material_id'], [[], ['type']], unit='days', when='on arrival', use='When stock becomes usable')
    d = weekly(P, 'dispatches', 'dispatch_date', 'product_id', 'cartons'); known = open_orders(P, d); d['lag_open_orders'] = 0.0 if known is None else known; add('demand', 'Cartons sent in the next 4 weeks, by product', d, 'y', [*([] if known is None else ['lag_open_orders']), 'lag1', 'lag2', 'mean4', 'mean8', 'mean13', 'mean26', 'year_ago', 'trend', 'workdays', 'month'], ['product_id'], ['mean4', 'mean13', 'year_ago'], unit='cartons', when='every Monday', use='Production plan')
    c = weekly(P, 'material_consumption', 'issued_at', 'material_id', 'quantity'); add('material_use', 'Raw material used in the next 4 weeks', c, 'y', ['lag1', 'lag2', 'mean4', 'mean8', 'mean13', 'mean26', 'year_ago', 'trend', 'workdays', 'month'], ['material_id'], ['mean4', 'mean13', 'year_ago'], unit='% of usual use', when='every Monday', use='Purchasing'); T[-1]['relative'] = 'scale'
    T[-2]['relative'] = 'scale'
    sp = P('spare_parts_usage').merge(P('maintenance_orders')[['order_id', 'created_at']], on='order_id'); P.mem['spares_dated'] = sp; e = weekly(P, 'spares_dated', 'created_at', 'spare_part_id', 'quantity'); add('spare_parts', 'Spare parts used in the next 4 weeks', e, 'y', ['lag1', 'mean4', 'mean8', 'mean13', 'mean26', 'workdays', 'month'], ['spare_part_id'], ['mean4', 'mean13', 'mean26'], unit='parts', when='every Monday', use='Spare stock')
    cal = P('calendar').set_index('calendar_date'); u = P('utility_consumption'); u = u[~u.utility_type.isin(['DIESEL', 'GENERATOR ELECTRICITY'])]; u = pd.concat([u, pd.DataFrame({'usage_date': P.now.normalize(), 'utility_type': u.utility_type.unique()})], ignore_index=True).sort_values('usage_date'); env = P('environmental_monitoring'); rh = env.groupby(env.reading_at.dt.normalize()).relative_humidity_pct.mean(); g = u.groupby('utility_type').consumption
    for k in (1, 2, 7): u[f'lag{k}'] = g.shift(k)
    u['mean7'] = g.transform(lambda v: v.shift().rolling(7).mean()); u['mean28'] = g.transform(lambda v: v.shift().rolling(28).mean()); u['same_day4'] = g.transform(lambda v: (v.shift(7) + v.shift(14) + v.shift(21) + v.shift(28)) / 4); u['day_type'] = u.usage_date.map(cal.day_type); u['prev_type'] = (u.usage_date - DAY).map(cal.day_type); u['wd'] = u.usage_date.dt.weekday; u['month'] = u.usage_date.dt.month; u['rh_yesterday'] = (u.usage_date - DAY).map(rh); u['known'] = u.usage_date + DAY
    add('utilities', 'Power, gas, steam and water use of the day', u.dropna(subset=['same_day4']), 'consumption', ['lag1', 'lag2', 'lag7', 'mean7', 'mean28', 'same_day4', 'wd', 'month', 'rh_yesterday'], ['utility_type', 'day_type', 'prev_type'], ['lag1', 'lag7', 'same_day4'], 'usage_date', unit='% of usual use', when='every morning', use='Energy buying and waste alerts'); T[-1]['relative'] = 'mean28'
    r = P('rooms').set_index('room_id'); a = env.sort_values(['room_id', 'reading_at']); a['wd'] = a.reading_at.dt.weekday; g = a.groupby('room_id'); a['rh_24h'] = g.relative_humidity_pct.transform(lambda v: v.rolling(6, min_periods=2).mean()); a['rh_7d'] = g.relative_humidity_pct.transform(lambda v: v.rolling(42, min_periods=6).mean()); a['rh_max24'] = g.relative_humidity_pct.transform(lambda v: v.rolling(6, min_periods=2).max()); a['t_24h'] = g.temperature_c.transform(lambda v: v.rolling(6, min_periods=2).mean()); a['exc_7d'] = g.is_excursion.transform(lambda v: v.rolling(42, min_periods=6).sum()); a['y'] = g.is_excursion.transform(lambda v: v[::-1].shift(1).rolling(6, min_periods=6).max()[::-1]); a['known'] = a.reading_at + DAY; a['month'] = a.reading_at.dt.month; a['room_to_limit'] = a.room_id.map(r.rh_max_pct) - a.rh_24h; a = a[a.reading_at.dt.hour == 8]
    add('room_alarm', 'Room goes out of limits in the next 24 hours', a, 'y', ['temperature_c', 'relative_humidity_pct', 'differential_pressure_pa', 'rh_24h', 'rh_7d', 'rh_max24', 't_24h', 'exc_7d', 'room_to_limit', 'month', 'wd'], ['room_id'], [['room_id'], ['month']], 'reading_at', kind='yes/no', when='every morning', use='Adjust air handling first', by=['room_id'])
    h = P('shift_attendance'); h['off'] = (h.attendance_status == 'ABSENT').astype(int); z = h[h.attendance_status != 'CALL-OUT'].groupby(['department', 'work_date']).agg(y=('off', 'sum'), n=('off', 'size')).reset_index(); z = z[z.n > 5]; last = z[z.work_date > z.work_date.max() - 7 * DAY].groupby('department').n.median().reset_index(); last['work_date'] = P.now.normalize(); z = pd.concat([z, last], ignore_index=True).sort_values('work_date'); g = z.groupby('department').y; z['lag1'] = g.shift(1); z['mean7'] = g.transform(lambda v: v.shift().rolling(6).mean()); z['mean28'] = g.transform(lambda v: v.shift().rolling(24).mean()); z['wd'] = z.work_date.dt.weekday; z['month'] = z.work_date.dt.month; z['known'] = z.work_date + DAY
    add('absence', 'People absent today, by department', z.dropna(subset=['mean28']), 'y', ['lag1', 'mean7', 'mean28', 'wd', 'month', 'n'], ['department'], ['mean7', 'mean28', ['department']], 'work_date', unit='people', when='every morning', use='Shift cover (never about one person)')
    v = P('deviations'); w = v.groupby(v.raised_at.dt.to_period('W-SUN').dt.start_time).size().reindex(pd.date_range('2024-04-01', P.now - 7 * DAY, freq='W-MON')).fillna(0); w.loc[w.index[-1] + 7 * DAY] = np.nan; w = pd.DataFrame({'t': w.index, 'y': w.values}); w['lag1'] = w.y.shift(1); w['mean4'] = w.y.shift(1).rolling(4).mean(); w['mean13'] = w.y.shift(1).rolling(13).mean(); w['month'] = w.t.dt.month; w['known'] = w.t + 7 * DAY; w['one'] = 'all'
    add('deviations', 'Quality deviations next week', w.dropna(subset=['mean13']), 'y', ['lag1', 'mean4', 'mean13', 'month'], ['one'], ['mean4', 'mean13'], unit='deviations', when='every Monday', use='QA workload')
    k = P('monthly_costs'); k['month_start'] = pd.to_datetime(k.month_start); k = k[k.month_start < P.now.replace(day=1).normalize()].sort_values('month_start'); nx = k[k.month_start == k.month_start.max()].copy(); nx['month_start'] += pd.DateOffset(months=1); nx['actual_inr'] = np.nan; k = pd.concat([k, nx], ignore_index=True); g = k.groupby('cost_element').actual_inr; k['lag1'] = g.shift(1); k['mean3'] = g.transform(lambda x: x.shift().rolling(3).mean()); k['year_ago'] = g.shift(12); k['month'] = k.month_start.dt.month; k['known'] = k.month_start + pd.DateOffset(months=1)
    add('monthly_cost', 'Cost next month, by cost type', k.dropna(subset=['mean3']), 'actual_inr', ['budget_inr', 'lag1', 'mean3', 'year_ago', 'month'], ['cost_element'], ['budget_inr', 'lag1', 'mean3'], 'month_start', unit='% of budget', when='on the 1st', use='Cash planning'); T[-1]['relative'] = 'budget_inr'
    return T

# ---------------------------------------------------------------- training and honest testing
class Ridge(RidgeCV):
    """Some versions of the maths library fail by chance on a correct table. Then a second, slower way is used."""
    def fit(s, X, y, **k):
        try: return super().fit(X, y, **k)
        except np.linalg.LinAlgError: s.gcv_mode = 'eigen'; return super().fit(X, y, **k)
def model(kind, how, num, cat, seed=0):
    yes = kind == 'yes/no'
    if how == 'spline':                                                                                 # smooth curves that go on in a straight line outside the known range
        pre = make_column_transformer((make_pipeline(SimpleImputer(strategy='median', keep_empty_features=True), StandardScaler(), SplineTransformer(n_knots=5, degree=3, extrapolation='linear', knots='quantile')), num), (OneHotEncoder(handle_unknown='ignore', min_frequency=5), cat)); return make_pipeline(pre, LogisticRegression(C=.05, max_iter=600) if yes else Ridge(np.logspace(-1, 4, 11)))
    if how == 'linear': pre = make_column_transformer((make_pipeline(SimpleImputer(strategy='median', add_indicator=False, keep_empty_features=True), StandardScaler()), num), (OneHotEncoder(handle_unknown='ignore', min_frequency=5), cat)); return make_pipeline(pre, LogisticRegression(C=.1, max_iter=400) if yes else Ridge(np.logspace(-2, 4, 13)))
    pre = make_column_transformer((OrdinalEncoder(handle_unknown='use_encoded_value', unknown_value=-1, encoded_missing_value=-1), cat), ('passthrough', num))
    if how == 'boosting': k = dict(learning_rate=.05, max_iter=220, max_leaf_nodes=12, min_samples_leaf=30, l2_regularization=5, max_features=.5, categorical_features=list(range(len(cat))), random_state=seed); return make_pipeline(pre, GBC(**k) if yes else GBR(**k))
    k = dict(n_estimators=250, min_samples_leaf=8, max_features=.4, n_jobs=2, random_state=seed); return make_pipeline(pre, SimpleImputer(strategy='median', keep_empty_features=True), RFC(**k) if yes else RFR(**k))
def simple_rule(rule, tr, te):
    if isinstance(rule, str): return te[rule].astype(float).fillna(tr._y.mean()).values
    a = tr[tr._t > tr._t.max() - pd.Timedelta(days=365)]
    if not rule: return np.full(len(te), a._y.mean())
    n = a.groupby(rule)._y.agg(['sum', 'size']); m = a._y.mean(); r = (n['sum'] + 5 * m) / (n['size'] + 5); k = pd.MultiIndex.from_frame(te[rule]) if len(rule) > 1 else te[rule[0]]; return pd.Series(k.map(r.to_dict()) if len(rule) > 1 else k.map(r)).astype(float).fillna(m).values
def loss(kind, y, p): return ((y - p) ** 2) if kind == 'yes/no' else np.abs(y - p)
def guess(m, kind, d, cols): return m.predict_proba(d[cols])[:, 1] if kind == 'yes/no' else m.predict(d[cols])
def prepare(T):
    d = T['d'].copy()
    if T.get('relative'):                                                                              # large and small items count the same
        s = d[T['relative']].abs().replace(0, np.nan); d['_scale'] = s; d['_y'] = 100 * d._y / s
        for c in set(T['num']) | {r for r in T['simple'] if isinstance(r, str)}:
            if c.startswith(('lag', 'mean', 'year', 'same', 'budget')): d[c] = 100 * d[c] / s
        if T['name'] in ('demand', 'material_use'):
            for c in ('lag1', 'lag2', 'lag3', 'lag4'): d[c] = d[c] * 4
    for c in T['cat']: d[c] = d[c].astype(object).where(d[c].notna(), 'none').astype(str)
    return d.replace([np.inf, -np.inf], np.nan)
def backtest(T, folds=('2026-01-01', '2026-04-01', '2026-07-01', '2026-10-01'), end=None, hows=('linear', 'spline', 'boosting', 'forest'), seed=0):
    import trust as X
    first = None; hows = T.get('hows', hows); d = prepare(T); kind, num, cat = T['kind'], T['num'], T['cat']; cols = num + cat; end = pd.Timestamp(end or '2100-01-01'); F = [pd.Timestamp(f) for f in folds]; res = []; picks = []
    for i, f in enumerate(F):
        stop = F[i + 1] if i + 1 < len(F) else end; tr = d[(d._known <= f) & (d._t < f) & d._y.notna()]; te = d[(d._t >= f) & (d._t < stop) & d._y.notna()].copy()
        if len(tr) < 60 or not len(te): continue
        cut = f - pd.Timedelta(days=120); a = tr[tr._known <= cut]; v = tr[tr._t > cut]
        if len(a) < 50 or len(v) < 8 or (kind == 'yes/no' and (a._y.sum() < 5 or v._y.sum() < 2)): cut = tr._t.quantile(.7); a = tr[tr._known <= cut]; v = tr[tr._t > cut]
        num = [c for c in T['num'] if a[c].nunique() > 5 or (a[c].nunique() > 1 and 'spline' not in hows)] or T['num'][:1]; cols = num + cat
        S = {str(r): loss(kind, v._y.values, simple_rule(r, a, v)).mean() for r in T['simple']}; best_s = min(T['simple'], key=lambda r: S[str(r)]); fit = {}
        for h in hows:
            if kind == 'yes/no' and a._y.nunique() < 2: continue
            fit[h] = model(kind, h, num, cat, seed).fit(a[cols], a._y)
        L = {h: loss(kind, v._y.values, guess(m, kind, v, cols)).mean() for h, m in fit.items()}; order = sorted(L, key=L.get); pick = order[0]; pv = guess(fit[pick], kind, v, cols)
        w = min(1.0, max(0.0, float(_blend(kind, v._y.values, pv, simple_rule(best_s, a, v))))); q = np.quantile(np.abs(v._y.values - (w * pv + (1 - w) * simple_rule(best_s, a, v))), .9) if kind == 'number' else np.nan
        m = model(kind, pick, num, cat, seed).fit(tr[cols], tr._y); te['model'] = w * guess(m, kind, te, cols) + (1 - w) * simple_rule(best_s, tr, te); te['simple'] = simple_rule(best_s, tr, te); te['band'] = q; te['fold'] = str(f.date()); te['odd'] = [x is not None for x in X.Known(tr, X.matters(fit[pick], kind, v, cols, num), cat).why(te)]; res.append(te); picks.append((pick, round(w, 2), str(best_s)))
        if first is None: first = v.assign(model=w * pv + (1 - w) * simple_rule(best_s, a, v))
    r = pd.concat(res); return (X.add_ranges(r, first, T['by']) if kind == 'number' else r), picks, first
def norm_cdf(z): return pd.Series(stats.norm.cdf(z), index=z.index)
def through_tests(d, dis, av):
    """Chance of a laboratory failure from the two predicted test results and their usual error. Works with few past failures, because it learns from every batch and not only from the failed ones."""
    a = norm_cdf((80 - d.batch_id.map(dis.model)) / d.batch_id.map(dis.band / 1.645)); b = 1 - norm_cdf((15 - d.batch_id.map(av.model)) / d.batch_id.map(av.band / 1.645)); return 1 - (1 - a.fillna(0)) * (1 - b.fillna(0))
def backtest_reject(T, R):
    r, picks, first = backtest(T, hows=('linear', 'forest')); dis, av = (R[k].drop_duplicates('batch_id').set_index('batch_id') for k in ('dissolution_late', 'content_uniformity')); r['direct'] = r.model; r['model'] = through_tests(r, dis, av); r['odd'] = (r.batch_id.map(dis.odd).eq(True) | r.batch_id.map(av.odd).eq(True)).values; return r, [('through the two predicted tests', 1.0, picks[0][2])] * len(picks), first
def _blend(kind, y, p, s):
    """How much to trust the model against the simple rule, measured on the validation months only."""
    d = p - s; return (d * (y - s)).sum() / max((d * d).sum(), 1e-9)
def score(T, r, reps=600, seed=1):
    """Improvement over the simple rule with a 99% range (strict, because many tasks are tried) from resampling whole weeks, because days next to each other are alike."""
    y, p, s = r._y.values, r.model.values, r.simple.values; kind = T['kind']; lm, ls = loss(kind, y, p), loss(kind, y, s); wk = r._t.dt.to_period('W').astype(str).values; u, inv = np.unique(wk, return_inverse=True); A = np.bincount(inv, lm); B = np.bincount(inv, ls); g = np.random.default_rng(seed); I = g.integers(0, len(u), (reps, len(u))); gain = 100 * (1 - A[I].sum(1) / B[I].sum(1)); lo, hi = np.percentile(gain, [.5, 99.5]); won = sum(lm[r.fold.values == f].sum() < ls[r.fold.values == f].sum() for f in np.unique(r.fold)); nf = r.fold.nunique(); out = dict(name=T['name'], plain=T['plain'], n=len(r), weeks=len(u), gain=100 * (1 - lm.sum() / ls.sum()), lo=lo, hi=hi, unit=T['unit'], when=T['when'], use=T['use'], kind=kind)
    if kind == 'yes/no':
        out.update(events=int(y.sum()), rate=y.mean(), auc=roc_auc_score(y, p) if 0 < y.sum() < len(y) else np.nan, auc_simple=roc_auc_score(y, s) if 0 < y.sum() < len(y) else np.nan, ap=average_precision_score(y, p) if y.sum() else np.nan, brier=lm.mean(), brier_simple=ls.mean()); k = max(1, int(round(len(y) * .1))); top = np.argsort(-p)[:k]; out['top10_catch'] = y[top].sum() / max(1, y.sum()); out['top10_hit'] = y[top].mean()
        q = pd.qcut(pd.Series(p).rank(method='first'), 5, labels=False); out['calibration'] = [[round(float(p[q == i].mean()), 4), round(float(y[q == i].mean()), 4)] for i in range(5)]; out['cal_error'] = float(np.mean([abs(a - b) for a, b in out['calibration']]))
    else: out.update(mae=lm.mean(), mae_simple=ls.mean(), r2=1 - ((y - p) ** 2).sum() / ((y - y.mean()) ** 2).sum(), r2_simple=1 - ((y - s) ** 2).sum() / ((y - y.mean()) ** 2).sum(), cover90=((y >= r.lo.values) & (y <= r.hi.values)).mean(), cover_worst=float(pd.Series((y >= r.lo.values) & (y <= r.hi.values)).groupby(r.fold.values).mean().min()), band=float(np.median(r.band)), typical=float(np.median(y)))
    odd = r.odd.values.astype(bool); out['quarters_won'] = f'{won} of {nf}'; out['odd_pct'] = float(100 * odd.mean()); out['odd_error'] = float(lm[odd].mean() / lm[~odd].mean()) if odd.sum() >= 5 and lm[~odd].mean() > 0 else np.nan
    out['verdict'] = 'USE' if lo > 0 and out['gain'] >= 3 and won >= nf - 1 else 'WEAK' if out['gain'] >= 1 and hi > 3 else 'NO BETTER THAN A SIMPLE RULE'
    return out
