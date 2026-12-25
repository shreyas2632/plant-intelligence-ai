"""Exploratory, descriptive and statistical analysis: what the data looks like, what happened, and which differences are real."""
import numpy as np, pandas as pd, warnings
from scipy import stats, optimize
warnings.filterwarnings('ignore'); DAY = pd.Timedelta(days=1)
TESTS = {'y_dissolution': ('Dissolution', '%', 80, None), 'y_assay': ('Assay', '%', 95, 105), 'y_content_uniformity_av': ('Content uniformity', 'AV', None, 15), 'y_water_content': ('Water', '%', None, 5), 'weight_variation_rsd': ('Weight variation', '% RSD', None, 3), 'friability': ('Friability', '%', None, 1), 'y_related_substances': ('Related substances', '%', None, .5), 'blend_uniformity_rsd': ('Blend uniformity', '% RSD', None, 5)}

# ---------------------------------------------------------------- exploratory: every table, every column
def profile(P):
    """One row for every column of every table: gaps, spread, shape and outliers."""
    names = [r[0] for r in P.db.execute("SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE '\\_%' ESCAPE '\\' AND name NOT LIKE 'sqlite%' ORDER BY 1")]; rows = []; tabs = []
    for t in names:
        d = P(t); dc = [c for c in d if str(d[c].dtype).startswith('datetime')]; lo = min((d[c].min() for c in dc if d[c].notna().any()), default=None); hi = max((d[c].max() for c in dc if d[c].notna().any()), default=None)
        tabs.append(dict(table=t, rows=len(d), columns=d.shape[1], empty_pct=round(100 * d.isna().mean().mean(), 2) if d.size else 0, first=str(lo)[:10] if lo is not None else '', last=str(hi)[:10] if hi is not None else ''))
        for c in d:
            v = d[c].dropna(); r = dict(table=t, column=c, type='number' if pd.api.types.is_numeric_dtype(v) else 'date' if c in dc else 'text', filled=len(v), empty_pct=round(100 * (1 - len(v) / max(1, len(d))), 2), different=int(v.nunique()))
            if r['type'] == 'number' and len(v):
                q = v.quantile([0, .01, .25, .5, .75, .99, 1]).values; iqr = q[4] - q[2]; s = float(v.std()) if len(v) > 1 else 0
                r.update(mean=v.mean(), sd=s, min=q[0], p1=q[1], p25=q[2], median=q[3], p75=q[4], p99=q[5], max=q[6], skew=v.skew() if s else 0, kurtosis=v.kurtosis() if s else 0, outlier_pct=100 * float(((v < q[2] - 3 * iqr) | (v > q[4] + 3 * iqr)).mean()) if iqr else 0)
            elif len(v): m = v.astype(str).value_counts(); r.update(most_common=m.index[0], most_common_pct=100 * m.iloc[0] / len(v))
            rows.append(r)
    return pd.DataFrame(tabs), pd.DataFrame(rows).round(4)

# ---------------------------------------------------------------- descriptive: what happened, month by month
def monthly(P):
    M = lambda s: s.dt.to_period('M').dt.to_timestamp(); b = P('batches'); st = P('batch_steps'); f = P.failures(); dt = P('equipment_downtime'); po = P('purchase_orders'); a = P('shift_attendance'); k = P('monthly_costs'); k['month_start'] = pd.to_datetime(k.month_start); out = pd.DataFrame(index=pd.date_range('2024-04-01', P.now - DAY, freq='MS'))
    done = b[b.batch_status.isin(['RELEASED', 'REJECTED'])]; g = done.groupby(M(done.manufactured_date)); out['batches'] = g.size(); out['rejected'] = g.batch_status.apply(lambda v: (v == 'REJECTED').sum()); out['reject_pct'] = 100 * out.rejected / out.batches; out['right_first_time_pct'] = 100 * g.apply(lambda v: ((v.rework_count == 0) & (v.batch_status == 'RELEASED')).mean()); out['yield_pct'] = g.yield_pct.mean()
    out['packed_million_tablets'] = g.packed_tablets.sum() / 1e6; w = st[st.is_rework == 0].groupby('batch_id').agg(s=('started_at', 'min'), e=('finished_at', 'max')); z = done.set_index('batch_id').join(w); out['lead_time_h'] = ((z.e - z.s).dt.total_seconds() / 3600).groupby(M(z.manufactured_date)).median(); out['release_days'] = ((z.qa_decision_at - z.e).dt.total_seconds() / 86400).groupby(M(z.manufactured_date)).median()
    out['breakdowns'] = f.groupby(M(f.created_at)).size(); d = dt[dt.downtime_category == 'BREAKDOWN']; out['breakdown_hours'] = d.groupby(M(d.started_at)).duration_minutes.sum() / 60; h = P.sensors(); rh = h.groupby(M(h.hour)).running_minutes.sum() / 60; out['running_hours'] = rh; sens = f[f.equipment_id.isin(h.equipment_id.unique())]; out['hours_between_breakdowns'] = rh / sens.groupby(M(sens.created_at)).size(); out['repair_hours'] = f.groupby(M(f.created_at)).repair_hours.mean()
    r = po[po.days_late.notna()]; out['suppliers_on_time_pct'] = 100 * (r.days_late <= 0).groupby(M(r.received_date)).mean(); pm = P('preventive_maintenance'); out['service_on_time_pct'] = 100 * (pm.compliance_status == 'ON TIME').groupby(M(pm.planned_date)).mean(); s = a[a.attendance_status != 'CALL-OUT']; out['absence_pct'] = 100 * (s.attendance_status == 'ABSENT').groupby(M(s.work_date)).mean()
    v = P('deviations'); out['deviations'] = v.groupby(M(v.raised_at)).size(); c = v[v.closed_at.notna()]; out['deviation_close_days'] = ((c.closed_at - c.raised_at).dt.total_seconds() / 86400).groupby(M(c.raised_at)).median(); e = P('environmental_monitoring'); out['room_alarm_pct'] = 100 * e.is_excursion.groupby(M(e.reading_at)).mean(); q = k.groupby('month_start').actual_inr.sum(); out['cost_million_inr'] = q / 1e6; out['cost_per_1000_tablets'] = q / (out.packed_million_tablets * 1000)
    s = P('dispatches'); out['sales_million_inr'] = s.groupby(M(s.dispatch_date)).revenue_inr.sum() / 1e6; u = P('utility_consumption'); el = u[u.utility_type.isin(['GRID ELECTRICITY', 'GENERATOR ELECTRICITY'])]; out['kwh_per_1000_tablets'] = el.groupby(M(el.usage_date)).consumption.sum() / (out.packed_million_tablets * 1000); out[['rejected', 'breakdowns', 'deviations']] = out[['rejected', 'breakdowns', 'deviations']].fillna(0)
    out['partial'] = 0; out.loc[out.index[-1], 'partial'] = int(P.now < out.index[-1] + pd.DateOffset(months=1)); return out.rename_axis('month').reset_index()
def pareto(P):
    """Where the losses sit: the few causes that make most of the loss."""
    d = P('equipment_downtime'); f = P.failures(); v = P('deviations'); b = P('batches'); m = P('maintenance_orders'); k = P('monthly_costs'); st = P('batch_steps'); R = {}
    def top(name, s, unit, n=12): s = s.sort_values(ascending=False); R[name] = dict(unit=unit, rows=[dict(item=str(i), value=float(x), share=100 * float(x) / float(s.sum()), running=100 * float(c) / float(s.sum())) for i, x, c in zip(s.index[:n], s.values[:n], s.cumsum().values[:n])])
    top('Hours lost by reason', d.groupby('downtime_reason').duration_minutes.sum() / 60, 'hours'); top('Breakdown hours by machine', d[d.downtime_category == 'BREAKDOWN'].groupby('equipment_id').duration_minutes.sum() / 60, 'hours'); top('Breakdowns by failure type', f.groupby('failure_mode').size(), 'breakdowns'); top('Rejected batches by reason', b[b.batch_status == 'REJECTED'].groupby('rejection_reason').size(), 'batches'); top('Quality deviations by root cause', v.groupby('root_cause_category').size(), 'deviations'); top('Repair and service cost by machine', m.groupby('equipment_id').total_cost_inr.sum() / 1e6, 'million INR'); top('Cost by type', k.groupby('cost_element').actual_inr.sum() / 1e6, 'million INR'); top('Repeated steps by stage', st[st.is_rework == 1].groupby('process_stage').size(), 'steps')
    return R
def oee(P):
    """Overall equipment effectiveness of presses and packing lines on worked time: time running x speed x good tablets."""
    s = P('batch_steps'); p = P('products').set_index('product_id'); b = P('batches').set_index('batch_id'); q = P('packaging_operations').set_index('batch_step_id'); eq = P('equipment').set_index('equipment_id'); d = P('equipment_downtime'); out = []; ch = d[d.downtime_category == 'CHANGEOVER AND CLEANING'].groupby('equipment_id').duration_minutes.sum() / 60
    for e in eq.index[eq.equipment_class.isin(['TABLET PRESS', 'BLISTER LINE'])]:
        z = s[(s.equipment_id == e) & (s.step_status == 'COMPLETED')].copy(); busy = (z.finished_at - z.started_at).dt.total_seconds().sum() / 3600; run = z.run_hours.sum(); made = (z.output_qty + z.rejected_tablets).sum()
        if eq.equipment_class[e] == 'TABLET PRESS': std = (p.std_press_rate_k_tab_h.reindex(z.batch_id.map(b.product_id)).values * eq.rated_capacity[e] / 190 * 1000 * z.run_hours).sum()
        else: std = (q.standard_speed_k_tab_h.reindex(z.batch_step_id).values * 1000 * z.run_hours).sum()
        av = run / (busy + ch.get(e, 0)); sp = min(1, made / std); go = z.output_qty.sum() / made; out.append(dict(machine=e, time_pct=100 * av, speed_pct=100 * sp, good_pct=100 * go, oee_pct=100 * av * sp * go, hours_worked=busy + ch.get(e, 0)))
    return out

# ---------------------------------------------------------------- statistical
def bh(p):
    """Benjamini-Hochberg: keeps false alarms at 5% when many tests are run together."""
    p = np.asarray(p, float); o = np.argsort(p); n = len(p); q = np.empty(n); q[o] = np.minimum.accumulate((p[o] * n / np.arange(1, n + 1))[::-1])[::-1]; return np.minimum(q, 1)
def tests(P):
    """Questions asked of the data. The unit of each test is chosen so that related rows are not counted as separate proof."""
    b = P.batch_table(); R = []; f = P.failures(); md = P.machine_days()
    within = lambda c: b[c] - b.groupby('product_id')[c].transform('mean')
    def add(q, how, stat, p, effect, unit, n): R.append(dict(question=q, method=how, p=float(p), effect=float(effect), unit=unit, n=int(n)))
    def two(q, x, y, unit, how='Welch t-test'): x, y = pd.Series(x).dropna(), pd.Series(y).dropna(); t = stats.ttest_ind(x, y, equal_var=False); add(q, how, t.statistic, t.pvalue, x.mean() - y.mean(), unit, len(x) + len(y))
    def many(q, col, by, unit, d=b): g = [v.dropna().values for _, v in d.groupby(by)[col] if v.notna().sum() > 5]; t = stats.kruskal(*g); m = [np.median(v) for v in g]; add(q, 'Kruskal-Wallis', t.statistic, t.pvalue, max(m) - min(m), unit, sum(map(len, g)))
    for c in list(TESTS) + ['yield_pct', 'loss_on_drying', 'pack_reject_pct', 'hardness_off_pct']: b['w_' + c] = within(c)
    lots = b[b.y_dissolution.notna()].groupby(['api_material', 'api_supplier', 'api_lot'])[['w_y_dissolution', 'w_y_assay', 'w_y_water_content', 'w_friability']].mean().reset_index(); two('Do lots from SUP-02 give lower dissolution?', lots[lots.api_supplier == 'SUP-02'].w_y_dissolution, lots[lots.api_supplier != 'SUP-02'].w_y_dissolution, '% points', 'Welch t-test, one value per lot'); two('Do lots from SUP-02 change assay?', lots[lots.api_supplier == 'SUP-02'].w_y_assay, lots[lots.api_supplier != 'SUP-02'].w_y_assay, '% points', 'Welch t-test, one value per lot'); two('Do lots from SUP-02 change tablet water?', lots[lots.api_supplier == 'SUP-02'].w_y_water_content, lots[lots.api_supplier != 'SUP-02'].w_y_water_content, '% points', 'Welch t-test, one value per lot')
    r = b[b.rejected.notna()]; o = pd.crosstab(r.api_supplier == 'SUP-02', r.rejected); add('Are batches with SUP-02 material rejected more often?', 'Fisher exact test', 0, stats.fisher_exact(o)[1], 100 * (r[r.api_supplier == 'SUP-02'].rejected.mean() - r[r.api_supplier != 'SUP-02'].rejected.mean()), '% points', len(r)); many('Do the three presses differ in weight variation?', 'w_weight_variation_rsd', 'compr_machine', '% RSD'); many('Do the two dryers leave different moisture?', 'w_loss_on_drying', 'dryin_machine', '% points'); many('Do the packing lines differ in tablets rejected?', 'w_pack_reject_pct', 'packa_machine', '% points'); many('Do the granulators differ in dissolution?', 'w_y_dissolution', 'granu_machine', '% points'); many('Do the coaters differ in dissolution?', 'w_y_dissolution', 'coati_machine', '% points')
    day = b[b.loss_on_drying.notna()].groupby(b.dryin_start.dt.normalize()).agg(x=('w_loss_on_drying', 'mean'), m=('month', 'first')); two('Is moisture after drying higher from June to October?', day[day.m.between(6, 10)].x, day[~day.m.between(6, 10)].x, '% points', 'Welch t-test, one value per day'); two('Do repeated steps lower the yield?', b[b.rework_steps > 0].w_yield_pct, b[b.rework_steps == 0].w_yield_pct, '% points')
    s = P('batch_steps'); c = s[(s.process_stage == 'COMPRESSION') & (s.step_status == 'COMPLETED')].copy(); c['shift'] = pd.cut((c.started_at.dt.hour - 6) % 24, [-1, 7, 15, 23], labels=['A', 'B', 'C']); c['rej'] = 100 * c.rejected_tablets / (c.output_qty + c.rejected_tablets); c['product_id'] = c.batch_id.map(b.set_index('batch_id').product_id); c['rej'] -= c.groupby(['product_id', 'equipment_id']).rej.transform('mean'); many('Does the shift change press rejects?', 'rej', 'shift', '% points', c)
    wd = f[f.equipment_id.isin(['BLI-01', 'BLI-02', 'BLI-03', 'TCP-01', 'TCP-02', 'TCP-03'])]; h = P.sensors(); h = h[h.equipment_id.isin(wd.equipment_id.unique())]; run = (h.groupby(h.hour.dt.weekday).running_minutes.sum() / 60).reindex(range(7)).fillna(0); obs = wd.created_at.dt.weekday.value_counts().reindex(range(7)).fillna(0); ok = run > run.max() * .3; ex = obs[ok].sum() * run[ok] / run[ok].sum(); t = stats.chisquare(obs[ok], ex); rate = obs[ok] / run[ok] * 1000; add('Do breakdowns depend on the weekday, per running hour?', 'Chi-square test', t.statistic, t.pvalue, rate.max() - rate.min(), 'per 1,000 h', obs[ok].sum())
    o = P('purchase_orders'); o = o[o.days_late.notna()]; many('Do suppliers differ in days late?', 'days_late', 'supplier_id', 'days', o); q = o.copy(); q['half'] = q.order_date < '2025-08-01'; two('Did supplier delays change after August 2025?', q[~q.half].days_late, q[q.half].days_late, 'days')
    pm = P('preventive_maintenance'); pm = pm[pm.vibration_after_mm_s.notna() & pm.vibration_before_mm_s.notna() & (pm.plan_type == 'PREVENTIVE')]; t = stats.wilcoxon(pm.vibration_after_mm_s - pm.vibration_before_mm_s); add('Is vibration lower right after a service?', 'Wilcoxon paired test', t.statistic, t.pvalue, (pm.vibration_after_mm_s - pm.vibration_before_mm_s).mean(), 'mm/s', len(pm)); a = P('shift_attendance'); a = a[a.attendance_status != 'CALL-OUT']; a['off'] = 100 * (a.attendance_status == 'ABSENT'); g = a.groupby(['work_date', 'shift']).off.mean().unstack(); t = stats.friedmanchisquare(*[g.dropna()[c].values for c in g]); add('Is absence different between shifts?', 'Friedman test by day', t.statistic, t.pvalue, g.mean().max() - g.mean().min(), '% points', len(g.dropna()))
    lz = b[b.y_dissolution.notna()]; two('Does mixing two raw material lots in one batch change dissolution?', lz[lz.api_lots_mixed > 1].w_y_dissolution, lz[lz.api_lots_mixed == 1].w_y_dissolution, '% points'); d = pd.DataFrame(R); d['p_adjusted'] = bh(d.p); d['real'] = d.p_adjusted < .05; return d
def links(P):
    """Every pair of batch measurements inside the same product, with false alarms controlled. Links are not proof of cause."""
    b = P.batch_table(); C = ['api_d90_micron', 'api_potency_pct', 'api_lod', 'api_age_days', 'excipient_lod', 'end_point_power', 'wet_mixing_time', 'binder_addition_time', 'inlet_air_temperature', 'loss_on_drying', 'blend_uniformity_rsd', 'main_compression_force', 'turret_speed', 'hardness_off_pct', 'friability', 'weight_variation_rsd', 'coating_weight_gain', 'spray_rate', 'exhaust_air_temperature', 'compr_vib_7d', 'dryin_vib_7d', 'granu_vib_7d', 'dryin_rh', 'compr_rh', 'yield_pct', 'pack_reject_pct', 'y_dissolution', 'y_assay', 'y_content_uniformity_av', 'y_water_content', 'y_related_substances', 'y_microbial_count']; C = [c for c in C if c in b]
    z = b[C].groupby(b.product_id).rank(pct=True); z = z - z.groupby(b.product_id).transform('mean'); n = z.notna().astype(int).T @ z.notna().astype(int); r = z.corr(min_periods=100); out = []
    for i, x in enumerate(C):
        for y in C[i + 1:]:
            if pd.notna(r.loc[x, y]): k = n.loc[x, y]; t = r.loc[x, y] * np.sqrt((k - 2) / max(1e-9, 1 - r.loc[x, y] ** 2)); out.append(dict(a=x, b=y, rho=float(r.loc[x, y]), n=int(k), p=float(2 * stats.t.sf(abs(t), k - 2))))
    d = pd.DataFrame(out); d['p_adjusted'] = bh(d.p); d['real'] = d.p_adjusted < .05; return d.sort_values('rho', key=np.abs, ascending=False).reset_index(drop=True), r.round(3)
def control(P):
    """Control charts per product and month, capability, and the share of batches expected outside the limit."""
    b = P.batch_table().sort_values('manufactured_date'); out = []; cap = []; g0 = np.random.default_rng(3)
    for col, (name, unit, lo, hi) in TESTS.items():
        if col not in b: continue
        for p, g in b[b[col].notna()].groupby('product_id'):
            v = g[col].values.astype(float)
            if len(v) < 60: continue
            base = v[g.manufactured_date.values < np.datetime64('2025-04-01')]; mr = np.abs(np.diff(base)).mean() / 1.128; c = base.mean(); up, dn = c + 3 * mr, c - 3 * mr; last = v[g.manufactured_date.values >= np.datetime64(P.now - 90 * DAY)]; side = np.sign(v - c); run = pd.Series(side).groupby((pd.Series(side) != pd.Series(side).shift()).cumsum()).transform('size').values
            out.append(dict(test=name, unit=unit, product=p, centre=c, upper=up, lower=dn, batches=len(v), outside=int(((v > up) | (v < dn)).sum()), outside_last_90d=int(((last > up) | (last < dn)).sum()), batches_last_90d=len(last), long_runs=int((run >= 9).sum()), centre_last_90d=float(last.mean()) if len(last) else None))
            def ppk(x): s = x.std(ddof=1); return min((x.mean() - lo) / 3 / s if lo is not None else np.inf, (hi - x.mean()) / 3 / s if hi is not None else np.inf)
            for when, x in (('first year', base), ('last 90 days', last)):
                if len(x) >= 20: B = [ppk(g0.choice(x, len(x))) for _ in range(300)]; cap.append(dict(test=name, product=p, when=when, ppk=float(ppk(x)), low=float(np.percentile(B, 2.5)), high=float(np.percentile(B, 97.5)), n=len(x)))
    r = b[b.rejected.notna()]; g = r.groupby(r.manufactured_date.dt.to_period('M').dt.to_timestamp()).rejected.agg(['sum', 'size']); base = g[g.index < '2025-04-01']; pb = base['sum'].sum() / base['size'].sum(); p = pd.DataFrame({'month': g.index, 'reject_pct': 100 * g['sum'].values / g['size'].values, 'limit': [100 * stats.binom.ppf(.9973, n, pb) / n for n in g['size']], 'usual': 100 * pb}); p['alarm'] = p.reject_pct > p.limit; return pd.DataFrame(out), pd.DataFrame(cap), p
def weibull(P):
    """Running hours between a repair or service and the next wear breakdown. Lives that did not end in a wear breakdown count as 'at least this long'."""
    h = P.sensors(); f = P.failures(); v = P.services(); eq = P('equipment').set_index('equipment_id'); L = []
    for e, g in h.groupby('equipment_id'):
        cum = (g.set_index('hour').running_minutes.fillna(0).cumsum() / 60); ft = f[f.equipment_id == e]; ev = [(t, 1 if c == 'WEAR' else 0) for t, c in zip(ft.created_at, ft.cause_category)] + [(t, 0) for t in v[v.equipment_id == e].started_at.dropna()]; ev = sorted(ev) + [(P.now, 0)]; at = lambda t: float(cum.asof(t)) if t >= cum.index[0] else 0.0; prev = None
        for t, dead in ev:
            if prev is not None and at(t) - prev > .5: L.append(dict(machine=e, group=eq.equipment_class[e], hours=at(t) - prev, failed=dead))
            prev = at(t)
    L = pd.DataFrame(L); out = []; curves = {}; g0 = np.random.default_rng(5)
    def fit(x, d):
        nll = lambda q: -(d * (q[0] + (np.exp(q[0]) - 1) * (np.log(x) - q[1]) - q[1]) - np.exp(np.exp(q[0]) * (np.log(x) - q[1]))).sum(); r = optimize.minimize(nll, [0, np.log(x.sum() / max(1, d.sum()))], method='Nelder-Mead'); return np.exp(r.x)
    for by in ('group', 'machine'):
        for k, g in L.groupby(by):
            if g.failed.sum() < 8: continue
            x, d = g.hours.values, g.failed.values; s, sc = fit(x, d); B = [];
            for _ in range(60): i = g0.integers(0, len(x), len(x)); B.append(fit(x[i], d[i])[0]) if d[i].sum() > 3 else None
            lo, hi = np.percentile(B, [2.5, 97.5]); out.append(dict(level=by, name=k, wear_breakdowns=int(d.sum()), lives=len(x), shape=float(s), shape_low=float(lo), shape_high=float(hi), typical_life_h=float(sc * np.log(2) ** (1 / s)), life_10pct_h=float(sc * (-np.log(.9)) ** (1 / s)), scale=float(sc), reading='Risk grows with running hours: planned service helps' if lo > 1 else 'Risk does not clearly grow with hours: watch the condition instead'))
            if by == 'group': o = np.argsort(x); xs, ds = x[o], d[o]; n = len(xs) - np.arange(len(xs)); S = np.cumprod(1 - ds / n); curves[k] = [[float(a), float(c)] for a, c in list(zip(xs, S))[::max(1, len(xs) // 60)]]
    return pd.DataFrame(out), curves, L
def trends(P, m):
    """Which monthly figures moved, and when: Mann-Kendall trend, then the best single break point tested by shuffling."""
    out = []; m = m[m.partial == 0]; g = np.random.default_rng(7)
    for c in m.columns.drop(['month', 'partial']):
        v = m[c].astype(float); ok = v.notna(); x = v[ok].values; mo = m.month[ok].values
        if len(x) < 18 or np.std(x) == 0: continue
        r = stats.kendalltau(np.arange(len(x)), x); sl = stats.theilslopes(x)[0] * 12
        def best(z): S = [(abs(z[:i].mean() - z[i:].mean()) * np.sqrt(i * (len(z) - i) / len(z)), i) for i in range(4, len(z) - 3)]; return max(S)
        s, i = best(x); pc = np.mean([best(g.permutation(x))[0] >= s for _ in range(500)]); out.append(dict(figure=c, change_per_year=float(sl), trend_p=float(r.pvalue), break_month=str(mo[i])[:7], before=float(x[:i].mean()), after=float(x[i:].mean()), break_p=float(max(pc, 1 / 500))))
    d = pd.DataFrame(out); d['trend_p_adjusted'] = bh(d.trend_p); d['break_p_adjusted'] = bh(d.break_p); d['moved'] = (d.trend_p_adjusted < .05) | (d.break_p_adjusted < .05); return d
def variance(P):
    """How much of the spread in each laboratory result comes from the product, the material lot, the machine and the month."""
    b = P.batch_table(); b['ym'] = b.manufactured_date.dt.strftime('%Y-%m'); out = []
    for c in ('y_dissolution', 'y_content_uniformity_av', 'y_water_content', 'y_assay', 'weight_variation_rsd', 'yield_pct', 'pack_reject_pct'):
        d = b[b[c].notna()].copy(); r = d[c].astype(float) - d[c].mean(); tot = (r ** 2).sum(); row = dict(result=c.removeprefix('y_')); 
        for k, by in (('product', 'product_id'), ('material lot', 'api_lot'), ('press', 'compr_machine'), ('month', 'ym')):
            gr = r.groupby(d[by]); between = (gr.transform('mean') ** 2).sum(); q = d[by].nunique(); within = (r ** 2).sum(); mse = (within - between) / max(1, len(r) - q); row[k] = max(0.0, 100 * (between - (q - 1) * mse) / tot); r = r - gr.transform('mean')
        row['batch to batch'] = max(0.0, 100 - sum(v for k, v in row.items() if k != 'result')); out.append(row)
    return out
def seasons(P):
    """Yearly and weekly pattern strength of daily energy and room humidity (0 = none, 1 = only pattern)."""
    from statsmodels.tsa.seasonal import STL
    u = P('utility_consumption'); e = P('environmental_monitoring'); S = {k: g.set_index('usage_date').consumption.asfreq('D').interpolate() for k, g in u.groupby('utility_type') if k not in ('DIESEL', 'GENERATOR ELECTRICITY')}; S['ROOM HUMIDITY'] = e.groupby(e.reading_at.dt.normalize()).relative_humidity_pct.mean().asfreq('D').interpolate(); out = []
    for k, v in S.items(): r = STL(v, period=7, robust=True).fit(); m = v.groupby(v.index.month).mean(); out.append(dict(series=k, weekly_strength=float(max(0, 1 - r.resid.var() / (r.seasonal + r.resid).var())), highest_month=int(m.idxmax()), lowest_month=int(m.idxmin()), high_vs_low_pct=float(100 * (m.max() / m.min() - 1))))
    return out
def groups(P):
    """Natural groups of batches, found without telling the program anything about suppliers or rejects."""
    from sklearn.mixture import GaussianMixture
    from sklearn.preprocessing import StandardScaler
    from sklearn.decomposition import PCA
    b = P.batch_table(); C = ['api_d90_micron', 'api_potency_pct', 'blend_uniformity_rsd', 'hardness_off_pct', 'friability', 'weight_variation_rsd', 'y_dissolution', 'y_content_uniformity_av', 'y_water_content', 'y_assay']; d = b.dropna(subset=C).copy(); z = d[C] - d.groupby('product_id')[C].transform('median'); z = StandardScaler().fit_transform(z.clip(z.quantile(.002), z.quantile(.998), axis=1)); pc = PCA(4, random_state=0).fit(z); x = pc.transform(z); fits = {k: GaussianMixture(k, random_state=0, n_init=4, reg_covar=1e-3).fit(x) for k in range(1, 6)}; k = min(fits, key=lambda i: fits[i].bic(x)); d['group'] = fits[k].predict(x); order = d.groupby('group').y_dissolution.mean().sort_values(ascending=False).index; d['group'] = d.group.map({g: i + 1 for i, g in enumerate(order)})
    G = d.groupby('group').agg(batches=('batch_id', 'size'), sup02_pct=('api_supplier', lambda v: 100 * (v == 'SUP-02').mean()), rejected_pct=('rejected', lambda v: 100 * v.mean()), d90=('api_d90_micron', 'mean'), dissolution=('y_dissolution', 'mean')).reset_index(); d['pc1'], d['pc2'] = x[:, 0], x[:, 1]; return dict(groups=G.round(2).to_dict('records'), bic={str(i): float(f.bic(x)) for i, f in fits.items()}, explained=[round(float(v), 3) for v in pc.explained_variance_ratio_], loadings={c: [round(float(v), 2) for v in pc.components_[:2, i]] for i, c in enumerate(C)}), d[['batch_id', 'product_id', 'api_supplier', 'group', 'pc1', 'pc2', 'rejected']]
