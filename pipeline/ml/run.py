"""Runs the analysis. setup: once. daily: every morning after the master database is loaded. full: once a week, learns again and redoes every analysis.

python3 ml/run.py setup --dataset "<dataset folder>"   |   python3 ml/run.py daily   |   python3 ml/run.py full
"""
import argparse, datetime as dt, glob, json, math, os, pickle, sqlite3, sys, time
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parent))
import numpy as np, pandas as pd, sklearn, scipy
import data, predict as M, trust as U
DAY = pd.Timedelta(days=1); VERSION = 4
LABEL = 'Synthetic data. This is a learning project, not proof that any rule or certificate is met.'

def clean(o):
    """Plain values that every program can read. Missing numbers become null, never NaN."""
    if o is pd.NaT or o is pd.NA: return None
    if isinstance(o, dict): return {str(k): clean(v) for k, v in o.items()}
    if isinstance(o, (list, tuple, np.ndarray)): return [clean(v) for v in (o.tolist() if isinstance(o, np.ndarray) else o)]
    if isinstance(o, (np.floating, float)): return None if not math.isfinite(o) else float(f'{float(o):.10g}')
    if isinstance(o, (np.integer,)): return int(o)
    if isinstance(o, (np.bool_,)): return bool(o)
    if isinstance(o, (pd.Timestamp, dt.datetime, dt.date)): return str(o)[:16]
    return o
def rec(d): return d.replace({np.nan: None}).to_dict('records')
class Store:
    """6_analysis/analysis.db: results as plain tables, ready for Power BI. Files are written aside and then swapped, so a crash never leaves half a file."""
    def __init__(s, home): s.dir = Path(home) / '6_analysis'; s.dir.mkdir(exist_ok=True); s.db = sqlite3.connect(s.dir / 'analysis.db', timeout=60); s.db.execute('PRAGMA journal_mode=TRUNCATE' if os.name != 'nt' else 'PRAGMA journal_mode=DELETE'); s.db.execute('CREATE TABLE IF NOT EXISTS predictions(task TEXT, item TEXT, made_at TEXT, for_time TEXT, prediction REAL, simple REAL, low REAL, high REAL, source TEXT, actual REAL, PRIMARY KEY(task, item, for_time))'); s.db.execute('CREATE TABLE IF NOT EXISTS runs(started_at TEXT, kind TEXT, data_until TEXT, result TEXT, message TEXT, seconds REAL)'); s.db.commit()
    def table(s, name, d):
        d = pd.DataFrame(d).copy()
        for c in d: d[c] = d[c].map(lambda v: json.dumps(clean(v)) if isinstance(v, (dict, list, tuple)) else str(v)[:19] if isinstance(v, pd.Timestamp) else v)
        if not len(d.columns): d = pd.DataFrame({"item": pd.Series(dtype=str)})
        d.to_sql(name, s.db, index=False, if_exists='replace')
    def json(s, name, o): t = s.dir / (name + '.part'); t.write_text(json.dumps(clean(o), ensure_ascii=False, allow_nan=False), encoding='utf-8'); t.replace(s.dir / name)
    def read(s, name): p = s.dir / name; return json.loads(p.read_text(encoding='utf-8')) if p.exists() else None

KEYS = {'step_time': 'batch_step_id', 'supplier_delay': 'purchase_order_id', 'lot_release': 'material_lot_id', 'breakdown': 'equipment_id', 'wear_breakdown': 'equipment_id', 'wear_breakdown_3d': 'equipment_id', 'demand': 'product_id', 'material_use': 'material_id', 'spare_parts': 'spare_part_id', 'utilities': 'utility_type', 'room_alarm': 'room_id', 'absence': 'department', 'deviations': 'one', 'monthly_cost': 'cost_element'}
def backtests(T, say=print):
    R = {}; S = []
    for t in T:
        a = time.time(); r, p, first = M.backtest_reject(t, {k: v[0] for k, v in R.items()}) if t['name'] == 'batch_reject' else M.backtest(t); s = M.score(t, r); s['picks'] = [x[0] for x in p]; R[t['name']] = (r, p, first); S.append(s); say(f"  {t['name']:<20} {s['gain']:6.1f}% better than the simple rule  {s['verdict']}  ({time.time() - a:.0f}s)")
    return R, S
def train(T, now, R, say=print):
    """The models used every morning. Method and trust are chosen on the last 120 days, then the model learns from everything known today. Its range comes from the errors of the back-test, its "I don't know" from what it has learned."""
    out = {}
    for t in T:
        if t['name'] == 'batch_reject': continue
        d = M.prepare(t); kind = t['kind']; hows = t.get('hows', ('linear', 'spline', 'boosting', 'forest')); tr = d[(d._known <= now) & d._y.notna()]; cut = now - 120 * DAY; a, v = tr[tr._known <= cut], tr[tr._t > cut]
        if len(a) < 50 or len(v) < 8 or (kind == 'yes/no' and (a._y.sum() < 5 or v._y.sum() < 2)): q = tr._t.quantile(.7); a, v = tr[tr._known <= q], tr[tr._t > q]
        num = [c for c in t['num'] if a[c].nunique() > 5 or (a[c].nunique() > 1 and 'spline' not in hows)] or t['num'][:1]; cols = num + t['cat']; best_s = min(t['simple'], key=lambda r: M.loss(kind, v._y.values, M.simple_rule(r, a, v)).mean()); fit = {h: M.model(kind, h, num, t['cat']).fit(a[cols], a._y) for h in hows}; pick = min(fit, key=lambda h: M.loss(kind, v._y.values, M.guess(fit[h], kind, v, cols)).mean()); pv = M.guess(fit[pick], kind, v, cols); sv = M.simple_rule(best_s, a, v); w = float(np.clip(M._blend(kind, v._y.values, pv, sv), 0, 1)); matter = U.matters(fit[pick], kind, v, cols, num)
        out[t['name']] = dict(model=M.model(kind, pick, num, t['cat']).fit(tr[cols], tr._y), cols=cols, pick=pick, weight=w, simple=best_s, ranges=U.Ranges(pd.concat([U.errors(R[t['name']][2], t['by']), U.errors(R[t['name']][0], t['by'])], ignore_index=True)) if kind == 'number' else None, known=U.Known(tr, matter, t['cat']), matter=matter, recent=tr[tr._t > now - 400 * DAY][['_t', '_y', *dict.fromkeys(c for r in t['simple'] if isinstance(r, list) for c in r)]], spread={c: np.nanquantile(tr[c].astype(float), np.linspace(0, 1, 11)).tolist() for c in num if tr[c].notna().any()}, learned_from=len(tr))
    return dict(version=VERSION, sklearn=sklearn.__version__, numpy=np.__version__, python=sys.version_info[:2], trained=str(now), models=out)
def open_items(T, B, now, verdict):
    """Predictions for everything that is still open this morning. Items unlike anything learned get a reason instead of a number."""
    out = []; keep = {}; odd = {}; unsure = []
    for t in T:
        n = t['name']; d = M.prepare(t); z = d[d._y.isna() & (d._t <= now) & (d._t > now - 45 * DAY)].copy(); k = KEYS.get(n, 'batch_id'); z['_item'] = z[k].astype(str).values if k in z else t['d'].loc[z.index, k].astype(str)
        if not len(z): continue
        z = z.sort_values('_t').drop_duplicates('_item', keep='last')
        if n in ('breakdown', 'wear_breakdown', 'wear_breakdown_3d', 'demand', 'material_use', 'spare_parts', 'room_alarm', 'utilities', 'absence', 'monthly_cost', 'deviations'): z = z[z._t >= z._t.max() - 1 * DAY]
        if n == 'batch_reject':
            a, b = keep.get('dissolution_late'), keep.get('content_uniformity')
            if a is None or b is None: continue
            z = z[z._item.isin(a.index)]; p = M.through_tests(z.assign(batch_id=z._item), a, b).values; s = np.full(len(z), t['d'].lab_fail.mean()); lo = hi = [None] * len(z); z['why'] = [odd.get(('dissolution_late', i)) or odd.get(('content_uniformity', i)) for i in z._item]
        else:
            m = B['models'].get(n)
            if m is None: continue
            s = M.simple_rule(m['simple'], m['recent'], z) if not isinstance(m['simple'], str) else z[m['simple']].astype(float).fillna(m['recent']._y.mean()).values; p = m['weight'] * M.guess(m['model'], t['kind'], z, m['cols']) + (1 - m['weight']) * s; z['model'] = p; z['why'] = m['known'].why(z); odd.update({(n, i): w for i, w in zip(z._item, z.why)}); down, up = m['ranges'].at(now, U.key(z, t['by'])) if m['ranges'] is not None else (np.zeros(len(z)), np.zeros(len(z))); z['band'] = (up - down) / 2
            if n in ('dissolution_late', 'content_uniformity'): keep[n] = z.set_index('_item')[['model', 'band']]
            if t.get('relative'): f = z['_scale'].fillna(0).values / 100; p, s, down, up = p * f, s * f, down * f, up * f
            lo, hi = (np.minimum(p + down, p), np.maximum(p + up, p)) if t['kind'] == 'number' else ([None] * len(z), [None] * len(z))
            if t['kind'] == 'number' and n not in ('supplier_delay',): lo = np.maximum(lo, 0)
        for i, (_, r) in enumerate(z.iterrows()):
            if r.why is not None: unsure.append(dict(task=n, plain=t['plain'], item=r._item, product=r.get('product_id'), for_time=str(r._t)[:16], input=r.why[0], reason=r.why[1])); continue
            out.append(dict(task=n, plain=t['plain'], item=r._item, product=r.get('product_id'), for_time=str(r._t)[:16], prediction=float(p[i]), simple=float(s[i]), low=lo[i], high=hi[i], unit={'% of usual use': 'units', '% of budget': 'INR'}.get(t['unit'], t['unit']) if t.get('relative') else t['unit'], kind=t['kind'], verdict=verdict.get(n, '')))
    return out, unsure
def actuals(T):
    """What really happened, for every past prediction."""
    out = {}
    for t in T:
        k = KEYS.get(t['name'], 'batch_id'); d = t['d']; z = d[d._y.notna()]
        for a, b, y in zip(z[k].astype(str), z._t, z._y): out[(t['name'], a, str(b)[:16])] = float(y)
    return out
def log(S, live, T, R, now):
    c = S.db; a = actuals(T)
    if R:
        c.execute("DELETE FROM predictions WHERE source='back-test'")
        for t in T:
            k = KEYS.get(t['name'], 'batch_id'); r = R[t['name']][0]; r = r[r._t > now - 180 * DAY]; f = (r['_scale'] / 100).values if t.get('relative') else np.ones(len(r)); items = t['d'].loc[r.index, k].astype(str) if k in t['d'] else r[k].astype(str); lohi = [(None, None)] * len(r) if t['kind'] == 'yes/no' else [(a * g, b * g) for a, b, g in zip(r.lo, r.hi, f)]
            c.executemany("INSERT OR IGNORE INTO predictions VALUES(?,?,?,?,?,?,?,?,'back-test',?)", [(t['name'], i, str(x)[:16], str(x)[:16], float(m * g), float(s * g), q[0], q[1], float(y * g)) for i, x, m, s, g, q, y in zip(items, r._t, r.model, r.simple, f, lohi, r._y)])
    c.executemany("INSERT INTO predictions VALUES(?,?,?,?,?,?,?,?,'live',NULL) ON CONFLICT(task,item,for_time) DO NOTHING", [(x['task'], x['item'], str(now)[:16], x['for_time'], x['prediction'], x['simple'], x['low'], x['high']) for x in live])      # the first prediction counts: it is never rewritten after the fact
    todo = c.execute('SELECT task,item,for_time FROM predictions WHERE actual IS NULL').fetchall(); c.executemany('UPDATE predictions SET actual=? WHERE task=? AND item=? AND for_time=?', [(a[k], *k) for k in map(tuple, todo) if k in a]); c.commit()
def monitor(S, T, B, scores, now):
    """Is each model still as good as when it was tested? A warning needs a grown error. Changed inputs alone are only noted, because a model can cope with them."""
    d = pd.read_sql('SELECT * FROM predictions WHERE actual IS NOT NULL', S.db); d['_t'] = pd.to_datetime(d.for_time); d['_known'] = d._t; d['_y'], d['model'] = d.actual, d.prediction; out = []
    for t in T:
        q = d[d.task == t['name']]; z = q[q._t > now - 60 * DAY]; s = scores.get(t['name'], {}); r = dict(task=t['name'], plain=t['plain'], checked=len(z), live=int((z.source == 'live').sum()), verdict=s.get('verdict'))
        if len(z) >= 15: a = M.loss(t['kind'], z.actual, z.prediction).mean(); b = M.loss(t['kind'], z.actual, z.simple).mean(); r['gain_60d'] = float(100 * (1 - a / b)) if b else None
        w = U.worse(t['kind'], q, now); r['error_change_pct'] = None if w is None else 100 * (w['ratio'] - 1); m = B['models'].get(t['name']); moved = []
        if m:
            f = M.prepare(t); f = f[f._t > now - 60 * DAY]
            for c, q in m['spread'].items():
                x = f[c].astype(float).dropna()
                if len(x) < 40 or c not in m['matter']: continue
                e = np.unique(q)
                if len(e) < 4: continue
                h = np.histogram(np.clip(x, e[0], e[-1]), e)[0] / len(x) + 1e-3; w2 = np.array([(np.asarray(q)[:-1] >= u).sum() - (np.asarray(q)[:-1] >= v).sum() for u, v in zip(e[:-1], e[1:])]) / 10 + 1e-3; psi = float(((h - w2) * np.log(h / w2)).sum())
                if psi > .25 + 2.5 * (len(e) - 2) * (1 / len(x)): moved.append((c, round(psi, 2)))
        r['inputs_moved'] = [c for c, _ in sorted(moved, key=lambda v: -v[1])[:4]]; r['state'] = 'OK' if w is None or not w['grown'] else f"WATCH: its error grew by {100 * (w['ratio'] - 1):.0f}%" + (', and its inputs have changed' if moved else ''); out.append(r)
    return out
def today(P, S, T, B, scores, full, say):
    import prescribe as Z, advise as V, watch as W
    verdict = {k: v['verdict'] for k, v in scores.items()}; live, unsure = open_items(T, B, P.now, verdict); fc = {r['item']: dict(per_day=r['prediction'] / 28, error=min(.6, (r['high'] - r['prediction']) / 1.645 / max(1e-9, r['prediction']))) for r in live if r['task'] == 'material_use' and r['prediction'] > 0}; st = Z.stock(P, fc); names = P('equipment').set_index('equipment_id').equipment_name; by = {(r['task'], r['item']): r for r in live}; mach = [dict(machine=r['item'], name=names.get(r['item'], ''), risk_7d=100 * r['prediction'], usual_7d=100 * r['simple'], risk_3d=100 * by[('wear_breakdown_3d', r['item'])]['prediction'] if ('wear_breakdown_3d', r['item']) in by else None) for r in live if r['task'] == 'wear_breakdown']; md = P.machine_days(); md = md.sort_values('t').drop_duplicates('equipment_id', keep='last').set_index('equipment_id')
    for r in mach: q = md.loc[r['machine']]; r.update(vibration=float(q.vib_last48) if pd.notna(q.vib_last48) else None, best_level=float(q.vib_low) if pd.notna(q.vib_low) else None, days_since_service=float(q.days_since_service) if pd.notna(q.days_since_service) else None)
    b = P.batch_table().set_index('batch_id'); lab = []; packed = U.in_packing(P)
    for r in Z.lab_queue(live): q = b.loc[r['item']]; ds, av = by.get(('dissolution_late', r['item'])), by.get(('content_uniformity', r['item'])); lab.append(dict(batch=r['item'], product=q.product_id, supplier=q.api_supplier, d90=q.api_d90_micron, power=q.end_point_power, fail_pct=100 * r['prediction'], usual_pct=100 * r['simple'], packed=r['item'] in packed, dissolution=ds and ds['prediction'], dissolution_low=ds and ds['low'], uniformity=av and av['prediction']))
    C = U.costs(P, next((c['main']['effect'] for c in full['causal'] if c['name'].startswith('Planned service')), None)); al = U.alarms(P, live, C, {r['machine']: r['days_since_service'] for r in mach if r['days_since_service'] is not None}, packed)
    return dict(alarms=al, unsure=unsure, advice=V.advice(P, Z.Dissolution(P)), changes=W.changes(P), costs={k: v for k, v in C.items() if k != 'machine'}, data_until=str(P.now)[:16], label=LABEL, lab=lab, machines=sorted(mach, key=lambda r: -r['risk_7d']), stock=st, forecasts=[r for r in live if r['task'] in ('demand', 'material_use', 'utilities', 'spare_parts', 'monthly_cost', 'supplier_delay', 'lead_time') and r['verdict'] != 'NO BETTER THAN A SIMPLE RULE'], live=live)
def workbook(S, t):
    """A short Excel list for people who do not open databases."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    w = Workbook(); w.remove(w.active)
    def sheet(name, head, rows):
        s = w.create_sheet(name); s.append([LABEL]); s['A1'].font = Font(name='Arial', italic=True, color='8A4B00'); s.append([f"Data up to {t['data_until']}"]); s.append([]); s.append(head)
        for c in s[4]: c.font = Font(name='Arial', bold=True, color='FFFFFF'); c.fill = PatternFill('solid', fgColor='1F4E5F'); c.alignment = Alignment(wrap_text=True, vertical='top')
        for r in rows: s.append([round(v, 1) if isinstance(v, float) else v for v in r])
        for i, h in enumerate(head): s.column_dimensions[chr(65 + i)].width = max(12, min(44, max([len(str(h)) * .7] + [len(str(r[i])) for r in rows[:60]]) + 2))
        s.freeze_panes = 'A5'
    sheet('Machines', ['Machine', 'Name', 'Chance of a wear breakdown in 7 days, %', 'In 3 days, %', 'Usual chance, %', 'Vibration now, mm/s', 'Its best level, mm/s', 'Days since service'], [[r['machine'], r['name'], r['risk_7d'], r['risk_3d'], r['usual_7d'], r['vibration'], r['best_level'], r['days_since_service']] for r in t['machines']]); sheet('Laboratory queue', ['Batch', 'Product', 'API supplier', 'Particle size D90, micron', 'End-point power, kW', 'Chance of failing, %', 'Expected dissolution, %', 'Lowest likely, %', 'Expected uniformity, AV'], [[r[k] for k in ('batch', 'product', 'supplier', 'd90', 'power', 'fail_pct', 'dissolution', 'dissolution_low', 'uniformity')] for r in t['lab']]); sheet('Materials', ['Material', 'Name', 'What to do', 'Usable stock', 'Unit', 'On order', 'Use per day', 'Days left', 'Chance of running out before a new order arrives, %', 'Order now', 'Supplier'], [[r[k] for k in ('material', 'name', 'action', 'usable', 'unit', 'on_order', 'use_per_day', 'days_left', 'risk_pct', 'order_now', 'supplier')] for r in t['stock']]); p = S.dir / 'actions_today.part.xlsx'; w.save(p); p.replace(S.dir / 'actions_today.xlsx')
def full(P, S, say=print):
    import explore as X, diagnose as D, causal as C, prescribe as Z
    T = M.tasks(P); say('Testing every model on months it has not seen'); R, sc = backtests(T, say); scores = {s['name']: s for s in sc}; B = train(T, P.now, R, say); f = S.dir / 'models.part'; f.write_bytes(pickle.dumps(B)); f.replace(S.dir / 'models.pkl'); say('Exploring and describing'); tabs, cols = X.profile(P); mo = X.monthly(P); W, curves, _ = X.weibull(P); lk, cor = X.links(P); ch, cap, pch = X.control(P); gr, pts = X.groups(P); te = X.tests(P); tr = X.trends(P, mo)
    use = [s['name'] for s in sc if s['verdict'] == 'USE' and s['name'] not in ('breakdown', 'batch_reject')]; say('Finding causes'); dr = D.drivers(P, T, R, use); fb = D.failed_batches(P); ca = C.run(P); say('Working out actions'); ds = Z.Dissolution(P); raw = Z.raw_material(P, ds); pw = Z.power_stop(P, ds); mt = Z.maintenance(P, R['wear_breakdown'][0], next(c for c in ca if c['name'].startswith('Planned service'))['main']); co = Z.changeovers(P); it = Z.service_interval(P, W, mt['hour_value'])
    res = dict(label=LABEL, data_until=str(P.now)[:16], made_at=str(dt.datetime.now())[:16], tables=rec(tabs), monthly=rec(mo), pareto=X.pareto(P), oee=X.oee(P), tests=rec(te), links=rec(lk.head(40)), links_real=int(lk.real.sum()), links_all=len(lk), control=rec(ch), capability=rec(cap), reject_chart=rec(pch), lifetimes=rec(W), life_curves=curves, trends=rec(tr), variance=X.variance(P), seasons=X.seasons(P), groups=gr, scores=[{k: v for k, v in s.items()} for s in sc], drivers=dr, failed=fb, hours=D.hours(P), breakdowns=D.breakdown_causes(P), money=D.money(P), unusual=D.unusual(P), wear_periods=D.wear_periods(P), unusual_days=D.unusual_days(P), causal=ca, raw_material=raw, power=pw, maintenance=mt, intervals=it, changeovers=co, actions=Z.worth(raw, pw, mt, co), alarm_test=U.alarm_test(P, R, U.costs(P, next(c for c in ca if c['name'].startswith('Planned service'))['main']['effect'])))
    S.json('results.json', res)
    for n, d in (('column_profile', cols), ('table_profile', tabs), ('monthly_figures', mo), ('statistical_tests', te), ('links_between_measurements', lk), ('control_charts', ch), ('capability', cap), ('machine_lifetimes', W), ('trends', tr), ('model_scores', [{k: v for k, v in s.items() if k not in ('calibration', 'picks')} for s in sc]), ('drivers', [dict(task=k, **v) for k, q in dr.items() for v in q['drivers']]), ('failed_batches', fb), ('batch_groups', pts), ('causal_answers', [dict(name=c['name'], question=c['question'], answer=c['answer'], effect=c['main']['effect'], low=c['main']['low'], high=c['main']['high'], unit=c['main']['unit'], checks_passed=sum(k['passed'] for k in c['checks']), checks=len(c['checks'])) for c in ca]), ('causal_checks', [dict(name=c['name'], **k) for c in ca for k in c['checks']]), ('actions', res['actions']), ('service_intervals', it), ('alarm_test', res['alarm_test'])): S.table(n, d)
    S.db.commit(); return T, R, B, scores, res
def main():
    a = argparse.ArgumentParser(); a.add_argument('what', choices=['setup', 'daily', 'full']); a.add_argument('--home', default=str(data.HOME)); a.add_argument('--dataset'); q = a.parse_args(); home = Path(q.home); t0 = time.time(); kind = q.what
    if kind == 'setup':
        f = glob.glob(str(Path(q.dataset or home / 'dataset') / '02 Data CSV' / '*' / 'sensor_readings_hourly.csv'))
        if not f: print('Cannot find sensor_readings_hourly.csv in the dataset folder.'); return 2
        print(f'Sensor history kept: {data.history(home, f[0]):,} machine hours'); return 0
    S = Store(home); start = str(dt.datetime.now())[:19]; now = ''
    try:
        if kind == 'daily':
            c = sqlite3.connect(home / '5_master' / 'master.db'); stamp = str(c.execute('SELECT MAX(load_id) FROM _load_log WHERE rows_new + rows_changed + rows_removed > 0').fetchone()[0]); c.close(); mark = S.dir / 'last_load.txt'
            if mark.exists() and mark.read_text() == stamp and (S.dir / 'today.json').exists(): print('Analysis: nothing new in the master database.'); return 0
        else: stamp = None
        P = data.Plant(home); now = str(P.now)[:16]; B = None; why = ''
        if kind == 'daily':
            try: B = pickle.loads((S.dir / 'models.pkl').read_bytes())
            except Exception: B = None
            old = S.read('results.json')
            if B is None or old is None: why = 'no saved models'
            elif (B.get('version'), B.get('sklearn'), tuple(B.get('python', ()))) != (VERSION, sklearn.__version__, tuple(sys.version_info[:2])): why = 'the programs were updated'
            elif P.now - pd.Timestamp(B['trained']) >= 7 * DAY: why = 'a week has passed'
            elif P.now < pd.Timestamp(B['trained']): why = 'the data is older than the models'
            if why: print(f'Learning again: {why}'); kind = 'full'
        if kind == 'full': T, R, B, scores, res = full(P, S)
        else: T = M.tasks(P); R = None; res = old; scores = {s['name']: s for s in res['scores']}
        t = today(P, S, T, B, scores, res, print); log(S, t['live'], T, R, P.now); mon = monitor(S, T, B, scores, P.now); t['monitor'] = mon; t['trained'] = B['trained'][:16]; S.json('today.json', t); S.table('open_predictions', [{k: v for k, v in r.items()} for r in t['live']]); S.table('model_health', mon); S.table('materials_today', t['stock']); S.table('machines_today', t['machines']); S.table('laboratory_queue', t['lab']); S.table('alarms_today', t['alarms'] or [dict(kind=None, item=None)][:0]); S.table('no_forecast', t['unsure'] or []); S.table('batch_advice', t['advice']); S.table('changes_seen', t['changes']); S.db.commit(); workbook(S, t)
        try: import report; report.build(home)
        except Exception as e: print(f'The report page was not updated: {e}', file=sys.stderr)
        if stamp: mark.write_text(stamp)
        S.db.execute('INSERT INTO runs VALUES(?,?,?,?,?,?)', (start, kind, now, 'OK', why, time.time() - t0)); S.db.commit(); top = t['machines'][0] if t['machines'] else None; print(f"Analysis OK ({kind}): {len(t['live'])} predictions for data up to {now}." + (f" Highest machine risk: {top['machine']} {top['risk_7d']:.0f}% in 7 days." if top else '') + f" {sum(m['state'].startswith('WATCH') for m in mon)} models to watch. {time.time() - t0:.0f}s"); return 0
    except Exception as e:
        S.db.rollback(); S.db.execute('INSERT INTO runs VALUES(?,?,?,?,?,?)', (start, kind, now, 'FAILED', f'{type(e).__name__}: {e}'[:400], time.time() - t0)); S.db.commit(); print(f'Analysis FAILED: {type(e).__name__}: {e}. The master database is not affected.', file=sys.stderr)
        if os.environ.get('ML_DEBUG'): raise
        return 1
if __name__ == '__main__': sys.exit(main())
