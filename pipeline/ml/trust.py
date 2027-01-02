"""How far a forecast can be trusted: its range, when it has to say "I don't know", which alarms are worth their money, and whether its error has grown."""
import json
from pathlib import Path
import numpy as np, pandas as pd
from sklearn.neighbors import NearestNeighbors
import predict as M
DAY = pd.Timedelta(days=1)

# ---------------------------------------------------------------- ranges
def reach(x, w, q):
    """The value that covers the share q of past errors, with one more error still to come. That extra one is what keeps small samples honest."""
    o = np.argsort(x); i = np.searchsorted(np.cumsum(w[o]) / (w.sum() + 1), q); return x[o][min(i, len(x) - 1)]
class Ranges:
    """90% range from the errors a forecast really made in the last year (conformal prediction). Recent errors count more, each side has its own width, and a restless item gets a wider range than a calm one."""
    def __init__(s, cal, half=90, window=400, enough=15): s.e, s.k, s.t, s.known = cal.e.values, cal.key.values, cal._t.values, cal._known.values; s.half, s.window, s.enough = half, window, enough
    def at(s, day, keys, miss=.10):
        day = np.datetime64(day); ok = (s.known <= day) & (s.t < day) & (s.t > day - np.timedelta64(s.window, 'D')); x = s.e[ok]
        if len(x) < 20: return np.full(len(keys), np.nan), np.full(len(keys), np.nan)
        w = .5 ** ((day - s.t[ok]) / np.timedelta64(1, 'D') / s.half); m = max(np.abs(x).mean(), 1e-12); g = pd.Series(np.abs(x)).groupby(s.k[ok]).agg(['sum', 'size']); size = (g['sum'] + s.enough * m) / (g['size'] + s.enough); u = x / pd.Series(s.k[ok]).map(size).values; z = pd.Series(keys).map(size).fillna(m).values
        return -reach(-u, w, 1 - miss / 2) * z, reach(u, w, 1 - miss / 2) * z
def key(d, by): return d[by].astype(str).agg('|'.join, axis=1).values
def errors(d, by): return pd.DataFrame(dict(e=(d._y - d.model).values, key=key(d, by), _t=d._t.values, _known=d._known.values))
def add_ranges(r, first, by):
    """Ranges for the back-test: every one uses only errors that were already known on that day."""
    s = Ranges(pd.concat([errors(first, by), errors(r, by)], ignore_index=True)); k = key(r, by); day = r._t.dt.normalize().values; lo, hi = np.full(len(r), np.nan), np.full(len(r), np.nan)
    for d in np.unique(day): i = np.flatnonzero(day == d); lo[i], hi[i] = s.at(d, k[i])
    ok = np.isfinite(lo); lo, hi = np.where(ok, lo, -r.band.values), np.where(ok, hi, r.band.values); r['lo'], r['hi'], r['band'] = r.model + lo, r.model + hi, (hi - lo) / 2; return r

# ---------------------------------------------------------------- "I don't know"
CLOCK = {'month', 'wd', 'weekday', 'hour', 'workdays'}
def matters(m, kind, v, cols, num, seed=0):
    """Inputs this forecast really uses: scrambling one of them must make the error at least 1% larger."""
    v = v.sample(min(len(v), 600), random_state=seed); g = np.random.default_rng(seed); base = M.loss(kind, v._y.values, M.guess(m, kind, v, cols)).mean(); out = []
    for c in num: z = v.copy(); z[c] = g.permutation(z[c].values); out += [c] if M.loss(kind, v._y.values, M.guess(m, kind, z, cols)).mean() > 1.01 * base else []
    return out
class Known:
    """What a model has seen. An item unlike all of it gets no forecast, because a number would only look like knowledge."""
    def __init__(s, tr, num, cat, near=5, seed=0):
        s.cat = {c: set(q.index[q >= 5]) for c in cat for q in [tr[c].value_counts()]}; s.num = [c for c in num if c not in CLOCK and tr[c].notna().sum() >= 50 and tr[c].nunique() > 5]; X = tr[s.num].astype(float); s.mid = X.median(); s.size = ((X.quantile(.95) - X.quantile(.05)) / 3.29).replace(0, np.nan).fillna(X.std()).replace(0, 1); s.lo, s.hi = X.quantile(.001), X.quantile(.999); s.near = near
        if s.num: Z = s._z(tr); Z = Z[np.random.default_rng(seed).permutation(len(Z))[:4000]]; s.nn = NearestNeighbors(n_neighbors=near + 1).fit(Z); s.cut = max(1.3 * np.quantile(s.nn.kneighbors(Z)[0][:, 1:].mean(1), .999), .75 * np.sqrt(len(s.num)))
    def _z(s, d): return ((d[s.num].astype(float) - s.mid) / s.size).fillna(0).values
    def why(s, d):
        """One reason per row, or None when the item looks like something it learned from."""
        out = [None] * len(d); say = lambda i, t: out.__setitem__(i, out[i] or t)
        for c, seen in s.cat.items():
            for i in np.flatnonzero(~d[c].isin(seen).values): say(i, (c, f'{d[c].iloc[i]} was seen fewer than 5 times'))
        for c in s.num:
            x = d[c].astype(float).values; room = .5 * (s.hi[c] - s.lo[c])
            for i in np.flatnonzero((x > s.hi[c] + room) | (x < s.lo[c] - room)): say(i, (c, f'{x[i]:.4g} is far outside what it learned from ({s.lo[c]:.4g} to {s.hi[c]:.4g})'))
        if s.num and len(d):
            Z = s._z(d); far = s.nn.kneighbors(Z, n_neighbors=s.near)[0].mean(1)
            for i in np.flatnonzero(far > s.cut): c = s.num[int(np.argmax(np.abs(Z[i])))]; say(i, (c, 'this mix of values was never seen together'))
        return out

# ---------------------------------------------------------------- alarms worth their money
KEEP = dict(check_a_batch_inr=None, loss_if_a_bad_batch_is_packed_inr=None, packing_hour_inr=None, service_avoids_share=None, risk_above_usual=1.2, smallest_risk=.05)
def costs(P, effect=None):
    """What a check and a miss cost, from the plant's own books. A number in settings/ml_money.json goes first; null means: work it out."""
    f = P.home / 'settings' / 'ml_money.json'; own = json.loads(f.read_text(encoding='utf-8')) if f.exists() else {}; own = {k: own.get(k, v) for k, v in KEEP.items()}; import prescribe as Z
    year = P.now - 365 * DAY; b = P('batches'); b = b[b.manufactured_date >= year]; c = P('material_consumption'); kind = P('materials').set_index('material_id').material_type; pack = float(c[c.batch_id.isin(b.batch_id) & (c.material_id.map(kind) == 'PACKAGING')].groupby('batch_id').cost_inr.sum().mean())
    q = P('monthly_costs'); q = q[(q.cost_element == 'QUALITY AND LABORATORY') & (q.month_start >= year) & (q.month_start < P.now.replace(day=1).normalize())]; lab = float(q.actual_inr.sum() / max(1, b.manufactured_date.between(q.month_start.min(), P.now.replace(day=1).normalize()).sum())); m = Z.batch_money(P); s = P('batch_steps'); s = s[(s.process_stage == 'PACKAGING') & (s.started_at >= year)]; hours = float(s[s.is_rework == 0].run_hours.mean()); hour = float(((m.high - m.low) / m.tablets * m.batches).sum() / m.batches.sum() * P('packaging_operations').query('started_at >= @year').packed_tablets.sum() / s.run_hours.sum())
    o = P('maintenance_orders'); o = o[(o.status == 'CLOSED') & (o.order_type == 'PREVENTIVE') & (o.created_at >= year)].groupby('equipment_id'); w = P.failures(); w = w[(w.cause_category == 'WEAR') & (w.created_at >= year)].groupby('equipment_id'); mc = pd.DataFrame(dict(service=o.total_cost_inr.mean(), service_h=o.duration_hours.mean(), breakdown=w.total_cost_inr.mean(), breakdown_h=w.production_hours_lost.mean())); mc = mc.fillna(mc.median())
    return dict(check=own['check_a_batch_inr'] or lab, packed=own['loss_if_a_bad_batch_is_packed_inr'] or pack, hour=own['packing_hour_inr'] or hour, pack_hours=hours, avoids=own['service_avoids_share'] or (min(.95, max(.05, -effect / 100)) if effect else .4), above=own['risk_above_usual'], smallest=own['smallest_risk'], machine=mc.to_dict('index'), own=[k for k, v in own.items() if v != KEEP[k]])
def early(P, items, days_since):
    """How much of the paid service life would be thrown away by a service today: 1 just after a service, 0 when it is due."""
    every = P('equipment').set_index('equipment_id').pm_interval_days; return np.clip(1 - np.asarray(days_since, float) / every.reindex(items).values.astype(float), 0, 1)
def batch_levels(C): return C['check'] / C['packed'], C['check'] / (C['packed'] + C['pack_hours'] * C['hour'])
def machine_levels(C, items, life):
    m = pd.DataFrame(C['machine']).T.reindex(items).astype(float); m = m.fillna(m.median()); L = np.asarray(life, float); return L * m.service.values / (C['avoids'] * m.breakdown.values), L * (m.service.values + m.service_h.values * C['hour']) / (C['avoids'] * (m.breakdown.values + m.breakdown_h.values * C['hour']))
def in_packing(P):
    """Batches that are packed or being packed. A test can no longer save their packing cost."""
    s = P('batch_steps')
    return set(s[(s.process_stage == 'PACKAGING') & s.started_at.notna()].batch_id)
def alarms(P, live, C, days_since, packed=()):
    """Today's alarms. Each one says what it costs to act, what is at stake and whether acting pays."""
    out = []; a, b = batch_levels(C)
    for r in live:
        if r['verdict'] != 'USE': continue
        p = r['prediction']
        if r['task'] == 'batch_reject' and r['item'] not in packed and p >= min(a, b):
            loss = C['packed'] + (0 if p >= a else C['pack_hours'] * C['hour']); out.append(dict(kind='BATCH', item=r['item'], risk_pct=100 * p, act_from_pct=100 * (a if p >= a else b), action='Test before packing' if p >= a else 'Test first if the packing line is full', cost_inr=C['check'], at_stake_inr=loss, worth_inr=p * loss - C['check'], usual_pct=100 * r['simple']))
    q = [r for r in live if r['task'] == 'wear_breakdown' and r['verdict'] == 'USE' and r['item'] in C['machine']]
    if q:
        it = [r['item'] for r in q]; life = early(P, it, [days_since.get(i, np.nan) for i in it]); life = np.where(np.isfinite(life), life, 1.0); la, lb = machine_levels(C, it, life)
        for r, x, y, e in zip(q, la, lb, life):
            p = r['prediction']; m = C['machine'][r['item']]
            if p < max(x, C['smallest']) or p < C['above'] * r['simple']: continue
            full = p >= y; loss = C['avoids'] * (m['breakdown'] + full * m['breakdown_h'] * C['hour']); cost = e * (m['service'] + full * m['service_h'] * C['hour']); out.append(dict(kind='MACHINE', item=r['item'], risk_pct=100 * p, act_from_pct=100 * max(x, C['smallest']), action='Do the service that is due' if e <= 0 else 'Bring the service forward' if full else 'Bring the service forward, in idle time', cost_inr=cost, at_stake_inr=loss, worth_inr=p * loss - cost, usual_pct=100 * r['simple']))
    return sorted(out, key=lambda r: -r['worth_inr'])
def alarm_test(P, R, C):
    """The same rule on 2026 months the models had not seen, next to the old habit of looking at the riskiest 10%."""
    r = R['batch_reject'][0]; y, p = r._y.values, r.model.values; top = np.zeros(len(p), bool); top[np.argsort(-p)[:max(1, len(p) // 10)]] = True; a, b = batch_levels(C); out = []
    def batch(name, f, L): out.append(dict(kind='BATCH', rule=name, alarms=int(f.sum()), right=int(y[f].sum()), missed=int(y[~f].sum()), net_inr=float(y[f].sum() * L - f.sum() * C['check'])))
    batch('Riskiest 10%, cash only', top, C['packed']); batch('Money rule, cash only', p >= a, C['packed']); L = C['packed'] + C['pack_hours'] * C['hour']; batch('Riskiest 10%, packing line full', top, L); batch('Money rule, packing line full', p >= min(a, b), L)
    r = R['wear_breakdown'][0][['equipment_id', '_t', 'model', 'simple']].merge(P.machine_days()[['equipment_id', 't', 'days_since_service']], left_on=['equipment_id', '_t'], right_on=['equipment_id', 't'], how='left'); life = early(P, r.equipment_id, r.days_since_service); life = np.where(np.isfinite(life), life, 1.0); x, z = machine_levels(C, r.equipment_id, life); f = P.failures(); f = f[f.cause_category == 'WEAR']; T = {k: np.sort(g.created_at.values) for k, g in f.groupby('equipment_id')}
    def ahead(e, t): a = T.get(e, np.array([], 'datetime64[ns]')); t = np.datetime64(t); return np.searchsorted(a, t + np.timedelta64(7, 'D')) > np.searchsorted(a, t)
    def machine(name, on, full):
        n = hit = 0; net = 0.0; last = {}
        for e, t, lf in sorted(zip(r.equipment_id[on], r._t[on], life[on]), key=lambda q: (q[0], q[1])):
            if e not in C['machine'] or (t - last.get(e, pd.Timestamp('2000'))).days < 14: continue
            last[e] = t; m = C['machine'][e]; h = ahead(e, t); n += 1; hit += h; net += h * C['avoids'] * (m['breakdown'] + full * m['breakdown_h'] * C['hour']) - lf * (m['service'] + full * m['service_h'] * C['hour'])
        out.append(dict(kind='MACHINE', rule=name, alarms=n, right=int(hit), missed=None, net_inr=float(net)))
    p, s = r.model.values, r.simple.values; high = p >= np.quantile(p, .9)
    for full, tag, lev in ((0, 'service in idle time', x), (1, 'service costs output', z)): machine(f'Riskiest 10%, {tag}', high, full); machine(f'Money rule, {tag}', (p >= np.maximum(lev, C['smallest'])) & (p >= C['above'] * s), full)
    return out

# ---------------------------------------------------------------- has the error grown?
def worse(kind, d, now, days=60, grow=1.15, level=.005, reps=2000, seed=0):
    """Compares the last 60 days with the time before. Whole weeks are redrawn, because days next to each other are alike. Returns None when there is too little to say."""
    d = d[d._known <= now]; new = (d._t > now - days * DAY).values
    if new.sum() < 15 or (~new).sum() < 30: return None
    l = M.loss(kind, d._y.values.astype(float), d.model.values.astype(float)); wk = d._t.dt.to_period('W').astype(str).values; g = np.random.default_rng(seed)
    def draw(m): u, i = np.unique(wk[m], return_inverse=True); a, n = np.bincount(i, l[m]), np.bincount(i); J = g.integers(0, len(u), (reps, len(u))); return a[J].sum(1) / n[J].sum(1)
    ratio = float(l[new].mean() / max(l[~new].mean(), 1e-12)); chance = float((draw(new) <= draw(~new)).mean()); return dict(ratio=ratio, chance=chance, grown=bool(ratio >= grow and chance <= level))
