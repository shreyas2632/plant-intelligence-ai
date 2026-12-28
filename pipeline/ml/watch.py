"""Finds what has changed in the plant without being told where to look. Every measurement of every machine and supplier is compared with its own past, week by week.

A change is reported only when three things agree: it is too large for chance, it is large enough to matter, and the neighbours of the same kind did not change in the same way (then it is the season, not the machine).
The same finder is used for the plant and for the blind challenge (ml/lab/challenge.py), where the faults are hidden from it."""
import numpy as np, pandas as pd
FIRST = 40; PEER = 3.0; DAY = pd.Timedelta(days=1); SHORT, MID, LONG = (3, 4, 6, 8, 13, 26), (4, 6, 8, 13, 26), (8, 13, 26)
# measurement: (plain name, smallest change that matters, as a share of the usual level or an amount, which side is worse, weeks to compare, how many times larger than chance)
# The last number was set on 36 practice plants, so that a whole plant gives about one false alarm a year. The practice plants are not used again.
KINDS = {'level': ('Vibration right after a service', .08, 'share', 1, (6, 8, 13, 26), 8.0), 'vibration': ('Average vibration', .12, 'share', 1, (13, 26), 12.0), 'power': ('Power draw while running', .03, 'share', 1, MID, 6.0), 'breakdowns': ('Breakdowns a week', .25, 'plain', 1, LONG, 4.2), 'repair': ('Time for a repair', .3, 'plain', 1, LONG, 3.8), 'moisture': ('Moisture after drying', .06, 'plain', 1, SHORT, 3.7), 'end_power': ('End-point power of granulation', .6, 'plain', 1, SHORT, 4.8), 'blend': ('Uneven blending', .2, 'plain', 1, SHORT, 4.8), 'weight': ('Uneven tablet weight', .1, 'plain', 1, SHORT, 5.8), 'hardness': ('Tablet hardness', .02, 'plain', 0, SHORT, 3.7), 'pack_reject': ('Tablets rejected in packing', .12, 'plain', 1, SHORT, 4.0), 'coat': ('Coating weight', .1, 'plain', 0, MID, 5.2),
         'd90': ('Particle size of raw material', 5.0, 'plain', 1, SHORT, 4.0), 'potency': ('Potency of raw material', .25, 'plain', -1, SHORT, 3.8), 'late': ('Days late on delivery', 3.0, 'plain', 1, MID, 5.3), 'lab': ('Dissolution, all products', .8, 'plain', -1, MID, 5.0), 'dissolution': ('Dissolution', .8, 'plain', -1, MID, 10.0), 'uniformity': ('Content uniformity', .5, 'plain', 1, MID, 4.8), 'assay': ('Assay', .25, 'plain', 0, MID, 5.0)}
def weeks(d):
    """One mean value for each measurement, item and week. Vibration goes up and down with every service, so its level right after a service is followed as well: a worn part changes the first, a drifting sensor the second."""
    d = d.dropna(subset=['value']); w = d.t.dt.to_period('W-SUN').dt.start_time; q = d.assign(w=w, value=np.where(d.metric == 'repair', np.log(d.value.clip(lower=.1)), d.value)).groupby(['metric', 'item', 'w']).value.mean().reset_index(); v = q[q.metric == 'vibration'].sort_values('w'); v = v.assign(metric='level', value=v.groupby('item').value.transform(lambda x: x.rolling(13, min_periods=13).min())).dropna(subset=['value']); return pd.concat([q, v], ignore_index=True)
def level(d, by='product', first=None):
    """Takes the usual level of each product away, set from the first year only, so a change of products is not taken for a fault."""
    end = d.t.min() + 365 * DAY if first is None else first; base = d[d.t < end].groupby(['metric', by]).value.median(); k = pd.MultiIndex.from_frame(d[['metric', by]]); return d.assign(value=d.value - pd.Series(base.reindex(k).values, index=d.index))
def jump(x, k, counts=False):
    """How far the mean of the last k weeks lies from the weeks before, in units of chance. Weeks next to each other are alike, so the swings of earlier k-week means decide what chance can do."""
    a, b = x[-k:], x[:-k][-70:]
    if len(b) < 10: return 0.0, 0.0
    m = b.mean(); s = max(b.std(ddof=1), 1.4826 * np.median(np.abs(b - np.median(b))), np.sqrt(max(m, .15)) if counts else 0, .005 * abs(m), 1e-9); c = np.corrcoef(b[:-1], b[1:])[0, 1] if len(b) > 12 and b.std() > 0 else 0.0; c = min(max(np.nan_to_num(c), 0), .85); u = s * np.sqrt((1 + c) / (1 - c) / k)
    if len(b) >= 3 * k: r = np.convolve(b, np.ones(k) / k, 'valid'); u = max(u, r.std(ddof=1) * np.sqrt(1 + k / len(b)))
    return (a.mean() - m) / (u * np.sqrt(1 + k / len(b))), a.mean() - m
def scan(d, peers, limit=None, start=FIRST, only_last=False):
    """Plays the weeks one by one and looks only backwards. peers: item -> kind of item. Returns the first week each change was seen."""
    W = weeks(d); out = []; S = {(m, i): (g.w.values, g.value.values) for (m, i), g in W.groupby(['metric', 'item'])}; allw = np.sort(W.w.unique()); usual = {k: np.median(np.abs(x[:40])) for k, (w, x) in S.items()}
    for (m, i), (w, x) in S.items():
        if m not in KINDS: continue
        name, least, how, bad, windows, strong = KINDS[m]; need = least * max(usual[m, i], 1e-9) if how == 'share' else least; quiet = None; mates = [j for (a, j) in S if a == m and j != i and peers.get(j) == peers.get(i)]
        for t in (allw[-1:] if only_last else allw[start:]):
            n = int(np.searchsorted(w, t, side='right'))
            if n < 14 or w[n - 1] != t or (quiet is not None and (t - quiet) / np.timedelta64(1, 'D') < 182): continue
            best = (0, 0, 0)
            for k in windows:
                if n - k < 10: break
                z, e = jump(x[:n], k, m == 'breakdowns')
                if abs(z) > abs(best[0]) and abs(e) >= need: best = (z, e, k)
            z, e, k = best
            if abs(z) < (limit or strong): continue
            since = w[n - k]; same = []
            for j in mates:
                wj, xj = S[m, j]; q = int(np.searchsorted(wj, t, side='right')); kj = int(q - np.searchsorted(wj, since))
                if kj >= 2 and q - kj >= 10: same.append(jump(xj[:q], kj)[1])
            if same and abs(e - np.median(same)) < max(need, abs(e) * PEER / abs(z) if abs(z) else 0): continue      # the neighbours moved too
            quiet = t; out.append(dict(metric=m, name=name, item=i, seen=pd.Timestamp(t) + 7 * DAY, since=pd.Timestamp(since), change=float(e), strength=float(abs(z)), worse=None if not bad else bool(np.sign(e) == bad), weeks=int(k)))
    return sorted(out, key=lambda r: (r['seen'], -r['strength']))
def plant_series(P):
    """The measurements of the plant as one long table."""
    b = P.batch_table(); R = []; eq = P('equipment').set_index('equipment_id'); add = lambda m, item, t, v, prod=None: R.append(pd.DataFrame(dict(metric=m, item=np.asarray(item), t=pd.to_datetime(np.asarray(t)), value=np.asarray(v, float), product=np.asarray(prod) if prod is not None else '-')).dropna(subset=['item', 't']))
    for m, c, mach, t in (('moisture', 'loss_on_drying', 'dryin_machine', 'dryin_start'), ('end_power', 'end_point_power', 'granu_machine', 'granu_start'), ('blend', 'blend_uniformity_rsd', 'blend_machine', 'blend_start'), ('weight', 'weight_variation_rsd', 'compr_machine', 'compr_start'), ('pack_reject', 'pack_reject_pct', 'packa_machine', 'packa_start'), ('coat', 'coating_weight_gain', 'coati_machine', 'coati_start')):
        if c in b: add(m, b[mach], b[t], b[c], b.product_id)
    ok = b.y_dissolution.notna(); add('lab', ['LABORATORY'] * int(ok.sum()), b.packa_end[ok], b.y_dissolution[ok], b.product_id[ok])
    add('hardness', b.compr_machine, b.compr_start, b.hardness_off_pct / 100, b.product_id)
    for m, c in (('dissolution', 'y_dissolution'), ('uniformity', 'y_content_uniformity_av'), ('assay', 'y_assay')): add(m, b.product_id, b.packa_end, b[c], b.product_id)
    h = P.sensors(); h = h[h.running_minutes.fillna(0) > 30]; h['day'] = h.hour.dt.normalize(); g = h.groupby(['equipment_id', 'day'])[['vibration_mm_s', 'power_kw']].mean().reset_index(); add('vibration', g.equipment_id, g.day, g.vibration_mm_s); add('power', g.equipment_id, g.day, g.power_kw)
    f = P.failures(); wk = pd.date_range(h.hour.min().normalize() - pd.Timedelta(days=h.hour.min().weekday()), P.now, freq='7D'); f['w'] = f.created_at.dt.to_period('W-SUN').dt.start_time; c = f.groupby(['equipment_id', 'w']).size().unstack(0).reindex(wk[:-1]).fillna(0)
    for e in c: add('breakdowns', [e] * len(c), c.index, c[e])
    add('repair', f.equipment_id, f.created_at, f.repair_hours); l = P('material_lots'); l = l[(l.is_opening_stock == 0) & l.api_d90_micron.notna()]; add('d90', l.supplier_id, l.received_date, l.api_d90_micron); add('potency', l.supplier_id, l.received_date, l.api_potency_pct); o = P('purchase_orders'); o = o[o.received_date.notna()]; add('late', o.supplier_id, o.received_date, (o.received_date - o.promised_date).dt.days)
    d = pd.concat(R, ignore_index=True); d = d[d.t < P.now]; own = d['product'] != '-'; d = pd.concat([level(d[own]), d[~own]]); kind = {**eq.equipment_class.to_dict(), **{s: 'SUPPLIER ' + c for s, c in P('suppliers').set_index('supplier_id').category.items()}}; return d, {**{p: 'PRODUCT' for p in b.product_id.unique()}, 'LABORATORY': 'LABORATORY', **kind}
def changes(P, days=120):
    """Changes that were seen in the last months, newest first. A change that goes on is seen again after half a year; the first day is kept."""
    d, peers = plant_series(P); names = {**P('equipment').set_index('equipment_id').equipment_name.to_dict(), **P('products').set_index('product_id').product_name.to_dict(), **{s: 'supplier' for s in P('suppliers').supplier_id}, 'LABORATORY': 'all products'}; first = {}; out = {}
    for r in scan(d, peers): k = r['metric'], r['item']; first.setdefault(k, r); out[k] = dict(r, item_name=names.get(r['item'], r['item']), again=first[k] is not r, first_seen=first[k]['seen'], since=first[k]['since'])
    return sorted((r for r in out.values() if r['seen'] > P.now - days * DAY), key=lambda r: r['seen'], reverse=True)
