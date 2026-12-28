"""The batch advisor. Before a batch starts it says which released lots of the active ingredient to use, and where to stop the granulator. A person approves it; nothing is sent to a machine.

The rule for sharing out the lots is also the rule in the digital twin (ml/lab/twin.py), so the twin tests what is really advised."""
import numpy as np, pandas as pd
def share_out(lots, kg, fail, small=.005, slack=1.0):
    """The lot that expires first goes first. If that is safe, nothing changes. If not, the coarse lot is mixed with a finer one, but never finer than the average of the store: that would only pass the problem on to the next batch."""
    left = kg; usual = []
    for i, L in enumerate(lots):
        if left <= 1e-9: break
        a = min(L['left'], left); usual.append((L['lot'], a, i)); left -= a
    d0 = sum(lots[i]['d90'] * a for _, a, i in usual) / max(1e-9, sum(a for _, a, i in usual)); r0 = fail(d0); same = dict(take=[(k, a) for k, a, _ in usual], d90=d0, risk=r0, usual_d90=d0, usual_risk=r0, mixed=False, short=max(0.0, left))
    if left > 1e-6 or r0 <= small or len(lots) < 2: return same
    all_ = sum(L['left'] for L in lots); mean = sum(L['d90'] * L['left'] for L in lots) / all_; A = lots[usual[0][2]]; best = None
    for B in lots:
        if B is A or B['d90'] >= A['d90']: continue
        for s in range(1, 10):
            a, b = kg * s / 10, kg * (10 - s) / 10
            if a > A['left'] or b > B['left']: continue
            d = (A['d90'] * a + B['d90'] * b) / kg
            if d < mean - slack: continue
            r = fail(d)
            if best is None or r < best[0] - 1e-9 or (abs(r - best[0]) <= 1e-9 and a > best[2]): best = (r, d, a, B, b)
    if best is None or best[0] > .8 * r0: return same
    r, d, a, B, b = best; return dict(take=[(A['lot'], a), (B['lot'], b)], d90=d, risk=r, usual_d90=d0, usual_risk=r0, mixed=True, short=0.0)
def advice(P, D, ahead=5):
    """For each product: the lots and the stop point of the next batch, the risk with and without the advice, and what it is worth."""
    import prescribe as Z
    mon = Z.batch_money(P); bom = P('bill_of_materials'); b = P.batch_table(); l = P('material_lots'); used = P('material_consumption').groupby('material_lot_id').quantity.sum(); l = l[l.api_d90_micron.notna() & (l.lot_status == 'RELEASED') & (l.expiry_date > P.now)].copy(); l['left'] = l.received_qty - l.material_lot_id.map(used).fillna(0); seen = D.d.api_d90_micron; out = []
    for p in D.products:
        q = b[(b.product_id == p) & b.api_material.notna()]
        if not len(q): continue
        mat = q.api_material.iloc[-1]; kg = float(bom[(bom.product_id == p) & (bom.material_id == mat)].qty_per_batch.iloc[0]); z = l[(l.material_id == mat) & (l.left > 1)].sort_values(['expiry_date', 'material_lot_id']); wet = q.end_point_power.notna().any(); cap = lambda d: float(D.fail(p, d, capped=True)[0]); now = lambda d: float(D.fail(p, d, capped=not wet)[0]); base = dict(product=p, material=mat, kg=kg, lots_in_store=len(z))
        if not len(z) or z.left.sum() < kg: out.append(dict(base, advice='No advice: not enough released material in the store', change=False, take=[], usual_risk_pct=None, risk_pct=None)); continue
        if z.api_d90_micron.max() > seen.max() + 10: out.append(dict(base, advice=f'No advice: a lot with particle size {z.api_d90_micron.max():.0f} is coarser than anything used before. Ask the laboratory', change=False, take=[], usual_risk_pct=None, risk_pct=None)); continue
        def play(rule):
            S = [dict(lot=k, d90=float(d), left=float(a)) for k, d, a in zip(z.material_lot_id, z.api_d90_micron, z.left)]; R = []
            for _ in range(ahead):
                S = [x for x in S if x['left'] > 1e-6]
                if sum(x['left'] for x in S) < kg: break
                r = rule(S); R.append(r)
                for k, a in r['take']: next(x for x in S if x['lot'] == k)['left'] -= a
            return R
        A = play(lambda S: share_out(S, kg, cap)); B = play(lambda S: share_out(S, kg, now, small=9)); a, u = A[0], B[0]; risk, usual = sum(x['risk'] for x in A), sum(x['usual_risk'] for x in B); f = D.fail(p, a['d90'], capped=True); stop = wet and usual - sum(cap(x['usual_d90']) for x in B) > .002 * len(B)
        text = (f"Mix {' with '.join(f'{x:,.0f} kg of {k}' for k, x in a['take'])}" if a['mixed'] else f"Use {' and '.join(k for k, _ in a['take'])}, first to expire") + (f'. Stop the granulator at {Z.POWER:.1f} kW' if stop else ''); out.append(dict(base, advice=text, change=bool(a['mixed'] or stop), take=[dict(lot=k, kg=x) for k, x in a['take']], d90=a['d90'], usual_d90=u['usual_d90'], usual_risk_pct=100 * u['usual_risk'], risk_pct=100 * a['risk'], risk_low_pct=100 * float(np.percentile(f[1:], 2.5)), risk_high_pct=100 * float(np.percentile(f[1:], 97.5)), batches=len(A), failures_avoided=usual - risk, worth_low_inr=(usual - risk) * float(mon.low[p]), worth_high_inr=(usual - risk) * float(mon.high[p]), stop_kw=Z.POWER if stop else None))
    return sorted(out, key=lambda r: -(r.get('worth_low_inr') or 0))
