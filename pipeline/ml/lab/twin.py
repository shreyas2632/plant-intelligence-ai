"""The digital twin test: the same plant lives through the next year many times, with and without the advice of the models.

  python3 twin.py                 30 futures for each way of working (about 20 minutes)
  python3 twin.py --futures 8     quicker and less sure

Every future starts from the same plant on 22 December 2026. The advice is learned only from what was measured before that day: the hidden state of a machine is never shown to it.
SYNTHETIC. The money is what the simulated plant would gain. It is not a promise for a real plant."""
import argparse, json, os, pickle, sys, tempfile, time, zlib
from pathlib import Path
os.environ['PLANT_END'] = '2027-12-31'; os.environ.setdefault('OMP_NUM_THREADS', '1')
sys.path[:0] = [str(Path(__file__).resolve().parent), str(Path(__file__).resolve().parents[1])]
import numpy as np, pandas as pd
import plant as S
from config import *
from advise import share_out
from sklearn.ensemble import HistGradientBoostingClassifier as GBC
MAKING = [e for e in PROC if EQUIP[e]['cls'] != 'DISPENSING BOOTH']; WAYS = {'as today': (), 'power stop': ('power',), 'better service days': ('service',), 'lot mixing': ('mix',), 'tighter lot limit': ('limit',), 'other supplier for coarse lots': ('buy',), 'all together': ('power', 'service', 'mix', 'buy')}
STOP_KW = 33.5; LOT_LIMIT = 120.0; Y0 = (pd.Timestamp('2027-01-01') - START).days * SPD; Y1 = N
def lab(b, seed):
    """Final laboratory result of a batch, with the formulas of the plant model."""
    if b['reject']: return False, None
    r = np.random.default_rng([SEED, 77, seed, b['k']]); hd = b['hard'] / PRODUCTS[b['prod']]['hard'] - 1; d = min(101., 94 - .34 * (b['d90'] - 96) - 16 * hd - 1.4 * (b['lod'] - 2.1) - 2.0 * max(b['ep'] - 2.5, 0) + r.normal(0, 1.9)); cu = 4.1 + 3.1 * max(b['rsd'] - 2, 0) + 2.4 * max(b['wr'] - 1.1, 0) + r.gamma(2, .7); return d >= 80 and cu <= 15, d
class Watch:
    """What a sensor and the service book show about one machine. Vibration carries the noise of a real sensor."""
    def __init__(s, e): g = np.random.default_rng([SEED, zlib.crc32(e.encode())]); s.e = e; s.noise = np.exp(g.normal(0, .035, NN)).astype(np.float32)
    def look(s, m, t):
        a = max(0, t - 60 * SPD); run = np.flatnonzero(m.state[a:t] == S.RUN) + a
        if len(run) < 100: return None
        v = EQUIP[s.e]['vib'] * (1 + 1.55 * np.clip(m.wear[run] - .3, 0, 1.4) ** 1.4) * s.noise[run]; fix = max([x['start'] + x['dur'] for x in m.bd if x['start'] + x['dur'] <= t] + [x['start'] + x['dur'] for x in m.pm if x['start'] is not None and x['start'] + x['dur'] <= t] + [0]); sv = max([x['start'] for x in m.pm if x['start'] is not None and x['start'] <= t] + [0])
        return [v[-48:].mean(), v[-192:].mean(), np.quantile(v, .1), v[-48:].mean() / np.quantile(v, .1), v[-48:].mean() - v[-288:].mean(), (run >= fix).sum() / 4, sum(t - 90 * SPD < x['start'] <= t for x in m.bd), PROC.index(s.e)], (t - sv) / SPD
class Way(S.World):
    """A way of working. It learns on the last known day and is used from the next day on."""
    def __init__(s, futures, out): s.use = (); s.futures, s.out = futures, out; s.asked = {}; s.name = None; s.watch = {e: Watch(e) for e in MAKING}; s.mixed = s.moved = 0
    def later(s, M, rm, r, B, steps, params):
        s.learn(M, B); s.rm = rm; kids = []
        for f in range(s.futures):
            for w in WAYS:
                while len(kids) >= max(1, (os.cpu_count() or 2)): p, _ = os.wait(); kids = [k for k in kids if k != p]
                pid = os.fork()
                if pid: kids.append(pid); continue
                s.name, s.future, s.use = w, f, WAYS[w]                                         # a child process: its own future from here on
                for k, q in [('r', r), ('store', rm.r), *((e, m.r) for e, m in M.items())]: q.bit_generator.state = np.random.default_rng([SEED, 500 + f, zlib.crc32(k.encode())]).bit_generator.state
                return
        while kids: p, _ = os.wait(); kids = [k for k in kids if k != p]
        os._exit(0)
    def learn(s, M, B):
        g = [(b, *lab(b, 0)) for b in B if not b['reject'] and b['final'] < N0]; b = pd.DataFrame([dict(p=x['prod'], d=x['d90'], over=max(31 + x['ep'] - STOP_KW, 0), y=y) for x, _, y in g]); P_ = sorted(PRODUCTS); X = lambda p, d, o: np.column_stack([(np.asarray(p) == k).astype(float) for k in P_] + [(np.asarray(d, float) - 100) / 10, np.maximum(np.asarray(d, float) - 115, 0) / 10, np.asarray(o, float)]); s.co = np.linalg.lstsq(X(b.p, b.d, b.over), b.y, rcond=None)[0]; s.left = np.sort(b.y - X(b.p, b.d, b.over) @ s.co); s.fail = lambda p, d: float(np.searchsorted(s.left, 80 - (X([p], [d], [0.0]) @ s.co)[0]) / len(s.left)); R = []
        for e in MAKING:
            m = M[e]; bd = np.array([x['start'] for x in m.bd if x['kind'] == 'WEAR'])
            for t in range(90 * SPD, N0 - 7 * SPD, SPD):
                q = s.watch[e].look(m, t)
                if q: R.append((*q[0], int(((bd > t) & (bd <= t + 7 * SPD)).any()), t))
        d = np.array(R, float); cut = N0 - 120 * SPD; a = d[:, -1] < cut - 7 * SPD; k = dict(learning_rate=.05, max_iter=200, max_leaf_nodes=12, min_samples_leaf=40, l2_regularization=5, categorical_features=[7]); from sklearn.metrics import roc_auc_score; m = GBC(**k).fit(d[a, :8], d[a, 8]); v = d[:, -1] >= cut; s.auc = roc_auc_score(d[v, 8], m.predict_proba(d[v, :8])[:, 1]); s.model = GBC(**k).fit(d[:, :8], d[:, 8]); s.usual = {e: d[(d[:, 7] == PROC.index(e)) & (d[:, -1] > N0 - 365 * SPD), 8].mean() for e in MAKING}
        json.dump(dict(auc=s.auc), open(Path(s.out) / 'forecast.json', 'w'))
    def power(s, ep): return min(ep, STOP_KW - 31) if 'power' in s.use else ep
    def supplier(s, m, sup, other, day):
        """Buys an active ingredient from the other approved supplier while the last three lots of the usual one were too coarse. It sees only lots that have arrived."""
        if 'buy' not in s.use or MATERIALS[m][1] != 'API': return sup
        z = [L['d90'] for L in s.rm.lots if L['sup'] == sup and L['d90'] is not None and L['recv'] <= day and not L['opening']][-3:]; y = [L['d90'] for L in s.rm.lots if L['sup'] == other and L['d90'] is not None and L['recv'] <= day and not L['opening']][-3:]
        return other if z and y and np.mean(z) > LOT_LIMIT and np.mean(y) < np.mean(z) - 10 else sup
    def accept(s, L, day): return not ('limit' in s.use and L['d90'] > LOT_LIMIT)
    def choose(s, product, lots, kg):
        if 'mix' not in s.use: return None
        q = share_out([dict(lot=i, d90=L['d90'], left=L['left']) for i, L in enumerate(lots)], kg, lambda d: s.fail(product, d)); s.mixed += q['mixed']; return [(lots[i], a) for i, a in q['take']] if q['mixed'] else None
    def service_now(s, m, t):
        if 'service' not in s.use or m.id not in s.watch or t < N0 or t >= N: return False
        if s.asked.get(m.id) == t // SPD: return False
        s.asked[m.id] = t // SPD; q = s.watch[m.id].look(m, t)
        if not q or q[1] < 7: return False
        p = s.model.predict_proba([q[0]])[0, 1]; life = max(0, 1 - q[1] / m.p['pmint']); go = p >= max(.05, life * COST['service'] / (AVOIDS * COST['breakdown'])) and p >= 1.2 * s.usual[m.id]; s.moved += go; return bool(go)
COST = dict(service=21519., breakdown=32952.); AVOIDS = .46                                   # from the books of the plant and the measured effect of a service
def count(X, w):
    """One year in numbers."""
    B = [b for b in X['B'] if Y0 <= b['final'] < Y1]; good = bad = 0; money = lost = 0.0; mat = {}
    for i in X['rm'].issues: mat[i['batch']] = mat.get(i['batch'], 0) + i['qty'] * X['rm'].lots[i['lot']]['price']
    for b in B:
        ok, _ = lab(b, w.future); pk = b['packed'] / 1000 * sum(q * MATERIALS[m][3] for m, q in PACK.items()); money -= mat.get(b['k'], 0) + pk
        if ok: good += 1; money += b['packed'] / 1000 * PRODUCTS[b['prod']]['price']
        else: bad += 1; lost += mat.get(b['k'], 0) + pk
    wear = rep_ = sv = 0; hours = 0.0
    for m in X['M'].values(): z = [x for x in m.bd if Y0 <= x['start'] < Y1]; wear += sum(x['kind'] == 'WEAR' for x in z); rep_ += len(z); sv += sum(x['start'] is not None and Y0 <= x['start'] < Y1 for x in m.pm); q = m.state[Y0:Y1]; hours += float((np.isin(q, (S.BRK, S.PMS)) & S.WORK[Y0:Y1]).sum()) / 4
    money -= rep_ * COST['breakdown'] + sv * COST['service']; return dict(way=w.name, future=w.future, batches=len(B), failed=bad, material_lost=lost, tablets=sum(b['packed'] for b in B), wear_breakdowns=wear, services=sv, stopped_hours=hours, contribution=money, mixed=w.mixed, moved=w.moved, lots_refused=sum(bool(L.get('too_coarse')) for L in X['rm'].lots), waited=sum(Y0 <= x['start'] < Y1 for x in X['waits']))
def main():
    a = argparse.ArgumentParser(); a.add_argument('--futures', type=int, default=30); a.add_argument('--out', default='twin_result.json'); a = a.parse_args(); t = time.time(); tmp = tempfile.mkdtemp(); boss = os.getpid(); pid = os.fork()
    if not pid:                                                                                 # history once, then one process for each future
        w = S.W = Way(a.futures, tmp); X = S.simulate(); (Path(tmp) / f'{w.name}-{w.future}.run').write_text(json.dumps(count(X, w), default=float)); os._exit(0)
    os.waitpid(pid, 0); d = pd.DataFrame([json.loads(f.read_text()) for f in Path(tmp).glob('*.run')]); fc = json.loads((Path(tmp) / 'forecast.json').read_text()); base = d[d.way == 'as today'].set_index('future'); g = np.random.default_rng(1); out = []
    for w in WAYS:
        q = d[d.way == w].set_index('future').reindex(base.index); r = dict(way=w, futures=int(q.contribution.notna().sum()))
        for c in ('failed', 'wear_breakdowns', 'services', 'stopped_hours', 'tablets', 'material_lost', 'contribution', 'lots_refused', 'waited'):
            x = (q[c] - base[c]).dropna().values; J = g.integers(0, len(x), (4000, len(x))); r[c] = float(q[c].mean()); r[c + '_change'] = float(x.mean()); r[c + '_low'], r[c + '_high'] = map(float, np.percentile(x[J].mean(1), [2.5, 97.5]))
        out.append(r)
    res = dict(label='SYNTHETIC. Simulated year 2027, not a promise for a real plant.', made_at=str(pd.Timestamp.now())[:16], futures=a.futures, forecast_auc=fc['auc'], ways=out); Path(a.out).write_text(json.dumps(res, indent=1)); show(res); print(f'{time.time() - t:.0f} s')
def show(r):
    print(f"Digital twin: the year 2027, {r['futures']} futures for each way. The small breakdown forecast ranks right {100 * r['forecast_auc']:.0f}% of the time.")
    for w in r['ways']: print(f"  {w['way']:24} failed {w['failed']:5.1f} ({w['failed_change']:+5.1f}, {w['failed_low']:+.1f} to {w['failed_high']:+.1f})  wear breakdowns {w['wear_breakdowns']:5.0f} ({w['wear_breakdowns_change']:+5.1f}, {w['wear_breakdowns_low']:+.0f} to {w['wear_breakdowns_high']:+.0f})  services {w['services_change']:+4.0f}  stopped h {w['stopped_hours_change']:+5.0f}  contribution {w['contribution_change'] / 1e5:+7.1f} lakh ({w['contribution_low'] / 1e5:+.0f} to {w['contribution_high'] / 1e5:+.0f})  batches that waited {w['waited_change']:+.0f}")
if __name__ == '__main__': main()
