"""The blind fault challenge: hidden faults in made-up plants, and a finder that is not told how many there are, where, when or what.

  python3 challenge.py new  --plants 40       makes the plants. The key is sealed: its fingerprint (SHA-256) is written before anyone looks
  python3 challenge.py find                   runs the finder of the project (ml/watch.py) on the measurements only
  python3 challenge.py open                   opens the key, proves with the fingerprint that it was not changed, and counts
  python3 challenge.py add --file mine.json   uses faults that you or a friend wrote, so the author of the program knows nothing about them

The seed comes from the computer's own noise (os.urandom), so nobody can choose it. Two kinds of fault are left out of the finder on purpose. SYNTHETIC."""
import argparse, hashlib, json, os, pickle, sys, time
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path
os.environ.setdefault('OMP_NUM_THREADS', '1'); HERE = Path(__file__).resolve().parent; sys.path[:0] = [str(HERE), str(HERE.parent)]
import numpy as np, pandas as pd
import config, plant as S
from config import *
DAYS_ = 996; MAKING = [e for e in PROC if EQUIP[e]['cls'] != 'DISPENSING BOOTH']; of = lambda *c: [e for e in PROC if EQUIP[e]['stage'] in c]; API = ['SUP-01', 'SUP-02', 'SUP-03', 'SUP-04']
# fault: (where it can sit, smallest and largest size, what it is called, measurements in which it can be seen at that place)
FAULTS = {'wear': (MAKING, 1.6, 3.0, 'wears faster', ('level', 'vibration', 'power', 'breakdowns', 'weight', 'moisture', 'pack_reject', 'coat', 'blend', 'end_power', 'hardness')), 'repair': (MAKING, 1.5, 2.5, 'repairs take longer', ('repair', 'breakdowns')), 'd90': (API, 8, 30, 'raw material gets coarser', ('d90',)), 'potency': (API, -1.5, -.4, 'raw material gets weaker', ('potency',)), 'lead': (sorted(SUPPLIERS), 1.25, 1.8, 'deliveries come later', ('late',)), 'moisture': (of('DRYING'), .1, .5, 'dries less well', ('moisture',)),
          'power': (of('GRANULATION'), .8, 3.5, 'granulates too far', ('end_power',)), 'blend': (of('BLENDING'), .25, 1.2, 'blends unevenly', ('blend',)), 'weight': (of('COMPRESSION'), .12, .8, 'uneven tablet weight', ('weight',)), 'packing': (of('PACKAGING'), .002, .012, 'rejects more in packing', ('pack_reject',)), 'hardness': (of('COMPRESSION'), -.12, -.03, 'softer tablets', ('hardness',)), 'sensor': (MAKING, 1.06, 1.3, 'vibration sensor drifts', ('level', 'vibration')), 'energy': (MAKING, 1.05, 1.25, 'uses more power', ('power',)), 'lab': (['LABORATORY'], -4.0, -1.0, 'dissolution tester reads low', ('lab',)),
          'night': (['NIGHT SHIFT'], -.12, -.04, 'softer tablets, only in the night shift', ()), 'pair': (['PAIR'], -.15, -.06, 'softer tablets, only with one supplier on one press', ())}
BLIND = ('night', 'pair')                                                                       # no measurement of the finder names a shift or a pair
class Faulty(S.World):
    clean = True
    def __init__(s, faults): s.f = faults
    def size(s, f, d): return 0.0 if d < f['start'] else min(1.0, (d - f['start'] + 1) / max(1, f['ramp']))
    def add(s, what, who, d, supplier=None, shift=None):
        v = sum(f['size'] * s.size(f, d) for f in s.f if f['kind'] == what and f['where'] == who and what in ('d90', 'potency', 'moisture', 'power', 'blend', 'weight', 'packing', 'hardness'))
        if what == 'hardness': v += sum(f['size'] * s.size(f, d) for f in s.f if (f['kind'] == 'night' and shift == 2) or (f['kind'] == 'pair' and f['press'] == who and f['supplier'] == supplier))
        return v
    def times(s, what, who, d): return float(np.prod([1 + (f['size'] - 1) * s.size(f, d) for f in s.f if f['kind'] == what and f['where'] == who] or [1.0]))
def draw(r):
    """None to three faults, any kind, place, size and day."""
    n = int(r.choice([0, 1, 2, 3], p=[.25, .35, .25, .15])); out = []; used = set()
    while len(out) < n:
        k = str(r.choice(list(FAULTS))); where, lo, hi, *_ = FAULTS[k]; w = str(r.choice(where))
        if w in used: continue
        used.add(w); f = dict(kind=k, where=w, size=round(float(r.uniform(lo, hi)), 4), start=int(r.integers(420, 860)), ramp=int(r.choice([1, 60, 120])))
        if k == 'pair': f.update(press=str(r.choice(of('COMPRESSION'))), supplier=str(r.choice(API)))
        out.append(f)
    return out
def measure(X, w, seed):
    """Only what sensors, scales, the laboratory and the order book would show."""
    g = np.random.default_rng([seed, 9]); R = []; at = lambda s: START + pd.to_timedelta(np.asarray(s, float) * 15, unit='min'); prod = {b['k']: b['prod'] for b in X['B']}; add = lambda m, item, t, v, p=None: R.append(pd.DataFrame(dict(metric=m, item=item, t=t, value=np.asarray(v, float), product=p if p is not None else '-')))
    st = X['steps']; q = pd.DataFrame(X['params']); q['mach'] = [st[i]['eq'] for i in q.step]; q['slot'] = [st[i]['start'] for i in q.step]; q['re'] = [st[i]['rework'] for i in q.step]; q = q[~q.re & (q.slot < N)]; q['p'] = q.batch.map(prod)
    for m, n in (('moisture', 'Loss on drying'), ('end_power', 'End-point power'), ('blend', 'Blend uniformity RSD'), ('weight', 'Weight variation RSD'), ('coat', 'Coating weight gain'), ('hardness', 'Hardness')): z = q[q.name == n]; v = z.val / z.p.map({k: x['hard'] for k, x in PRODUCTS.items()}) if m == 'hardness' else z.val; add(m, z.mach.values, at(z.slot), v.values, z.p.values)
    k = [(s['eq'], s['start'], 100 * s['rej'] / s['qin'], prod.get(s['batch'])) for s in st if s['stage'] == 'PACKAGING' and not s['rework'] and s['start'] < N and s.get('qin')]; add('pack_reject', [x[0] for x in k], at([x[1] for x in k]), [x[2] for x in k], [x[3] for x in k]); L = []
    for b in X['B']:
        if b['reject'] or b['final'] >= N: continue
        hd = b['hard'] / PRODUCTS[b['prod']]['hard'] - 1; d = b['final'] // SPD; tester = sum(f['size'] * w.size(f, d) for f in w.f if f['kind'] == 'lab'); L.append((b['prod'], b['final'], min(101., 94 - .34 * (b['d90'] - 96) - 16 * hd - 1.4 * (b['lod'] - 2.1) - 2.0 * max(b['ep'] - 2.5, 0) + g.normal(0, 1.9)) + tester, 4.1 + 3.1 * max(b['rsd'] - 2, 0) + 2.4 * max(b['wr'] - 1.1, 0) + g.gamma(2, .7), g.normal(100, .6) + .35 * (b['pot'] - 99.6)))
    for j, m in enumerate(('dissolution', 'uniformity', 'assay'), 2): add(m, [x[0] for x in L], at([x[1] for x in L]), [x[j] for x in L], [x[0] for x in L])
    add('lab', 'LABORATORY', at([x[1] for x in L]), [x[2] for x in L], [x[0] for x in L])
    for e, m in X['M'].items():
        s_ = m.state[:N].reshape(-1, SPD) == S.RUN; wx = np.clip(m.wear[:N].reshape(-1, SPD) - .3, 0, 1.4); ok = s_.sum(1) >= 8; days = np.flatnonzero(ok); f1 = np.array([w.times('sensor', e, d) for d in days]); f2 = np.array([w.times('energy', e, d) for d in days]); v = np.where(s_, 1 + 1.55 * np.nan_to_num(wx) ** 1.4, np.nan)[ok]; k = np.where(s_, 1 + .11 * np.nan_to_num(wx), np.nan)[ok]
        if e in MAKING: add('vibration', e, at(days * SPD), EQUIP[e]['vib'] * np.nanmean(v, 1) * np.exp(g.normal(0, .028, len(days))) * f1); add('power', e, at(days * SPD), EQUIP[e]['kw'] * .62 * np.nanmean(k, 1) * np.exp(g.normal(0, .025, len(days))) * f2)
        bd = [x for x in m.bd if x['start'] < N]; add('repair', e, at([x['start'] for x in bd]), [x['dur'] / 4 for x in bd]); wk = np.bincount([x['start'] // (7 * SPD) for x in bd], minlength=N // (7 * SPD) + 1)[:N // (7 * SPD)]; add('breakdowns', e, at(np.arange(len(wk)) * 7 * SPD), wk)
    z = [x for x in X['rm'].lots if x['d90'] is not None and not x['opening'] and x['recv'] < DAYS_]; add('d90', [x['sup'] for x in z], at([x['recv'] * SPD for x in z]), [x['d90'] for x in z]); add('potency', [x['sup'] for x in z], at([x['recv'] * SPD for x in z]), [x['pot'] for x in z]); z = [x for s in (X['rm'], X['pm']) for x in s.po if x['recv'] < DAYS_]; add('late', [x['sup'] for x in z], at([x['recv'] * SPD for x in z]), [x['recv'] - x['due'] for x in z])
    return pd.concat(R, ignore_index=True)
PEERS = {**{e: v['cls'] for e, v in EQUIP.items()}, **{s: 'SUPPLIER ' + v[1] for s, v in SUPPLIERS.items()}, **{p: 'PRODUCT' for p in PRODUCTS}, 'LABORATORY': 'LABORATORY'}
def make(job):
    folder, i, seed, faults = job; r = np.random.default_rng([seed, i]); f = draw(r) if faults is None else faults; config.SEED = int(r.integers(1, 2 ** 31)); w = S.W = Faulty(f); X = S.simulate(); d = measure(X, w, int(r.integers(1, 2 ** 31))); d.to_pickle(Path(folder) / f'plant_{i:03d}.pkl'); return i, f
def finder(job):
    import watch as V
    f, lim = job; d = pd.read_pickle(f); own = d['product'] != '-'; return Path(f).stem, V.scan(pd.concat([V.level(d[own]), d[~own]]), PEERS, **lim)
def new(folder, n, seed=None, faults=None, jobs=None):
    folder.mkdir(parents=True, exist_ok=True); blind = seed is None; seed = int.from_bytes(os.urandom(8), 'big') if blind else seed
    with ProcessPoolExecutor(jobs or os.cpu_count()) as ex: K = dict(ex.map(make, [(str(folder), i, seed, faults) for i in range(n)]))
    key = json.dumps(dict(seed=seed, salt=os.urandom(16).hex(), plants={f'plant_{i:03d}': f for i, f in K.items()}), sort_keys=True); (folder / 'key_do_not_open.json').write_text(key); mark = hashlib.sha256(key.encode()).hexdigest(); (folder / 'sealed.json').write_text(json.dumps(dict(sealed_at=str(pd.Timestamp.now())[:19], fingerprint=mark, plants=n, seed='from os.urandom, only in the key' if blind else 'chosen', finder=code()), indent=1)); return mark
def code(): return hashlib.sha256((HERE.parent / 'watch.py').read_bytes()).hexdigest()
def find(folder, jobs=None, **lim):
    with ProcessPoolExecutor(jobs or os.cpu_count()) as ex: F = dict(ex.map(finder, [(str(f), lim) for f in sorted(folder.glob('plant_*.pkl'))]))
    (folder / 'found.json').write_text(json.dumps(dict(found_at=str(pd.Timestamp.now())[:19], finder=code(), plants={k: [{a: (str(b)[:10] if isinstance(b, pd.Timestamp) else b) for a, b in x.items()} for x in v] for k, v in F.items()}), indent=1)); return F
TOUCH = {'d90': ('dissolution', 'lab', 'hardness', 'blend', 'uniformity'), 'potency': ('assay',), 'moisture': ('dissolution', 'lab', 'hardness'), 'power': ('dissolution', 'lab'), 'blend': ('uniformity',), 'weight': ('uniformity',), 'hardness': ('dissolution', 'lab'), 'wear': ('dissolution', 'lab', 'hardness', 'uniformity', 'assay'), 'night': ('hardness', 'dissolution', 'lab'), 'pair': ('hardness', 'dissolution', 'lab'), 'lab': ('dissolution',)}
def count(folder):
    """Hit: the right place, after the fault began. Echo: a true follow-on in the product, without the place. Everything else is a false alarm."""
    key = (folder / 'key_do_not_open.json').read_text(); seal = json.loads((folder / 'sealed.json').read_text()); found = json.loads((folder / 'found.json').read_text()); assert hashlib.sha256(key.encode()).hexdigest() == seal['fingerprint'], 'The key was changed after it was sealed'; assert found['finder'] == code(), 'The finder was changed after the search'; key = json.loads(key)['plants']; rows = []; wrong = []; echo = 0
    for p, F in key.items():
        A = found['plants'][p]; hit = set(); day = lambda a: (pd.Timestamp(a['seen']) - START).days
        for f in F:
            where = {'pair': [f.get('press'), f.get('supplier')], 'night': of('COMPRESSION')}.get(f['kind'], [f['where']]); see = FAULTS[f['kind']][4] or ('hardness',); z = [i for i, a in enumerate(A) if a['item'] in where and a['metric'] in see and day(a) > f['start']]; hit |= set(z); first = min((day(A[i]) for i in z), default=None); rows.append(dict(plant=p, **f, name=FAULTS[f['kind']][3], found=first is not None and f['kind'] not in BLIND, noticed=first is not None, days=None if first is None else first - f['start'], strength_pct=100 * (f['size'] - FAULTS[f['kind']][1]) / (FAULTS[f['kind']][2] - FAULTS[f['kind']][1])))
        for i, a in enumerate(A):
            if i in hit: continue
            if any(day(a) > f['start'] and a['metric'] in TOUCH.get(f['kind'], ()) for f in F): echo += 1
            else: wrong.append(dict(plant=p, faults=len(F), **a))
    return pd.DataFrame(rows), pd.DataFrame(wrong), echo, len(key), sum(not f for f in key.values())
def report(folder, out=None):
    r, w, echo, n, clean = count(folder); hits = sum(map(len, json.loads((folder / 'found.json').read_text())['plants'].values())) - len(w) - echo; g = r[~r.kind.isin(BLIND)]; q = pd.Timedelta(days=DAYS_ - 280).days / 365; big = g.strength_pct.where(~g.kind.isin(['potency', 'hardness', 'lab']), 100 - g.strength_pct); res = dict(label='SYNTHETIC plants. A blind test of the method, not of a real plant.', opened_at=str(pd.Timestamp.now())[:16], fingerprint=json.loads((folder / 'sealed.json').read_text())['fingerprint'], plants=n, without_fault=clean, faults=len(r), found=int(r.found.sum()), noticed_only=int((r.noticed & ~r.found).sum()), days_middle=float(g[g.found].days.median()), days_slowest_tenth=float(g[g.found].days.quantile(.9)), small_found_pct=float(100 * g.found[big < 33].mean()), large_found_pct=float(100 * g.found[big > 67].mean()), reports=int(len(w) + echo + hits), false_alarms=len(w), false_per_plant_year=len(w) / n / q, echoes=echo, by_kind=[dict(kind=k, name=FAULTS[k][3], faults=len(z), found=int(z.found.sum()), days=None if not z.found.any() else float(z[z.found].days.median())) for k, z in r.groupby('kind')], false_by=w.metric.value_counts().to_dict() if len(w) else {})
    if out: Path(out).write_text(json.dumps(res, indent=1))
    print(f"{n} plants, {clean} of them healthy, {len(r)} hidden faults\nFound at the right place: {res['found']} of {len(r)} ({100 * res['found'] / max(1, len(r)):.0f}%), half of them within {res['days_middle']:.0f} days\nSmall faults {res['small_found_pct']:.0f}%, large faults {res['large_found_pct']:.0f}%. False alarms: {len(w)}, {res['false_per_plant_year']:.1f} for each plant and year. Follow-ons: {echo}")
    for k in sorted(res['by_kind'], key=lambda k: -k['found'] / k['faults']): print(f"  {k['name']:52}{k['found']:3} of {k['faults']:2}" + (f"   {k['days']:.0f} days" if k['days'] else ''))
    print('False alarms by measurement:', res['false_by']); return res
if __name__ == '__main__':
    a = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter); a.add_argument('cmd', choices=['new', 'find', 'open', 'add']); a.add_argument('--folder', default='challenge_run'); a.add_argument('--plants', type=int, default=40); a.add_argument('--file'); a.add_argument('--out'); a.add_argument('--seed', type=int); a = a.parse_args(); f = Path(a.folder); t = time.time()
    if a.cmd == 'new': print('Sealed. Fingerprint of the key:', new(f, a.plants, a.seed))
    if a.cmd == 'add': print('Sealed. Fingerprint of the key:', new(f, 1, faults=json.loads(Path(a.file).read_text())))
    if a.cmd == 'find': F = find(f); print(f'{sum(map(len, F.values()))} changes reported in {len(F)} plants')
    if a.cmd == 'open': report(f, a.out)
    print(f'{time.time() - t:.0f} s')
