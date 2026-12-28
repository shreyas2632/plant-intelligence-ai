"""Checks of the two trials. python3 ml/lab/test_lab.py [--home <pipeline folder>]   (about 2 minutes)"""
import argparse, json, os, sqlite3, sys, tempfile
from pathlib import Path
HERE = Path(__file__).resolve().parent; sys.path[:0] = [str(HERE), str(HERE.parent)]; a = argparse.ArgumentParser(); a.add_argument('--home', default=str(HERE.parents[1])); HOME = Path(a.parse_args().home)
import numpy as np, pandas as pd, plant as S, challenge as C; N = [0, 0]
def ok(what, cond, info=''): N[0] += 1; N[1] += bool(cond); print(('  ok    ' if cond else '  WRONG ') + what + (f'  {info}' if info != '' and not cond else ''))
if __name__ == '__main__':
    X = S.simulate(); mine = sorted(b['packed'] for b in X['B'] if b['packed'] and b['final'] < S.N); db = sqlite3.connect(f"file:{HOME / '5_master' / 'master.db'}?mode=ro", uri=True); real = sorted(int(x[0]) for x in db.execute("SELECT packed_tablets FROM batches WHERE packed_tablets>0 AND qa_decision_at<'2026-12-20'")); m = pd.Series(mine).value_counts(); r = pd.Series(real).value_counts(); ok('without a fault or advice it is the published plant', (r - m.reindex(r.index).fillna(0)).clip(lower=0).sum() == 0, int((r - m.reindex(r.index).fillna(0)).clip(lower=0).sum()))
    f = Path(tempfile.mkdtemp()); fault = [dict(kind='moisture', where='FBD-01', size=.5, start=500, ramp=1)]; mark = C.new(f, 1, faults=fault, jobs=1); ok('the key is not in what the finder reads', 'key' not in ' '.join(pd.read_pickle(f / 'plant_000.pkl').columns)); F = C.find(f, jobs=1)['plant_000']; r, w, echo, n, clean = C.count(f); ok('a large fault is found at the right place', bool(r.found.iloc[0]), [(x['item'], x['metric']) for x in F]); k = f / 'key_do_not_open.json'; k.write_text(k.read_text().replace('FBD-01', 'FBD-02'))
    try: C.count(f); bad = False
    except AssertionError: bad = True
    ok('a changed key is refused', bad); g = np.random.default_rng(1); q = [C.draw(g) for _ in range(400)]; ok('some plants have no fault', .15 < np.mean([not x for x in q]) < .35); ok('every kind of fault can come up', {y['kind'] for x in q for y in x} == set(C.FAULTS)); print(f'{N[1]} of {N[0]} checks passed'); sys.exit(N[0] != N[1])
