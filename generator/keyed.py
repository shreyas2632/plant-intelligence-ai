"""Random numbers that stay with their record. The first run (to 22 Dec 2026) notes every draw under the record it belongs to; the longer run
reuses those draws for the same records, and makes new ones from a seed built from the record's own key. So the past never changes when the end date moves."""
import os, pickle, sys, zlib
import numpy as np
MODE = os.environ.get('PLANT_MODE', 'record'); FILE = '/tmp/draws.pkl'; REC = {} if MODE == 'record' else pickle.load(open(FILE, 'rb')); CNT = {}; CTX = [None]; MISS = []
def at(*k): CTX[0] = k
class K:
    def __init__(s, name, real): s.n, s.real = name, real
    def __getattr__(s, m):
        real = getattr(s.real, m)
        def f(*a, **k):
            c, fr = [], sys._getframe(1)
            while fr is not None and fr.f_code.co_filename.endswith('build.py'): c.append((fr.f_code.co_name, fr.f_lasti)); fr = fr.f_back
            key = (s.n, m, CTX[0], tuple(c)); i = CNT.get(key, 0); CNT[key] = i + 1; key += (i,)
            sig = repr((a, sorted(k.items())))[:200]
            if MODE == 'record': v = real(*a, **k); REC[key] = (sig, v.copy() if isinstance(v, np.ndarray) else v); return v
            old = REC.get(key)
            if old is not None:
                if old[0] == sig: v = old[1]; return v.copy() if isinstance(v, np.ndarray) else v
                if not isinstance(old[1], np.ndarray): MISS.append((key, old[0], sig))
            v = getattr(np.random.default_rng([20240401, zlib.crc32(repr(key).encode())]), m)(*a, **k)
            if old is not None and isinstance(old[1], np.ndarray): v[:len(old[1])] = old[1]
            return v
        return f
def save():
    if MODE == 'record': pickle.dump(REC, open(FILE, 'wb'))
