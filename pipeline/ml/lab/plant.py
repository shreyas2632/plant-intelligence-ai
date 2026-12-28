"""Copy of the plant model with openings for faults (challenge.py) and for a new way of working (twin.py). With an empty World it gives the same plant.
Plant simulation: plan -> materials -> stages -> equipment wear and failures -> quality -> release -> dispatch."""
import copy
import numpy as np, pandas as pd
from config import *

ND = NN // SPD
DATES = pd.date_range(START, periods=ND)
DTYPE = [day_type(d) for d in DATES]
WORK = np.zeros(NN, bool)
for _d, _t in enumerate(DTYPE):
    if _t == 'WORKING': WORK[_d * SPD + 24: min((_d + 1) * SPD + 24, NN)] = True      # working day runs 06:00 to 06:00
MON = np.array([d.month for d in DATES])
SEAS_RH = np.where(np.isin(MON, [7, 8, 9]), 1.0, np.where(np.isin(MON, [6, 10]), .5, 0.0))
IDLE, RUN, CHG, PMS, BRK = 0, 1, 2, 3, 4

class World:
    """What differs from the normal plant. This one changes nothing."""
    clean = False                                                                           # True: also without the problems that were planted in the published plant
    def add(s, what, who, d, **k): return 0.0                                              # an amount added to a measurement, for example more vibration
    def times(s, what, who, d, **k): return 1.0                                             # a factor, for example faster wear
    def accept(s, lot, day): return True                                                    # is an incoming lot good enough?
    def power(s, ep): return ep                                                             # end-point power, before or after an early stop
    def choose(s, product, lots, kg): return None                                           # which lots go into a batch; None: first to expire goes first
    def supplier(s, material, sup, other, day): return sup                                   # who gets the order
    def service_now(s, machine, t): return False                                            # bring a service forward?
    def ran(s, machine, t): pass
    def later(s, **k): pass                                                                 # called once, on the last published day
W = World()

class Machine:
    def __init__(s, eid):
        s.id, s.p = eid, EQUIP[eid]; s.r = rng('m' + eid); s.free = 24; s.last = None
        s.state = np.zeros(NN, np.int8); s.wear = np.full(NN, np.nan, np.float32); s.unit = np.zeros(NN); s.spd = np.zeros(NN, np.float32); s.batch = np.full(NN, -1, np.int32)
        s.w = s.r.uniform(.05, .35); s.bd, s.pm = [], []; s.next_pm = int(s.r.integers(6, s.p['pmint'])); s.due = s.next_pm; s.ms = []; s.over = False
        s.runlife = max(s.p['mtbf'], 1) * 4 / max(1 - s.p['rand'], .1)                  # run slots until wear reaches about 1
    def factor(s, d):
        f = 1.0
        if W.clean: return W.times('wear', s.id, d)
        if s.id == 'TCP-02': f *= 1 + 1.5 * np.clip((d - 548) / 180, 0, 1)             # hidden signal: accelerating wear from Oct 2025
        if s.id == 'TCP-01': f *= 1.45 if not s.over else .62                            # hidden signal: overhaul Aug 2025
        if s.id == 'FBD-01' and 420 <= d < 560: f *= 1.7
        return f * W.times('wear', s.id, d)
    def advance(s):
        s.next_pm += s.p['pmint']; s.due = s.next_pm + (int(s.r.integers(5, 24)) if s.r.random() < .17 else 0)      # some jobs wait for a gap in production
    def do_pm(s, t, kind='PREVENTIVE'):
        d = t // SPD; dur = max(4, int(round(s.p['pmh'] * 4 * s.r.lognormal(0, .15))))
        if not W.clean and s.id == 'TCP-01' and not s.over and d >= 500: kind, dur, s.over = 'OVERHAUL', 224, True
        s.state[t:t + dur] = PMS; s.wear[t:t + dur] = s.w
        w0 = s.w; s.w = .03 if kind == 'OVERHAUL' else s.w * s.r.uniform(.25, .5)
        s.pm.append(dict(eq=s.id, planned=s.next_pm, start=t, dur=dur, kind=kind, w0=w0, w1=s.w, status='COMPLETED'))
        s.advance(); return t + dur
    def check_pm(s, t):
        if W.service_now(s, t): s.next_pm = t // SPD; t = s.do_pm(t)
        while t // SPD >= s.due:
            if s.r.random() < .07:
                s.pm.append(dict(eq=s.id, planned=s.next_pm, start=None, dur=0, kind='PREVENTIVE', w0=s.w, w1=s.w, status='MISSED')); s.advance(); continue
            if t // SPD - s.next_pm > s.p['pmint']: s.advance(); continue
            t = s.do_pm(t)
        return t
    def fail(s, t, batch):
        d = t // SPD; hw = .0100 * np.exp(5.0 * (s.w - 1)); hr = 2.0 * s.p['rand'] / (s.p['mtbf'] * 4)
        if s.r.random() >= hw + hr: return 0
        wearm = s.r.random() < hw / (hw + hr); modes = FAIL[s.p['cls']][0 if wearm else 1]
        dur = int(np.clip(round(W.times('repair', s.id, d) * s.p['mttr'] * 4.8 * s.r.lognormal(0 if wearm else -.45, .68)), 2, 160))
        s.bd.append(dict(eq=s.id, start=t, dur=dur, mode=modes[s.r.integers(len(modes))], wear=float(s.w), batch=batch, kind='WEAR' if wearm else 'RANDOM'))
        s.state[t:t + dur] = BRK; s.wear[t:t + dur] = s.w; s.batch[t:t + dur] = batch
        if wearm: s.w *= s.r.uniform(.12, .5)
        return dur
    def run(s, earliest, dur, setup, batch, units=0):
        t = s.check_pm(max(int(earliest), s.free))
        k = setup
        while k > 0:
            if WORK[t]: s.state[t] = CHG; s.wear[t] = s.w; s.batch[t] = batch; k -= 1
            t += 1
        while not WORK[t]: t += 1
        st, left, ws, lost, cells = t, float(dur), [], 0, []
        while left > 1e-6:
            if not WORK[t]: t += 1; continue
            b = s.fail(t, batch)
            if b: t += b; lost += b; continue
            sp = 1 - .24 * np.clip(s.w - .3, 0, 1) - abs(s.r.normal(0, .02))
            pm_ = {'BLISTER LINE': .15, 'TABLET PRESS': .05}.get(s.p['cls'], 0) * (1 + .8 * np.clip(s.w - .3, 0, 1))
            if s.r.random() < pm_: mn = int(min(14, 1 + s.r.gamma(1.6, 1.7))); s.ms.append((t, mn, batch)); sp = max(sp - mn / 15, .05)
            a = min(sp, left); s.state[t] = RUN; s.wear[t] = s.w; s.batch[t] = batch; s.spd[t] = a; cells.append((t, a)); left -= a; ws.append(s.w)
            s.w += s.factor(t // SPD) / s.runlife * s.r.lognormal(0, .5) * .85; t += 1
        s.free = t; W.ran(s, t)
        if units:
            tot = sum(a for _, a in cells)
            for q, a in cells: s.unit[q] = units * a / tot
        return st, t, float(np.mean(ws)), lost

def run_utilities():
    out = {}
    for e in UTIL:
        m = Machine(e); t = 0; pair = e[:3] in ('CHL', 'CMP')
        while t < NN:
            t = m.check_pm(t)
            if t >= NN: break
            duty = (not pair) or ((t // (SPD * 7)) % 2 == int(e[-1]) - 1)
            m.wear[t] = m.w
            if duty:
                b = m.fail(t, -1)
                if b: t += b; continue
                m.state[t] = RUN; m.w += 1 / m.runlife * m.r.lognormal(0, .4) * (.5 if pair else 1) * .85
            t += 1
        out[e] = m
    for a, b in (('CHL-01', 'CHL-02'), ('CMP-01', 'CMP-02')):                            # standby starts when duty is down
        for x, y in ((a, b), (b, a)):
            down = np.isin(out[x].state, (PMS, BRK)); out[y].state[down & (out[y].state == IDLE)] = RUN
    return out

# ---------------------------------------------------------------- materials
class Store:
    """Lot-level stock with reorder points, supplier lead times, incoming QC and FEFO issue."""
    def __init__(s, mats, rate, safety=21):
        s.r = rng('store' + mats[0]); s.mats, s.rate, s.day, s.safety = mats, rate, -1, safety
        s.lots, s.po, s.issues, s.by = [], [], [], {m: [] for m in mats}
        for m in mats:
            q = rate(m, 0) * (MATERIALS[m][5] + 38)
            s._lot(m, MATERIALS[m][6], q, 0, -int(s.r.integers(15, 60)), MATERIALS[m][3] * .97, None, True)
    def _lot(s, m, sup, q, recv, made, price, po, opening=False):
        name, typ, unit, _, life, *_x, rej = MATERIALS[m]; S = SUPPLIERS[sup]
        q = float(round(q)) if unit == 'EA' else round(float(q), 1)
        bad = (not opening) and s.r.random() < rej * (1.8 if sup == 'SUP-02' else 1)
        qc = 0 if opening else int(s.r.integers(3, 8)) + (int(s.r.integers(4, 9)) if bad else 0)
        rel = recv + qc
        while not opening and rel < ND and DTYPE[rel] != 'WORKING': rel += 1
        d90 = None
        if typ == 'API':
            mu = S[4] + (24 if sup == 'SUP-02' and recv >= 640 and not W.clean else 0)                   # hidden signal: SUP-02 coarser API from Jan 2026
            d90 = float(s.r.normal(mu, S[5])) + W.add('d90', sup, recv)
        L = dict(k=len(s.lots), mat=m, sup=sup, qty=q, left=q, recv=recv, rel=rel, made=made, exp=made + life, price=round(price, 2), po=po, bad=bad, opening=opening, d90=d90,
                 pot=float(np.clip(s.r.normal(99.6, .35), 98.6, 100.6)) if typ == 'API' else None, moist=float(np.clip(s.r.normal(.35 if typ == 'API' else 3.2, .08 if typ == 'API' else .5), .05, 5)))
        if typ == 'API' and not opening: L['pot'] += W.add('potency', sup, recv)
        if typ == 'API' and not opening and not L['bad'] and not W.accept(L, recv): L['bad'] = L['too_coarse'] = True
        s.lots.append(L); s.by[m].append(L)
    def tick(s, day):
        while s.day < day:
            s.day += 1; d = s.day
            if d >= ND: return
            for p in s.po:
                if p['recv'] == d: s._lot(p['mat'], p['sup'], p['got'], d, d - int(s.r.integers(12, 70)), p['price'], p['k'])
            if DTYPE[d] in ('SUNDAY', 'HOLIDAY'): continue
            for m in s.mats:
                _, typ, unit, price, _l, lead, s1, s2, _r = MATERIALS[m]; rt = s.rate(m, d)
                pos = sum(L['left'] for L in s.by[m] if not L['bad']) + sum(p['got'] for p in s.po if p['mat'] == m and p['recv'] > d)
                if pos < rt * (lead * 1.12 + s.safety):
                    share = .55 if (s2 == 'SUP-02' and d >= 590 and not W.clean) else .22
                    sup = s2 if s.r.random() < share else s1; sup = W.supplier(m, sup, s1 if sup == s2 else s2, d); S = SUPPLIERS[sup]
                    q = rt * s.r.uniform(24, 34); q = round(q / 500) * 500 if unit == 'EA' else max(25, round(q / 25) * 25)
                    if unit == 'EA': q = max(q, 500)
                    lt = max(4, int(round(lead * W.times('lead', sup, d) * S[2] * s.r.lognormal(0, S[3]) * (1.14 if MON[d] in (7, 8) else 1))))
                    rc = d + lt
                    while rc < ND and DTYPE[rc] != 'WORKING': rc += 1
                    pr = price * (1 + .045 * d / 365) * (1 + .05 * np.sin(d / 90 + len(m) + ord(m[-1]))) * s.r.normal(1, .012) * (.955 if sup == s2 else 1)
                    got = q if s.r.random() < .86 else (round(q * s.r.uniform(.93, .995)) if unit == 'EA' else round(q * s.r.uniform(.93, .995), 1))
                    s.po.append(dict(k=len(s.po), mat=m, sup=sup, day=d, qty=q, got=got, recv=rc, due=d + int(round(lead * 1.05)), price=round(pr, 2)))
    def avail(s, m, day): return [L for L in s.by[m] if not L['bad'] and (L['rel'] < day or L['opening']) and L['left'] > 1e-6]
    def ready(s, need, day): return all(sum(L['left'] for L in s.avail(m, day)) >= q for m, q in need.items())
    def issue(s, need, day, slot, batch, prod=None):
        got = {}
        for m, q in need.items():
            got[m] = []; own = W.choose(prod, sorted(s.avail(m, day), key=lambda L: (L['exp'], L['k'])), q) if MATERIALS[m][1] == 'API' else None
            for L, a in own or []:
                a = round(min(L['left'], a, q), 3); L['left'] = round(L['left'] - a, 3); q = round(q - a, 3); got[m].append((L, a)); s.issues.append(dict(slot=slot, batch=batch, mat=m, lot=L['k'], qty=a))
            for L in sorted(s.avail(m, day), key=lambda L: (L['exp'], L['k'])):
                if q <= 1e-9: break
                a = round(min(L['left'], q), 3); L['left'] = round(L['left'] - a, 3); q = round(q - a, 3)
                assert L['exp'] > day, 'expired lot'
                got[m].append((L, a)); s.issues.append(dict(slot=slot, batch=batch, mat=m, lot=L['k'], qty=a))
        return got

def season(p, mon):
    if p == 'FG-102': return {7: 1.18, 8: 1.22, 9: 1.15, 12: 1.1, 1: 1.12, 4: .9, 5: .88}.get(mon, 1.0)
    return {3: .8, 4: .96, 10: 1.03, 11: .97}.get(mon, 1.0)

def simulate():
    r = rng('sim'); M = {e: Machine(e) for e in PROC}; U = run_utilities()
    # ---- monthly plan
    months = pd.period_range('2024-04', '2026-12', freq='M'); plan, queue = [], []
    for mi, mo in enumerate(months):
        ds = [d for d in range(DAYS + 9) if DATES[d].to_period('M') == mo and DTYPE[d] == 'WORKING']
        wd = len(ds); camp = []
        for p, v in PRODUCTS.items():
            n = max(4, int(round(v['base'] * (1 + v['growth'] * mi / 12) * season(p, mo.month) * wd / 25.5 * r.normal(1, .035))))
            plan.append(dict(month=mo, prod=p, n=n, wd=wd)); left = n
            while left > 0: k = min(left, int(r.integers(3, 7))); camp.append((p, k)); left -= k
        r.shuffle(camp); seq = [p for p, k in camp for _ in range(int(k))]
        for j, p in enumerate(seq): queue.append((ds[int(j * wd / len(seq))] * SPD + 24 + int(r.integers(0, 40)), p, mo))
    if EXT:                                                                              # later months have their own random stream, so nothing before 23 December 2026 changes
        r2 = rng('later'); more = pd.period_range('2027-01', END.to_period('M'), freq='M')
        for mi, mo in enumerate(more, len(months)):
            ds = [d for d in range(ND) if DATES[d].to_period('M') == mo and DTYPE[d] == 'WORKING']; wd = len(ds); camp = []
            for p, v in PRODUCTS.items():
                n = max(4, int(round(v['base'] * (1 + v['growth'] * mi / 12) * season(p, mo.month) * wd / 25.5 * r2.normal(1, .035)))); plan.append(dict(month=mo, prod=p, n=n, wd=wd)); left = n
                while left > 0: k = min(left, int(r2.integers(3, 7))); camp.append((p, k)); left -= k
            r2.shuffle(camp); seq = [p for p, k in camp for _ in range(int(k))]
            for j, p in enumerate(seq): queue.append((ds[int(j * wd / len(seq))] * SPD + 24 + int(r2.integers(0, 40)), p, mo))
        last0, months = months[-1], months.append(more)
    else: last0 = months[-1]
    demand = {(q['month'], q['prod']): q['n'] / q['month'].days_in_month for q in plan}
    def bpd(p, d):
        k = DATES[min(d + 20, ND - 1)].to_period('M'); return demand.get((min(k, last0 if d < DAYS0 else months[-1]), p))
    def rm_rate(m, d): return sum(bpd(p, d) * v['batch'] * FORMULA[p].get(m, 0) / 1e6 * 1.004 for p, v in PRODUCTS.items())
    def pm_rate(m, d): return sum(bpd(p, d) * v['batch'] * .98 / 1000 * PACK[m] for p, v in PRODUCTS.items())
    rm = Store([m for m in MATERIALS if m[:2] == 'RM'], rm_rate); B, steps, params, waits = [], [], [], []
    tcp02, prev = None, 24
    def ahu_down(e, a, b): return bool((U[e].state[a:b] == BRK).any())
    def pick(stage, t):
        c = [M[e] for e in STAGE_EQ[stage]]; return min(c, key=lambda m: (max(m.free, t), m.free))
    def step(b, stage, t, dur, units=0, m=None, rework=False, setup=None):
        m = m or pick(stage, t)
        if setup is None: setup = {'DISPENSING': 2, 'BLENDING': 3}.get(stage, 4) if m.last == b['prod'] else {'DISPENSING': 4, 'BLENDING': 6, 'PACKAGING': 11, 'COMPRESSION': 15}.get(stage, 10)
        st, en, w, lost = m.run(t, dur, setup, b['k'], units); m.last = b['prod']
        S = dict(batch=b['k'], stage=stage, eq=m.id, start=st, end=en, wear=w, lost=lost, rework=rework); steps.append(S); return S
    def par(S, name, val, lo, hi, unit, dec=2): params.append(dict(step=len(steps) - 1, batch=S['batch'], name=name, val=round(float(val), dec), lo=lo, hi=hi, unit=unit))
    qi, held, rp = 0, [], None                                                           # rp: the random stream as it stood on the last published day, for the packing materials
    def daytime(t):
        while not WORK[t] or not (24 <= t % SPD < 80): t += 1
        return t
    while True:                                                                          # short of material: hold that batch and run the next product
        base = daytime(max(prev, min(M[e].free for e in STAGE_EQ['COMPRESSION']) - 230, min(M[e].free for e in STAGE_EQ['PACKAGING']) - 420))
        if base >= N0 and rp is None: rp = copy.deepcopy(r); W.later(M=M, rm=rm, r=r, B=B, steps=steps, params=params)
        if base >= N: break
        rm.tick(base // SPD); job = next((h for h in held if rm.ready(h[3], base // SPD)), None)
        if job: held.remove(job); pstart, p, mo, need, since = job; t = base
        elif qi < len(queue):
            pstart, p, mo = queue[qi]; qi += 1; t = daytime(max(pstart, base)); since = None
            if t >= N0 and rp is None: rp = copy.deepcopy(r); W.later(M=M, rm=rm, r=r, B=B, steps=steps, params=params)
            if t >= N: break
            need = {m: round(PRODUCTS[p]['batch'] * mg / 1e6 * r.normal(1.001, .0008), 3) for m, mg in FORMULA[p].items()}; rm.tick(t // SPD)
            if not rm.ready(need, t // SPD): held.append((pstart, p, mo, need, t)); continue
        else:
            prev = (base // SPD + 1) * SPD + 30; continue
        v = PRODUCTS[p]; b = dict(k=len(B), prod=p, month=mo, planned=pstart, rework=[], dev=[], reject=None, ep=0.0)
        if since is not None: waits.append(dict(batch=b['k'], start=since, end=t))
        prev = t; S = step(b, 'DISPENSING', t, r.integers(5, 9)); b['disp'] = S['start']
        lots = rm.issue(need, max(S['start'], t) // SPD, S['start'], b['k'], p); al = lots[v['api']]; tq = sum(a for _, a in al)
        b['sup'] = max(al, key=lambda x: x[1])[0]['sup']; b['lots'] = [(L['k'], a) for L, a in al]; d90 = sum(L['d90'] * a for L, a in al) / tq; pot = sum(L['pot'] * a for L, a in al) / tq
        core = sum(q for m, q in need.items() if m != 'RM-2010'); b['core_kg'] = core
        S.update(qin=core, qout=core * r.uniform(.9985, .9998), ui='kg', uo='kg'); par(S, 'Total dispensed weight', core, round(core * .995, 1), round(core * 1.005, 1), 'kg'); q = S['qout']; t = S['end'] + int(r.integers(2, 14))
        lod = r.normal(2.0, .16)
        if v['wet']:
            S = step(b, 'GRANULATION', t, r.integers(6, 9)); S.update(qin=q, qout=q * r.uniform(.994, .998), ui='kg', uo='kg'); q = S['qout']
            b['ep'] = ep = r.normal(0, 1.5) + 3 * (S['wear'] - .3) + (r.random() < .02) * r.uniform(4.5, 8); b['ep'] = ep = W.power(ep + W.add('power', S['eq'], S['start'] // SPD)); par(S, 'Binder addition time', r.normal(8, .5), 6, 10, 'min'); par(S, 'End-point power', 31 + ep, 24, 40, 'kW'); par(S, 'Wet mixing time', r.normal(5, .3), 4, 6, 'min')
            gr = S; S = step(b, 'DRYING', S['end'] + 1, r.integers(8, 13)); day = S['start'] // SPD
            exc = ahu_down('AHU-01', S['start'], S['end'])
            lod = r.normal(2.12, .2) + .42 * max(S['wear'] - .25, 0) + .2 * SEAS_RH[min(day, ND - 1)] + (.55 if exc else 0) + (r.random() < .012) * r.uniform(.4, 1) + W.add('moisture', S['eq'], day)
            S.update(qin=q, qout=q * r.uniform(.990, .997), ui='kg', uo='kg'); q = S['qout']
            inlet = r.normal(62, 1.3) - 2.2 * max(S['wear'] - .3, 0); par(S, 'Inlet air temperature', inlet, 55, 70, 'C', 1); par(S, 'Loss on drying', lod, 1.0, 3.0, '%')
            if lod > 3.0:
                b['rework'].append('RE-DRYING'); b['dev'].append(('IPC_FAILURE', S['end'], 'Loss on drying above limit', S['eq'], 'MAJOR'))
                S = step(b, 'DRYING', S['end'] + 6, 4, m=M[S['eq']], rework=True, setup=0); lod = r.normal(2.2, .15); S.update(qin=q, qout=q * .998, ui='kg', uo='kg'); q = S['qout']; par(S, 'Loss on drying', lod, 1.0, 3.0, '%')
            t = S['end'] + int(r.integers(2, 10))
        S = step(b, 'BLENDING', t, r.integers(3, 6)); rsd = abs(r.normal(2.0, .42)) + (.45 if not v['wet'] else 0) + .012 * max(d90 - 100, 0) + .5 * max(S['wear'] - .5, 0) + (r.random() < .013) * r.uniform(1.2, 2.6) + W.add('blend', S['eq'], S['start'] // SPD)
        S.update(qin=q, qout=q * r.uniform(.997, .9993), ui='kg', uo='kg'); q = S['qout']; par(S, 'Blend uniformity RSD', rsd, 0, 5, '%'); par(S, 'Blending time', r.normal(15, .4), 13, 17, 'min', 1); t = S['end'] + int(r.integers(8, 30))
        # compression
        tab0 = q * 1e6 / v['core']; m = pick('COMPRESSION', t); dur = tab0 / (v['press'] * 1000 / 4 * m.p['cap'] / 190)
        S = step(b, 'COMPRESSION', t, dur, units=1, m=m); w = S['wear']; day = min(S['start'] // SPD, ND - 1); exc = ahu_down('AHU-02', S['start'], S['end'])
        wr = .95 + 1.55 * max(w - .2, 0) ** 1.3 + abs(r.normal(0, .27)) + .15 * exc + (r.random() < .0022) * r.uniform(1.4, 2.4) + W.add('weight', S['eq'], day)
        hard = v['hard'] * (1 - .10 * (lod - 2.1) - .0032 * (d90 - 96) - .07 * max(w - .3, 0) + r.normal(0, .028) + W.add('hardness', S['eq'], day, supplier=b['sup'], shift=int((S['start'] % SPD - 24) % 96 // 32))); fri = float(np.clip(.32 + .9 * (1 - hard / v['hard']) + r.normal(0, .06), .05, 2.5))
        rejf = .0065 + .011 * max(wr - 1, 0) + .02 * max(fri - .5, 0) + r.gamma(2, .0011); good = int(tab0 * (1 - rejf - .0035))
        S.update(qin=q, qout=good, ui='kg', uo='tablets', rej=int(tab0 * rejf), theo=tab0); par(S, 'Average tablet weight', v['core'] * r.normal(1, .0035), round(v['core'] * .97, 1), round(v['core'] * 1.03, 1), 'mg', 1)
        par(S, 'Weight variation RSD', wr, 0, 3, '%'); par(S, 'Hardness', hard, round(v['hard'] * .75), round(v['hard'] * 1.25), 'N', 1); par(S, 'Friability', fri, 0, 1, '%'); par(S, 'Main compression force', r.normal(14 + v['hard'] / 25, .7) + 1.8 * max(w - .3, 0), 10, 26, 'kN', 1)
        par(S, 'Turret speed', (24 + v['press'] / 8) * (1 - .13 * max(w - .35, 0)) + r.normal(0, 1.1), 25, 50, 'rpm', 1); mm = M[S['eq']]; seg = slice(S['start'], S['end']); mm.unit[seg] *= good; b['tstep'] = S
        b.update(d90=d90, pot=pot, lod=lod, rsd=rsd, wr=wr, hard=hard, fri=fri, press=S['eq'], good_comp=good)
        if wr > 3 or fri > 1 or hard < v['hard'] * .75:
            b['reject'] = ('IN-PROCESS', S['end'], 'Friability above limit' if fri > 1 else 'Weight variation above limit' if wr > 3 else 'Hardness below limit'); b['dev'].append(('IPC_FAILURE', S['end'], b['reject'][2], S['eq'], 'CRITICAL')); b['final'] = S['end']; b['packed'] = 0; B.append(b); continue
        t = S['end'] + int(r.integers(8, 28)); n = good
        if v['coat']:
            S = step(b, 'COATING', t, r.integers(15, 22)); gain = 100 * v['coat'] / v['core']; act = gain * (1 + r.normal(-.02, .055) - .17 * max(S['wear'] - .35, 0)); n2 = int(n * (1 - r.uniform(.002, .006) - .004 * S['wear']))
            S.update(qin=n, qout=n2, ui='tablets', uo='tablets', rej=n - n2); lo, hi = round(gain * .82, 2), round(gain * 1.18, 2)
            par(S, 'Coating weight gain', act, lo, hi, '%'); par(S, 'Spray rate', r.normal(210, 8) - 25 * max(S['wear'] - .4, 0), 170, 250, 'g/min', 0); par(S, 'Exhaust air temperature', r.normal(45, 1.1), 40, 50, 'C', 1); n = n2
            if act < lo:
                b['rework'].append('RE-COATING'); b['dev'].append(('IPC_FAILURE', S['end'], 'Coating weight gain below limit', S['eq'], 'MAJOR'))
                S = step(b, 'COATING', S['end'] + 8, 7, m=M[S['eq']], rework=True, setup=0); n2 = int(n * .997); S.update(qin=n, qout=n2, ui='tablets', uo='tablets', rej=n - n2); par(S, 'Coating weight gain', gain * r.normal(1, .03), lo, hi, '%'); n = n2
            t = S['end'] + int(r.integers(6, 24))
        m = pick('PACKAGING', t); S = step(b, 'PACKAGING', t, n / (PACK_RATE * 1000 / 4 * (1.12 if v['core'] < 300 else 1) * m.p['cap'] / 120), units=1, m=m); w = S['wear']
        leak = float(np.clip(abs(r.normal(.12, .1)) + 1.9 * max(w - .5, 0) ** 1.3 + (r.random() < .003) * r.uniform(.8, 1.5), 0, 3)); prj = .005 + .010 * max(w - .2, 0) + r.gamma(2, .0014) + W.add('packing', S['eq'], S['start'] // SPD); smp = 400; pk = (int(n * (1 - prj)) - smp) // 100 * 100
        S.update(qin=n, qout=pk, ui='tablets', uo='tablets', rej=n - pk - smp, samples=smp); par(S, 'Sealing temperature', r.normal(168, 2.4) - 3 * max(w - .5, 0), 155, 180, 'C', 1); par(S, 'Blister leak failures', leak, 0, 1, '%'); par(S, 'Forming temperature', r.normal(118, 2), 108, 128, 'C', 1)
        mm = M[S['eq']]; mm.unit[S['start']:S['end']] *= pk
        if leak > 1:
            b['rework'].append('RE-PACKING'); b['dev'].append(('IPC_FAILURE', S['end'], 'Blister leak test above limit', S['eq'], 'MAJOR')); pk2 = int(pk * .985) // 100 * 100
            S = step(b, 'PACKAGING', S['end'] + 4, max(4, pk / 75000 * 4), m=M[S['eq']], rework=True, setup=0); S.update(qin=pk, qout=pk2, ui='tablets', uo='tablets', rej=pk - pk2); par(S, 'Blister leak failures', abs(r.normal(.12, .08)), 0, 1, '%'); pk = pk2
        b.update(final=S['end'], packed=pk, line=S['eq'], packstart=[s for s in steps if s['batch'] == b['k'] and s['stage'] == 'PACKAGING'][0]['start']); B.append(b)
    rm.tick(DAYS - 1)
    pmst = Store(list(PACK), pm_rate, 32)
    for b in sorted((b for b in B if b.get('packstart') is not None and b['packstart'] < N), key=lambda b: b['packstart']):
        s0 = next(s for s in steps if s['batch'] == b['k'] and s['stage'] == 'PACKAGING'); d = b['packstart'] // SPD; pmst.tick(d); q_ = rp if b['packstart'] < N0 else r
        need = {m: (float(round(s0['qin'] / 1000 * q * q_.uniform(1.0, 1.012))) if MATERIALS[m][2] == 'EA' else round(s0['qin'] / 1000 * q * q_.uniform(1.0, 1.012), 3)) for m, q in PACK.items()}
        if not pmst.ready(need, d):
            if not W.clean and b['packstart'] < N0: raise RuntimeError(f'packaging stock-out day {d}')
            for m, q in need.items():                                                      # bought at short notice, so that packing can go on
                if not pmst.ready({m: q}, d): pmst._lot(m, MATERIALS[m][6], q * 3, d, d - 20, MATERIALS[m][3] * 1.15, None, True)
        pmst.issue(need, d, b['packstart'], b['k'])
    pmst.tick(DAYS - 1)
    return dict(B=B, steps=steps, params=params, waits=waits, plan=plan, M=M, U=U, rm=rm, pm=pmst)

if __name__ == '__main__':
    import time; t = time.time(); X = simulate(); B = X['B']; print('batches', len(B), round(time.time() - t), 's')
    p = pd.DataFrame(X['plan']).groupby('month').n.sum(); print('planned', p.sum(), 'last lag days', (B[-1]['disp'] - B[-1]['planned']) / 96)
    lag = pd.Series([(b['disp'] - b['planned']) / 96 for b in B]); print('lag', lag.describe().round(1).to_dict())
    print('inproc rej', sum(b['reject'] is not None for b in B), 'rework', pd.Series([x for b in B for x in b['rework']]).value_counts().to_dict())
    for e, m in list(X['M'].items()) + list(X['U'].items()):
        s = m.state[:N]; wk = WORK[:N].sum(); bd = [x for x in m.bd if x['start'] < N]; fyr = [sum(a <= x['start'] // 96 < c for x in bd) for a, c in ((0, 365), (365, 730), (730, 996))]
        print(e, 'run%', round((s == 1).sum() / wk * 100), 'chg%', round((s == 2).sum() / wk * 100), 'bd h', (s == 4).sum() / 4, 'n', fyr, 'pm', len(m.pm), 'mtbf', round((s == 1).sum() / 4 / max(len(bd), 1)))
    print('waits', len(X['waits']), 'PO', len(X['rm'].po), len(X['pm'].po), 'bad lots', sum(L['bad'] for L in X['rm'].lots + X['pm'].lots))
    print(pd.DataFrame(B)[['lod', 'rsd', 'wr', 'hard', 'fri', 'd90']].describe().round(2).to_string())
