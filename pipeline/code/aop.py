#!/usr/bin/env python3
"""The Annual Operating Plan of the next financial year, 7_mis/AOP_<year>.xlsx.

  python3 code/aop.py run        make it (done by every scheduled run)
  python3 code/aop.py status     draft or approved, and did the checks pass

It starts from what the plant did in the last 12 closed months and how fast prices, wages and volumes moved. Every assumption has a yellow cell: leave it empty
to use the trend, or type your own number. Sales, production, material, staff, energy, profit and cash follow by formula.

While Status is Draft the base is renewed every month. Set Status to Approved and type a name: the plan is written to 7_mis/aop_<year>.json, the file is left as it is,
and from the first day of that year its numbers are the budget in every report. Setting it back to Draft works until the year starts.
"""
import argparse, calendar, datetime as dt, json, math, os, re, shutil, statistics as st, sys, time, zipfile
from pathlib import Path
import mis as M, plan as W, plan_data as D
from mis import L, LAKH, PRODUCT, month_end, back, fy_start, day, excel, serial
from plan import Page, Book, PURPLE, BLACK, HEAD, PALE, YELLOW, INK, GOOD, BAD, AMBER, GREY, num, signed
from plan_data import P, NAME, months
total = math.fsum; KEY = '#DCEBD9'; C0 = 4; CY = 16                                     # C0: first month column, CY: the year
ELEMENT = [('rm', 'RAW MATERIAL'), ('pm', 'PACKAGING MATERIAL'), ('lab', 'LABOUR'), ('pow', 'ELECTRICITY'), ('ful', 'FUEL AND WATER'), ('mnt', 'MAINTENANCE'), ('qlb', 'QUALITY AND LABORATORY'), ('dep', 'DEPRECIATION'), ('ovh', 'PLANT OVERHEAD')]

class X:
    """A formula together with its value, so that every sum is written once: X('A1', 5) * 2 is the formula A1*2 and the value 10."""
    def __init__(s, t, v, p=3): s.t, s.v, s.p = t, v, p
    @staticmethod
    def of(o): return o if isinstance(o, X) else X(f'{o:.10g}' if isinstance(o, float) else str(o), o, 3 if o >= 0 else 0)
    def w(s, p): return s.t if s.p >= p else f'({s.t})'
    def go(a, b, op, p, f): a, b = X.of(a), X.of(b); return X(a.w(p) + op + b.w(p + (op in '-/')), f(a.v or 0, b.v or 0), p)
    def __add__(a, b): return X.go(a, b, '+', 1, lambda x, y: x + y)
    def __radd__(a, b): return a if isinstance(b, int) and b == 0 else X.of(b) + a
    def __sub__(a, b): return X.go(a, b, '-', 1, lambda x, y: x - y)
    def __rsub__(a, b): return X.of(b) - a
    def __mul__(a, b): return X.go(a, b, '*', 2, lambda x, y: x * y)
    def __rmul__(a, b): return X.of(b) * a
    def __truediv__(a, b): return X.go(a, b, '/', 2, lambda x, y: x / y if y else 0.0)
    def __rtruediv__(a, b): return X.of(b) / a
def SUM(z): z = list(z); return X(f"SUM({z[0].t}:{z[-1].t.split('»')[1]})", total(x.v or 0 for x in z))
def SP(a, b): return X(f"SUMPRODUCT({a[0].t}:{a[-1].t.split('»')[1]},{b[0].t}:{b[-1].t.split('»')[1]})", total((x.v or 0) * (y.v or 0) for x, y in zip(a, b)))
def fn(name, f, *a): a = [X.of(x) for x in a]; return X(f"{name}({','.join(x.t for x in a)})", f(*[x.v or 0 for x in a]))
def least(*a): return fn('MIN', min, *a)
def most(*a): return fn('MAX', max, *a)
def safe(x): return X(f'IFERROR({x.t},0)', x.v)

class Sheet(Page):
    """A page that writes X formulas and hands back the cell, ready for the next formula."""
    def here(s, t): return re.sub(r"«([^»]+)»", lambda m: '' if m[1] == s.name else f"'{m[1]}'!", t)
    def at(s, r, c, v): return X(f'«{s.name}»{L(c)}{r + 1}', v)
    def x(s, r, c, e, d=1, nf=None, **k): s.f(r, c, s.here(e.t), e.v, d, nf, **k); return s.at(r, c, e.v)
    def v(s, r, c, v, d=1, nf=None, **k): s.n(r, c, v, d, nf, **k); return s.at(r, c, v)
    def months(s, year, label='', old=True):
        """Heads of a month sheet: two years back, this year's outlook, twelve months, the plan year."""
        s.w.set_row(3, 30); s.th(3, 0, [label, 'Unit', f'{fy(back(year, 24))}\nActual' if old else '', f'{fy(back(year, 12))}\nOutlook' if old else ''] + months(year, 12) + [f'AOP\n{fy(year)}'], 30); s.w.freeze_panes(4, 2)
    def line(s, r, name, unit, cells, year=None, old=(None, None), d=1, nf=None, key=False, **k):
        """One line across the months. year: 'sum', an X, or nothing. Returns the month cells and the year cell."""
        g = {**(dict(bold=True, bg_color=KEY) if key == 2 else dict(bold=True, bg_color=PALE) if key else {}), **k}; s.w.set_row(r, 18); s.text(r, 0, name, **{q: w for q, w in g.items() if q != 'italic'}); s.text(r, 1, unit, align='center', indent=0, **{**g, 'font_color': GREY, 'bold': False}); f = lambda c, e, **z: s.x(r, c, e, d, nf, **{**g, **z}) if isinstance(e, X) else s.v(r, c, e, d, nf, **{**g, **z})
        prior = [f(2, old[0], font_color=GREY), f(3, old[1], font_color=GREY)]; row = [f(C0 + i, e) for i, e in enumerate(cells)]; y = f(CY, SUM(row) if year == 'sum' else year, bold=True); return row, y, prior
def fy(d): return f'{d.year}-{(d.year + 1) % 100:02d}'
def label(d): return f'FY{fy(d)}'
def half(x, lo=None, hi=None): x = round(x * 2) / 2; return max(lo, x) if lo is not None and x < lo else min(hi, x) if hi is not None and x > hi else x

class Aop:
    VERSION = 1
    def __init__(s, home=M.HOME, now=None): s.home = Path(home); s.dir = s.home / '7_mis'; s.fixed = now
    def now(s): return s.fixed or dt.datetime.now()
    def check(s, name, x, y, tol=.02): s.checks.append((name, x, y, abs(x - y) <= tol))

    # ------------------------------------------------------------ what the plant did
    def base(s):
        """Everything the plan starts from. Lakh rupees and lakh tablets."""
        n = s.n; y = s.year; C = s.C = [m for m in n.closed if m < y]; a, b = C[-12:], C[-24:-12]; six = C[-6:]; A, B = a[0].isoformat(), month_end(a[-1]).isoformat(); A0, B0 = b[0].isoformat(), month_end(b[-1]).isoformat(); S = lambda k, z: total(n.L(k, m) for m in z); V = lambda k: n.v(k, a[0], month_end(a[-1])); q = n.q; z = {}; one = lambda sql, *w: float(q(sql, *w)[0][0] or 0)
        # the year now running: closed months, then the forecast of Profit_Analysis for the rest
        y2 = months(back(y, 12), 12); y1 = months(back(y, 24), 12); done = [m for m in y2 if m in C]; todo = [m for m in y2 if m not in C]; g = n.year_end()['guess'] if todo else {}; share = S('Lmt', a) and total(n.m('rm', m) for m in a) / total(n.m('rm', m) + n.m('pm', m) for m in a); price = {p: S('r' + p, six) / S('t' + p, six) for p in P}; z['qty'], z['rev'] = {}, {}
        for p in P: z['qty'][p] = [S('t' + p, y1), S('t' + p, done)]; z['rev'][p] = [S('r' + p, y1), S('r' + p, done)]
        z['feb_mar'] = {}
        for m in todo:
            w = {p: n.L('t' + p, back(m, 12)) for p in P}; k = g[m][0] / total(w[p] * price[p] for p in P)
            for p in P: z['qty'][p][1] += w[p] * k; z['rev'][p][1] += w[p] * k * price[p]
        for m in y2[-2:]: z['feb_mar'][m] = (g[m][0], g[m][1]) if m in g else (n.L('Lrv', m), n.L('Lmt', m))
        old = lambda k: [S(k, y1), S(k, done) + len(todo) * S(k, six) / 6]; z['old'] = {k: old(k) for k in ('Llab', 'Lpf', 'Lrp', 'Lqlb', 'Lovh', 'Ldep')}; z['old']['Lmt'] = [S('Lmt', y1), S('Lmt', done) + total(g[m][1] for m in todo)]; six_m = lambda k: total(n.m(k, m) for m in six) / 6; add = lambda k: [total(n.m(k, m) for m in y1), total(n.m(k, m) for m in done) + len(todo) * six_m(k)]; z['add'] = {k: add(k) for k in ('packed', 'grd', 'pow', 'ful', 'rel', 'rej', 'bpk', 'ot')}
        if n.has_sales: z['add']['jms'] = add('jms')
        rat = lambda k: [n.v(k, y1[0], month_end(y1[-1])), n.v(k, y2[0], month_end(done[-1])) if done else n.v(k, a[0], month_end(a[-1]))]; z['rat'] = {k: rat(k) for k in ('yld', 'rejp', 'rft', 'oek', 'pmc', 'abp', 'otp', 'd1') + (('jot',) if n.has_sales else ())}
        z['ltm'] = dict(qty=[S('t' + p, a) for p in P], price=[S('r' + p, a) / S('t' + p, a) * 1000 for p in P])
        # trends
        tq = total(S('t' + p, a) for p in P) / total(S('t' + p, b) for p in P) - 1; z['vol'] = [half(50 * (S('t' + p, a) / S('t' + p, b) - 1 + tq), -3, 5) for p in P]; z['pri'] = [half(100 * (S('r' + p, a) / S('t' + p, a) / (S('r' + p, b) / S('t' + p, b)) - 1), 0, 6) for p in P]
        idx = lambda k, u, w: one(f"SELECT SUM(received_qty*unit_price_inr)/SUM(received_qty*base_price_inr) FROM purchase_orders JOIN materials USING(material_id) WHERE material_type IN ({k}) AND date(received_date) BETWEEN ? AND ?", u, w); kinds = [("'API'", 'API'), ("'EXCIPIENT','COATING'", 'Other Raw Material'), ("'PACKAGING'", 'Packing Material')]; z['inf'] = [half(100 * (idx(k, A, B) / idx(k, A0, B0) - 1), 0, 10) for k, _ in kinds]
        up = lambda k, lo=0, hi=8: half(100 * (S(k, a) / S(k, b) - 1), lo, hi); z['wage'] = up('Llab', 0, 12); z['qlb_up'] = up('Lqlb'); z['ovh_up'] = up('Lovh'); job = lambda u, w: one("SELECT SUM(total_cost_inr)/COUNT(*) FROM maintenance_orders WHERE order_type IN ('BREAKDOWN','PREVENTIVE') AND date(finished_at) BETWEEN ? AND ?", u, w); z['mnt_up'] = half(100 * (job(A, B) / job(A0, B0) - 1), 0, 8)
        # season, working days, the two halves of the production plan
        two = C[-24:]; w = [total(n.L('t' + p, m) for p in P for m in two if m.month == t.month) for t in months(y, 12)]; w = [x / total(w) for x in w]; z['season'] = [.25 * w[i - 1] + .5 * w[i] + .25 * w[(i + 1) % 12] for i in range(12)]; cal = {}
        for d, t in q("SELECT date(calendar_date), day_type FROM calendar"): d = day(d); cal.setdefault((d.month, d.year), {}).setdefault(t, 0); cal[d.month, d.year][t] += 1
        z['days'], z['off'] = [], []
        for t in months(y, 12):
            full = [v for (mo, yr), v in sorted(cal.items(), key=lambda k: -k[0][1]) if mo == t.month and sum(v.values()) == calendar.monthrange(yr, mo)[1]][:1]; h = full[0] if full else {}; sun = sum(dt.date(t.year, t.month, i).weekday() == 6 for i in range(1, month_end(t).day + 1)); lost = h.get('HOLIDAY', 0) + h.get('SHUTDOWN', 0); z['days'].append(month_end(t).day - sun - lost); z['off'].append(lost)
        # plant
        ba = n.base(); pk = total(n.m('packed', m) for m in a); z['yield'], z['rejects'] = V('yld'), V('rejp'); z['size'] = [one('SELECT batch_size_tablets FROM products WHERE product_id=?', p) / LAKH for p in P]; z['pack_h'] = ba['hours'] if ba['room'] else n.packing(a[0], month_end(a[-1])) and [x[0] / x[1] for x in n.packing(a[0], month_end(a[-1])).values()]; wd = max(1, one("SELECT COUNT(*) FROM calendar WHERE day_type='WORKING' AND date(calendar_date) BETWEEN ? AND ?", A, B)); z['load'] = {k: (u / pk, o / wd) for k, _, u, o in n.load(a[0], month_end(a[-1]))}
        # material: how much one lakh packed tablets of each product took, and the latest price paid
        z['mat'] = []; made = {p: total(n.m(p, m) for m in a) for p in P}
        for i, t, k, u, lead in q("SELECT material_id, material_name, material_type, unit, standard_lead_time_days FROM materials ORDER BY material_id"):
            use = dict(q("SELECT product_id, SUM(quantity) FROM material_consumption JOIN batches USING(batch_id) WHERE material_id=? AND date(issued_at) BETWEEN ? AND ? GROUP BY 1", i, A, B)); pr = one("SELECT SUM(received_qty*unit_price_inr)/SUM(received_qty) FROM purchase_orders WHERE material_id=? AND date(received_date) BETWEEN ? AND ?", i, six[0].isoformat(), B) or one("SELECT base_price_inr FROM materials WHERE material_id=?", i); z['mat'].append((t, 0 if k == 'API' else 2 if k == 'PACKAGING' else 1, u, lead, pr, [float(use.get(p) or 0) / made[p] for p in P]))
        # people, energy, repairs
        z['people'] = q("SELECT department, COUNT(*) FROM employees GROUP BY 1 ORDER BY 2 DESC") if q("SELECT 1 FROM sqlite_master WHERE name='employees'") else q("SELECT department, CAST(ROUND(COUNT(*)*1.0/COUNT(DISTINCT work_date)) AS INT) FROM shift_attendance GROUP BY 1 ORDER BY 2 DESC"); z['wages'] = S('Llab', six) / 6; z['power'] = []
        for t, u in (('GRID ELECTRICITY', 'kWh'), ('NATURAL GAS', 'SCM'), ('RAW WATER', 'KL'), ('DIESEL', 'Ltr')):
            r = {day(d): (float(c or 0), float(i or 0)) for d, c, i in q("SELECT date(usage_date,'start of month'), SUM(consumption), SUM(cost_inr) FROM utility_consumption WHERE utility_type=? GROUP BY 1", t)}; x = [n.m('packed', m) for m in C[1:]]; v = [r.get(m, (0, 0))[0] for m in C[1:]]; mx, mv = st.mean(x), st.mean(v[-12:]); sl = max(0.0, total((i - mx) * (j - st.mean(v)) for i, j in zip(x, v)) / total((i - mx) ** 2 for i in x)); m12 = st.mean(x[-12:]); rate = lambda ms: total(r[m][1] for m in ms if m in r) / max(1, total(r[m][0] for m in ms if m in r)); z['power'].append((t.replace('GRID ', '').title(), u, max(0.0, mv - sl * m12), min(sl, mv / m12), rate(six), half(100 * (rate(a) / rate(b) - 1), 0, 8)))
        z['fix'] = dict((t, x / LAKH) for t, x in q("SELECT order_type, SUM(total_cost_inr) FROM maintenance_orders WHERE date(finished_at) BETWEEN ? AND ? GROUP BY 1", A, B)); z['qlb'], z['ovh'], z['dep'] = S('Lqlb', a) / 12, S('Lovh', six) / 6, n.line(C[-1])[3]; z['mkt'] = total(n.m('jms', m) for m in a) / 12 if n.has_sales else 0.0
        # cash
        z['gst'] = ba['gst']; bill = total(z['ltm']['qty'][i] * z['ltm']['price'][i] / 1000 for i in range(5)) * z['gst']; stock = lambda k: st.mean(n.v(k, month_end(m), month_end(m)) for m in a); z['collect'] = ba['owed'] / bill * 365; z['rm_days'] = stock('srm') / total(n.m('rm', m) + n.m('pm', m) for m in a) * 365; z['fg_days'] = stock('sfq') / total(z['ltm']['qty']) * 365; z['pay'] = ba['due'] / ba['bought'] * 365; z['fg'] = n.v('sfq', month_end(C[-1]), month_end(C[-1]))
        z['fg_open'] = z['fg']; z['seg'] = q(f"SELECT segment, SUM(revenue_inr) FROM dispatches JOIN customers USING(customer_id) WHERE date(dispatch_date) BETWEEN ? AND ? GROUP BY 1 ORDER BY 2 DESC", A, B); z['last_plan'] = (total(float(x) for x, in q('SELECT budget_revenue_inr FROM sales_budget WHERE date(month_start) BETWEEN ? AND ?', y2[0].isoformat(), y2[-1].isoformat())) / LAKH if q("SELECT 1 FROM sqlite_master WHERE name='sales_budget'") else 0, total(float(x) for x, in q('SELECT budget_tablets FROM sales_budget WHERE date(month_start) BETWEEN ? AND ?', y2[0].isoformat(), y2[-1].isoformat())) / LAKH if q("SELECT 1 FROM sqlite_master WHERE name='sales_budget'") else 0)
        s.supplier(z, a, A, B); s.z = z; return z
    def supplier(s, z, a, A, B):
        """The supplier whose coarse lots fail most: how many failures would go, and what the other supplier's price adds. And the customer who pays latest."""
        n = s.n; q = n.q; r = q("""SELECT l.supplier_id, COUNT(DISTINCT b.batch_id), COUNT(DISTINCT CASE WHEN b.batch_status='REJECTED' THEN b.batch_id END) FROM batches b JOIN material_consumption m USING(batch_id) JOIN material_lots l USING(material_lot_id) JOIN materials x ON x.material_id=l.material_id
            WHERE x.material_type='API' AND date(b.qa_decision_at) BETWEEN ? AND ? GROUP BY 1""", A, B); w = max(r, key=lambda x: x[2] / x[1]); rest = [x for x in r if x[0] != w[0]]; good = sum(x[2] for x in rest) / max(1, sum(x[1] for x in rest)); allr = float(q("SELECT COUNT(*) FROM batches WHERE batch_status='REJECTED' AND date(qa_decision_at) BETWEEN ? AND ?", A, B)[0][0] or 1)
        coarse = q("""SELECT COUNT(DISTINCT b.batch_id), COUNT(DISTINCT CASE WHEN b.batch_status='REJECTED' THEN b.batch_id END) FROM batches b JOIN material_consumption m USING(batch_id) JOIN material_lots l USING(material_lot_id) WHERE l.supplier_id=? AND l.api_d90_micron>120 AND date(b.qa_decision_at) BETWEEN ? AND ?""", w[0], A, B)[0]
        p = q("""SELECT material_id, SUM(CASE WHEN o.supplier_id=?1 THEN received_qty*unit_price_inr END), SUM(CASE WHEN o.supplier_id=?1 THEN received_qty*unit_price_inr END)/SUM(CASE WHEN o.supplier_id=?1 THEN received_qty END), SUM(CASE WHEN o.supplier_id<>?1 THEN received_qty*unit_price_inr END)/SUM(CASE WHEN o.supplier_id<>?1 THEN received_qty END)
            FROM purchase_orders o JOIN materials USING(material_id) WHERE material_type='API' AND date(received_date) BETWEEN ?2 AND ?3 GROUP BY 1""", w[0], A, B); spent = total(x[1] or 0 for x in p); extra = total((x[1] or 0) * (x[3] / x[2] - 1) for x in p if x[2] and x[3]); api = float(q("SELECT SUM(received_qty*unit_price_inr) FROM purchase_orders JOIN materials USING(material_id) WHERE material_type='API' AND date(received_date) BETWEEN ? AND ?", A, B)[0][0] or 1); lots = q("SELECT COALESCE(SUM(CASE WHEN api_d90_micron>120 THEN received_qty*unit_price_inr END)/SUM(received_qty*unit_price_inr),1) FROM material_lots WHERE supplier_id=? AND api_d90_micron IS NOT NULL AND date(received_date) BETWEEN ? AND ?", w[0], A, B)[0][0]
        z['switch'] = dict(name=w[0], cut=max(0.0, (coarse[1] - coarse[0] * good) / allr), extra=max(0.0, extra / api * float(lots or 1)), fail=w[2] / w[1], good=good); t = s.home / 'ml' / 'lab' / 'twin_result.json'; t = t if t.exists() else Path(__file__).parent.parent / 'ml' / 'lab' / 'twin_result.json'; ways = {x['way']: x for x in json.loads(t.read_text(encoding='utf-8'))['ways']} if t.exists() else {}; f0 = ways.get('as today', {}).get('failed') or 1; z['stop'] = -ways.get('power stop', {}).get('failed_change', 0) / f0; z['mix'] = -ways.get('lot mixing', {}).get('failed_change', 0) / f0
        z['slow'] = None
        if n.has_sales:
            n.cash_facts(); c = n.asof.toordinal(); late = {}; bill = {}
            for _, k, i, d, e, g, _ in n.inv:
                if i > c - 365: bill[k] = bill.get(k, 0) + g
                if e and e > c - 365: late.setdefault(k, []).append(e - d)
            k = max(late, key=lambda k: st.mean(late[k]) * bill.get(k, 0)); z['slow'] = (D.WHO[k], st.mean(late[k]), max(0.0, st.mean(late[k]) - 5) * bill[k] / total(bill.values()))

    # ------------------------------------------------------------ the workbook
    SHEETS = [('Summary', 'SUMMARY'), ('Assumptions', 'ASSUMPTIONS'), ('Initiatives', 'INITIATIVES'), ('Key Matrix', 'KEY MATRIX'), ('Sales Plan', 'SALES PLAN'), ('Production Plan', 'PRODUCTION PLAN'), ('Material Plan', 'MATERIAL PLAN'), ('Manpower', 'MANPOWER'), ('Cost Plan', 'COST PLAN'), ('P&L', 'PROFIT & LOSS'), ('Cash Flow', 'CASH FLOW'), ('Capex', 'CAPEX'), ('Targets', 'TARGETS BY QUARTER'), ('Risks', 'RISKS')]
    def pages(s, b):
        wide = [33, 13, 11, 11] + [9.3] * 12 + [12]; W_ = {'Summary': [31, 14, 14, 14, 14, 13, 3, 22, 13, 13, 13, 13], 'Assumptions': [37, 15, 15, 12, 15, 12, 44], 'Initiatives': [48, 16, 15, 14, 13, 13, 14, 15, 15, 15], 'Key Matrix': [15, 30, 14, 11, 11] + [9] * 12 + [10] * 4 + [12, 10], 'Manpower': [26, 13, 14, 13, 16, 16, 16], 'Capex': [36, 18, 13, 13, 12, 44], 'Targets': [14, 30, 11, 10, 11, 11, 12, 10, 10, 10, 10, 12, 14], 'Risks': [33, 22, 16, 16, 16]}
        s.p = {n: Sheet(b, n, f'AOP {fy(s.year)} - {t}', W_.get(n, wide), 'INR Lakh') for n, t in s.SHEETS}; s.b = b
        for n, c in (('Summary', '#5B2C83'), ('Assumptions', '#FFC000'), ('Initiatives', '#FFC000'), ('Capex', '#FFC000'), ('Manpower', '#FFC000')): s.p[n].w.set_tab_color(c)
    def old_typing(s):
        """The yellow cells of the file that is there now, by sheet and cell."""
        p = s.dir / s.file; s.typed = {}
        if p.exists():
            import openpyxl; w = openpyxl.load_workbook(p, data_only=True)
            if w.properties.keywords == f'layout {s.VERSION}': s.typed = {(q.title, c.row - 1, c.column - 1): c.value for q in w for r in q.iter_rows() for c in r if c.value is not None}; s.seen = True
    def yellow(s, sheet, r, c, default=None, d=1, **k):
        """A cell for typing. What a person typed stays; the default is only for a new file."""
        p = s.p[sheet]; v = s.typed.get((sheet, r, c)) if s.typed else default; v = day(v) if isinstance(v, (dt.datetime, dt.date)) else v; p.yellow(r, c, v, d, **k); s.mine[f'{sheet}!{L(c)}{r + 1}'] = str(v) if v is not None else ''; return p.at(r, c, v)

    def assumptions(s):
        p = s.p['Assumptions']; z = s.z; w = p.w; r = 3; p.w.set_row(1, 20); head = lambda t: (p.bar(r, 0, 6, t), r + 1)[1]; p.text(r, 0, 'Status', bold=True); p.w.merge_range(r, 1, r, 3, '', p.F()); s.status = s.yellow('Assumptions', r, 4, 'Draft', align='center', bold=True); w.data_validation(r, 4, r, 4, dict(validate='list', source=['Draft', 'Approved'])); p.when(r, 4, r, 4, f'$E${r + 1}="Approved"', bg_color='#92D050'); r += 1; p.text(r, 0, 'Approved by', bold=True); p.w.merge_range(r, 1, r, 3, '', p.F()); s.by = s.yellow('Assumptions', r, 4, None, align='left', num_format='@'); r += 1; p.w.set_row(r, 6); r += 1
        p.th(r, 0, ['Assumption', 'Unit', 'Last 12 Months', 'Trend', 'Your Number', 'Used', 'Trend from'], 22); r += 1; U = s.U = {}; first = r
        def one(k, name, unit, now, trend, why, d=1, dn=1):
            nonlocal r; p.w.set_row(r, 18); p.text(r, 0, name); p.text(r, 1, unit, align='center', indent=0, font_color=GREY); p.v(r, 2, now, dn, font_color=GREY); t = p.v(r, 3, trend, d); y = s.yellow('Assumptions', r, 4, None, d); U[k] = p.x(r, 5, X(f'IF({y.t}="",{t.t},{y.t})', trend if y.v in (None, '') else float(y.v)), d, bold=True); p.text(r, 6, why, font_color=GREY); r += 1
        yr = 'Last 12 months against the 12 before'; r = head('VOLUME')
        for i, (q, t) in enumerate(PRODUCT): one('v' + q, t, '% growth', z['ltm']['qty'][i], z['vol'][i], 'Own growth and plant growth, half each', dn=0)
        r = head('SELLING PRICE')
        for i, (q, t) in enumerate(PRODUCT): one('p' + q, t, '% change', z['ltm']['price'][i], z['pri'][i], yr, dn=0)
        r = head('MATERIAL PRICE')
        for i, t in enumerate(['API', 'Other Raw Material', 'Packing Material']): one(f'm{i}', t, '% change', None, z['inf'][i], yr + ', from today\'s prices')
        r = head('PLANT'); one('yld', 'Batch Yield', '%', z['yield'], round(z['yield'], 2), 'Last 12 months', 2, 2); one('rej', 'Batches Rejected, before Initiatives', '%', z['rejects'], round(z['rejects'], 2), 'Last 12 months', 2, 2); one('fgd', 'Finished Goods Stock at Year End', 'days', z['fg_days'], round(z['fg_days']), 'Average of the last 12 months', 0, 0); one('lev', 'Level Production', '% of plan', None, 50, 'The rest follows the sales of the month', 0)
        r = head('COST'); one('wage', 'Salaries', '% change', z['wages'] * 12, z['wage'], yr, dn=0)
        for i, (t, u, _, _, rate, up) in enumerate(z['power']): one(f'e{i}', t, '% change', rate, up, yr + f', INR per {u}', dn=2)
        one('mnt', 'Repairs & Maintenance', '% change', total(z['fix'].values()), z['mnt_up'], 'Cost of one job, ' + yr[0].lower() + yr[1:], dn=0); one('qlb', 'Quality & Laboratory', '% change', z['qlb'] * 12, z['qlb_up'], yr + ', at most 8', dn=0); one('ovh', 'Factory Overhead', '% change', z['ovh'] * 12, z['ovh_up'], yr, dn=0); one('mkt', 'Marketing', '% change', z['mkt'] * 12, 5.0, 'Set by hand', dn=0)
        r = head('CASH'); one('col', 'Customers Pay after', 'days', z['collect'], round(z['collect']), 'Average of the last 12 months', 0, 0); one('rmd', 'Material Stock', 'days', z['rm_days'], round(z['rm_days']), 'Average of the last 12 months', 0, 0); one('sup', 'Suppliers Paid after', 'days', z['pay'], round(z['pay']), 'Average of the last 12 months', 0, 0); one('cash', f'Bank Balance on {s.year:%d %b %Y}', 'INR Lakh', None, 0, 'Not in the plant data', 1)
        w.data_validation(first, 4, r - 1, 4, dict(validate='decimal', criteria='between', minimum=-100, maximum=100000, error_title='Number', error_message='Type a number, or leave it empty to use the trend', ignore_blank=True)); p.when(first, 4, r - 1, 4, f'AND(ISNUMBER(E{first + 1}),ISNUMBER(D{first + 1}))', bg_color='#FFD966', bold=True); p.when(first, 5, r - 1, 5, f'AND(ISNUMBER(E{first + 1}),F{first + 1}<>D{first + 1})', bg_color='#FFD966'); w.freeze_panes(7, 1); w.set_selection(first + 1, 4, first + 1, 4)
    def initiatives(s):
        """What each action would change, how much of it the plan counts, and from which month."""
        p = s.p['Initiatives']; z = s.z; w = p.w; ms = months(s.year, 12); jul = back(s.year, -3); sw = z['switch']; p.th(3, 0, ['Initiative', 'Owner', 'In the Plan', 'Starts', 'Share\nCounted', 'Rejected\nBatches', 'API Cost', 'Customers\nPay Sooner,\nDays', 'Worth a Year,\nif It Works', 'In the Plan,\nINR Lakh'], 46)
        I = [('Stop granulation before 33.5 kW', 'Production', 'Yes', 50, z['stop'], 0, 0), ('Mix coarse lots with fine ones', 'Production', 'Yes', 50, z['mix'], 0, 0), (f"Buy the coarse lots of {sw['name']} from the other supplier", 'Purchasing', 'No', 50, sw['cut'], sw['extra'], 0)]
        if z['slow'] and z['slow'][2] > .2: I.append((f"Get {z['slow'][0]} to pay within 5 days of the due day", 'Finance', 'Yes', 50, 0, 0, z['slow'][2]))
        s.I = []; r = 4
        for t, o, y, sh, cut, extra, sooner in I:
            w.set_row(r, 22); p.text(r, 0, t, bold=True); p.text(r, 1, o); a = s.yellow('Initiatives', r, 2, y, align='center'); b_ = s.yellow('Initiatives', r, 3, jul, align='center', num_format='mmm-yy'); c = s.yellow('Initiatives', r, 4, sh / 100, num_format='0%'); e = p.v(r, 5, -cut if cut else None, nf='0%;-0%;"-"'); f = p.v(r, 6, extra if extra else None, nf='+0.0%;-0.0%;"-"'); g = p.v(r, 7, sooner if sooner else None, 1); s.I.append(dict(row=r, yes=a, start=b_, share=c, cut=e, extra=f, sooner=g)); r += 1
        w.data_validation(4, 2, r - 1, 2, dict(validate='list', source=['Yes', 'No'])); w.data_validation(4, 3, r - 1, 3, dict(validate='list', source=f"='Sales Plan'!${L(C0)}$4:${L(C0 + 11)}$4")); w.data_validation(4, 4, r - 1, 4, dict(validate='decimal', criteria='between', minimum=0, maximum=1, error_message='Type a share between 0% and 100%')); p.when(4, 2, r - 1, 2, '$C5="Yes"', bg_color=GOOD, bold=True); p.when(4, 0, r - 1, 1, '$C5<>"Yes"', font_color='#808080'); s.irow = r
        # how much of each counts in each month
        r += 2; s.on_at = r; p.bar(r, 0, 9, 'SHARE COUNTED BY MONTH'); w.set_row(r, 19); s.on = []
        for i, d in enumerate(ms): r2 = r + 1 + i; p.w.write_datetime(r2, 0, excel(d), p.F(num_format='mmm-yy', align='left', indent=1)); s.on.append([p.x(r2, 1 + j, X(f"IF(AND({q['yes'].t}=\"Yes\",$A{r2 + 1}>={q['start'].t}),{q['share'].t},0)", float(q['share'].v or 0) if str(q['yes'].v) == 'Yes' and q['start'].v and d >= day(q['start'].v) else 0.0), nf='0%;-0%;"-"') for j, q in enumerate(s.I)])
        w.freeze_panes(4, 1)
    def capex(s):
        p = s.p['Capex']; w = p.w; p.th(3, 0, ['Item', 'Area', 'INR Lakh', 'Month', 'Life, Years', 'Reason'], 22); ms = months(s.year, 12); s.cap = []; r = 4
        for i in range(12): w.set_row(r, 19); s.yellow('Capex', r, 0, align='left', indent=1, num_format='@'); s.yellow('Capex', r, 1, align='left', indent=1, num_format='@'); a = s.yellow('Capex', r, 2); m = s.yellow('Capex', r, 3, align='center', num_format='mmm-yy'); y = s.yellow('Capex', r, 4, d=0); s.yellow('Capex', r, 5, align='left', indent=1, num_format='@'); s.cap.append((a, m, y)); r += 1
        p.text(r, 0, 'Total', bold=True, bg_color=PALE); p.text(r, 1, '', bg_color=PALE); p.x(r, 2, SUM(c[0] for c in s.cap), bold=True, bg_color=PALE); [p.text(r, c, '', bg_color=PALE) for c in (3, 4, 5)]; w.data_validation(4, 3, r - 1, 3, dict(validate='list', source=f"='Sales Plan'!${L(C0)}$4:${L(C0 + 11)}$4")); w.data_validation(4, 4, r - 1, 4, dict(validate='integer', criteria='between', minimum=1, maximum=40, error_message='Type the life in years, 1 to 40', ignore_blank=True)); p.when(4, 2, r - 1, 4, 'AND($C5<>"",OR($D5="",$E5=""))', bg_color=BAD); w.freeze_panes(4, 0); s.cap_row = (5, 16)
    def sales(s):
        p = s.p['Sales Plan']; z = s.z; U = s.U; p.months(s.year, 'QUANTITY, LAKH TABLETS'); r = 4; o = [z['qty'][q] for q in P]; tot = [total(x[i] for x in o) for i in (0, 1)]; q_ = s.q = []; s.qy = []; s.qo = []; sr = 4 + 6 + 1 + 6 + 1 + 6 + 1 + len(z['seg'])
        p.bar(sr, 0, CY, 'SEASON'); s.season, one, _ = p.line(sr + 1, 'Share of the Year', '%', z['season'], 'sum', nf='0.0%', font_color=GREY)
        for i, (k, t) in enumerate(PRODUCT): yo = p.at(r, 3, o[i][1]); m, y, _ = p.line(r, t, 'Lakh Tab', [yo * (1 + U['v' + k] / 100) * c for c in s.season], 'sum', o[i], 1); q_.append(m); s.qy.append(y); s.qo.append(yo); r += 1
        s.Q, s.Qy, s.Qo = p.line(r, 'Total Quantity', 'Lakh Tab', [SUM(x[j] for x in q_) for j in range(12)], 'sum', tuple(X(f'SUM({L(c)}5:{L(c)}9)', tot[c - 2]) for c in (2, 3)), 1, key=True); r += 1; p.bar(r, 0, CY, 'SELLING PRICE, INR PER 1000 TABLETS'); r += 1; s.pr = []; s.po = []
        for i, (k, t) in enumerate(PRODUCT): pr = [z['rev'][k][j] / o[i][j] * 1000 for j in (0, 1)]; po = p.at(r, 3, pr[1]); cell = [po * (1 + U['p' + k] / 100)] * 12; m, y, _ = p.line(r, t, 'INR', cell, po * (1 + U['p' + k] / 100), pr, 0); s.pr.append(m); s.po.append(po); r += 1
        pr_row = r; r += 1; p.bar(r, 0, CY, 'REVENUE, INR LAKH'); r += 1; R = []; s.ry = []; r0 = r
        for i, (k, t) in enumerate(PRODUCT): m, y, _ = p.line(r, t, 'INR Lakh', [a * b / 1000 for a, b in zip(q_[i], s.pr[i])], 'sum', z['rev'][k], 1); R.append(m); s.ry.append(y); r += 1
        rt = [total(z['rev'][k][j] for k in P) for j in (0, 1)]; s.R, s.Ry, s.Ro = p.line(r, 'Total Revenue', 'INR Lakh', [SUM(x[j] for x in R) for j in range(12)], 'sum', tuple(X(f'SUM({L(c)}{r0 + 1}:{L(c)}{r})', rt[c - 2]) for c in (2, 3)), 1, key=2); p.line(pr_row, 'Average Price', 'INR', [a / b * 1000 for a, b in zip(s.R, s.Q)], s.Ry / s.Qy * 1000, (s.Ro[0] / s.Qo[0] * 1000, s.Ro[1] / s.Qo[1] * 1000), 0, key=True); r += 1; p.bar(r, 0, CY, 'REVENUE BY CUSTOMER GROUP, INR LAKH, AT THE SHARES OF THE LAST 12 MONTHS'); r += 1; al = total(x for _, x in z['seg'])
        for t, x in z['seg']: p.line(r, t.title(), 'INR Lakh', [c * round(x / al, 6) for c in s.R], 'sum', d=1); r += 1
        p.heat(4, C0, 8, C0 + 11, False); p.heat(r0, C0, r0 + 4, C0 + 11, False)
    def production(s):
        p = s.p['Production Plan']; z = s.z; U = s.U; p.months(s.year, 'WORKING DAYS AND STOCK', False); r = 4; ms = months(s.year, 12); dm = [month_end(m).day for m in ms]; s.wd, wy, _ = p.line(r, 'Working Days', 'Days', z['days'], 'sum', d=0); p.line(r + 1, 'Holidays and Shutdown', 'Days', z['off'], 'sum', d=0, font_color=GREY); r += 2; row = r                      # opening, good, sales, closing, days
        target = U['fgd'] / 365 * s.Qy; op0 = p.at(row, 2, z['fg_open']); need = s.Qy + target - op0; good = []; closing = []
        p.v(row, 2, z['fg_open'], 0, font_color=GREY)
        for j in range(12): good.append(need * (U['lev'] / 100 * s.wd[j] / wy + (1 - U['lev'] / 100) * s.season[j]))
        G, s.Gy, _ = p.line(row + 1, 'Good Tablets Made', 'Lakh Tab', good, 'sum', d=0, key=True); s.G = G; S_, _, _ = p.line(row + 2, 'Sold', 'Lakh Tab', s.Q, 'sum', d=0); open_ = [p.at(row, C0 + j, None) for j in range(12)]; run = z['fg_open']; vals = []
        for j in range(12): vals.append(run); run += G[j].v - S_[j].v
        for j in range(12): open_[j].v = vals[j]
        s.cl, _, _ = p.line(row + 3, 'Closing Stock', 'Lakh Tab', [open_[j] + G[j] - S_[j] for j in range(12)], X(f'{L(C0 + 11)}{row + 4}', run), d=0); p.line(row, 'Opening Stock', 'Lakh Tab', [X(f'{L(2)}{row + 1}', z['fg_open'])] + s.cl[:-1], X(f'{L(C0)}{row + 1}', z['fg_open']), (z['fg_open'], None), d=0); s.op = open_
        nxt = s.Q[1:] + s.Q[:1]; nd = dm[1:] + dm[:1]; s.sd, _, _ = p.line(row + 4, 'Days of Stock', 'Days', [s.cl[j] / nxt[j] * nd[j] for j in range(12)], None, d=0); p.when(row + 4, C0, row + 4, C0 + 11, f'{L(C0)}{row + 5}<10', bg_color=BAD, font_color='#9C0006', bold=True); p.when(row + 4, C0, row + 4, C0 + 11, f'{L(C0)}{row + 5}<15', bg_color=AMBER); r = row + 5
        p.bar(r, 0, CY, 'BATCHES'); r += 1; f = []
        for j in range(12):
            e = U['rej'] / 100
            for i, q in enumerate(s.I):
                if q['cut'].v: e = e * (1 + q['cut'] * s.on[j][i])
            f.append(e)
        s.rj, _, _ = p.line(r, 'Batches Rejected', '%', f, None, nf='0.00%'); rj_row = r; r += 1; s.T, s.Ty, _ = p.line(r, 'Tablets Packed', 'Lakh Tab', [a / (1 - b) for a, b in zip(G, s.rj)], 'sum', (z['add']['packed'][0], z['add']['packed'][1]), 0, key=True); s.packed_old = z['add']['packed']; r += 1; first = r; s.bt = []; s.mix = [s.qy[i] / s.Qy for i in range(5)]
        for i, (k, t) in enumerate(PRODUCT): m, y, _ = p.line(r, t, 'Batches', [s.T[j] * s.mix[i] / (z['size'][i] * (U['yld'] / 100)) for j in range(12)], 'sum', d=0); s.bt.append((m, y)); r += 1
        s.B, s.By, _ = p.line(r, 'Total Batches', 'Batches', [SUM(x[0][j] for x in s.bt) for j in range(12)], 'sum', z['add']['bpk'], 0, key=True); r += 1; s.Rb, s.Rby, _ = p.line(r, 'Of which Rejected', 'Batches', [a * b for a, b in zip(s.B, s.rj)], 'sum', z['add']['rej'], 1); r += 1; p.x(rj_row, CY, s.Rby / s.By, nf='0.00%', bold=True); s.rjy = p.at(rj_row, CY, s.Rby.v / s.By.v)
        p.bar(r, 0, CY, 'LOAD ON THE MACHINES'); r += 1; s.ld = {}; l0 = r
        for k in ('PACKAGING', 'COMPRESSION', 'COATING'):
            if k not in z['load']: continue
            u, o = z['load'][k]; h = total(a * b for a, b in zip(z['pack_h'], [m.v for m in s.mix])) if k == 'PACKAGING' else u; need_h = X('(' + '+'.join(f'{x.t}*{round(q, 6)}' for x, q in zip(s.mix, z['pack_h'])) + ')', h) if k == 'PACKAGING' else X.of(round(u, 6)); s.ld[k] = p.line(r, {'PACKAGING': 'Packing Lines', 'COMPRESSION': 'Tablet Presses', 'COATING': 'Coaters'}[k], '% of hours', [s.T[j] * need_h / (s.wd[j] * round(o, 4)) for j in range(12)], s.Ty * need_h / (wy * round(o, 4)), nf='0%'); r += 1
        if r > l0: lim = s.n.set['packing_load_limit_pct'] / 100; p.when(l0, C0, r - 1, CY, f'{L(C0)}{l0 + 1}>1', bg_color='#F4B183', font_color='#9C0006', bold=True); p.when(l0, C0, r - 1, CY, f'{L(C0)}{l0 + 1}>{lim}', bg_color=AMBER); p.heat(l0, C0, r - 1, C0 + 11)
        s.dm = dm
    def material(s):
        p = s.p['Material Plan']; z = s.z; U = s.U; p.months(s.year, 'MATERIAL FOR PRODUCTION, INR LAKH', False); kinds = ['API', 'Other Raw Material', 'Packing Material']; top = 4 + 5 + 1; n = len(z['mat']); adj = X.of(round(z['yield'], 6)) / U['yld']; s.my = {}
        # by material, for the year
        p.bar(top, 0, 9, 'BY MATERIAL, FOR THE YEAR'); p.th(top + 1, 0, ['Material', 'Unit', 'Quantity', 'Price Today', 'Plan Price', 'INR Lakh', 'Share', 'Lead Days', 'First Order\nfor April'], 32); r = top + 2; r0 = r; val = []; share = p.w; d = s.hid; order = sorted(range(n), key=lambda i: (z['mat'][i][1], -z['mat'][i][4] * total(a * b.v for a, b in zip(z['mat'][i][5], s.qy)))); d.write_row(0, 0, ['Use for one lakh packed tablets'] + [t for _, t in PRODUCT], s.b.F(bold=True, bg_color=HEAD, font_color=INK, text_wrap=True)); sums = {}
        for w_, i in enumerate(order):
            t, k, u, lead, price, use = z['mat'][i]; d.write(w_ + 1, 0, t, s.b.F()); d.write_row(w_ + 1, 1, [round(x, 8) for x in use], s.b.F(num_format='#,##0.0000')); ue = [X(f'«Use»{L(c + 1)}{w_ + 2}', round(x, 8)) for c, x in enumerate(use)]; mixr = [x for x in s.mix]; q = X('(' + '+'.join(f'{a.t}*{b.w(2)}' for a, b in zip(ue, mixr)) + ')', total(a.v * b.v for a, b in zip(ue, mixr))) * s.Ty * adj
            p.w.set_row(r, 17); p.text(r, 0, t); p.text(r, 1, {'kg': 'Kg', 'EA': 'Nos'}.get(u, u), align='center', indent=0, font_color=GREY); a = p.x(r, 2, q, 0); b_ = p.v(r, 3, round(price, 4), 2); c = p.x(r, 4, b_ * (1 + U[f'm{k}'] / 100), 2); v = p.x(r, 5, a * c / LAKH, 1, bold=True); p.n(r, 7, lead, 0); p.date(r, 8, s.year - dt.timedelta(int(lead) + int(round(U['rmd'].v / 2)))); val.append((k, v)); sums.setdefault(k, []).append(v); r += 1
        p.w.set_row(r, 18); p.text(r, 0, 'Total', bold=True, bg_color=PALE); [p.text(r, c, '', bg_color=PALE) for c in (1, 2, 3, 4, 7, 8)]; T = p.x(r, 5, SUM(v for _, v in val), 1, bold=True, bg_color=PALE); p.x(r, 6, SUM(p.at(q, 6, v.v / T.v) for q, (_, v) in enumerate(val, r0)), nf='0%', bold=True, bg_color=PALE)
        for q, (_, v) in enumerate(val, r0): p.x(q, 6, v / T, nf='0.0%')
        p.bars(r0, 5, r - 1, 5); p.when(r0, 8, r - 1, 8, f'I{r0 + 1}<={serial(s.n.asof) + 30}', bg_color=AMBER)
        # by month: the product mix is the same every month, so a month takes its share of the tablets packed
        s.k = []
        for i, t in enumerate(kinds):
            y = SUM(sums[i]); cells = []
            for j in range(12):
                e = y * s.T[j] / s.Ty
                if i == 0:
                    for g, q in enumerate(s.I):
                        if q['extra'].v: e = e * (1 + q['extra'] * s.on[j][g])
                cells.append(e)
            s.k.append(p.line(4 + i, t, 'INR Lakh', cells, 'sum')[:2])
        s.M, s.My, _ = p.line(7, 'Total Material', 'INR Lakh', [SUM(x[0][j] for x in s.k) for j in range(12)], 'sum', key=True); s.unit = p.line(8, 'Material in 1000 Good Tablets', 'INR', [a / b * 1000 for a, b in zip(s.M, s.G)], s.My / s.Gy * 1000, d=1)[1]
        p.w.set_row(9, 8)
    def manpower(s):
        p = s.p['Manpower']; z = s.z; U = s.U; heads = sum(x for _, x in z['people']); p.th(3, 0, ['Department', 'People Today', 'Change', 'Plan People', 'Cost a Person\na Month, INR', 'Plan Cost\na Month', f'Plan Cost\n{fy(s.year)}'], 34); r = 4; rate = X.of(round(z['wages'] / heads * LAKH, 2)) * (1 + U['wage'] / 100); a, b, c = [], [], []; s.heads0 = heads
        for t, x in z['people']: p.w.set_row(r, 20); p.text(r, 0, t); now = p.v(r, 1, x, 0); ch = s.yellow('Manpower', r, 2, None, 0); h = p.x(r, 3, now + X(f'N({ch.t})', ch.v or 0), 0, bold=True); k = p.x(r, 4, rate, 0); m = p.x(r, 5, h * k / LAKH, 2); a.append(h); b.append(m); c.append(p.x(r, 6, m * 12, 1)); r += 1
        p.w.set_row(r, 20); g = dict(bold=True, bg_color=PALE); p.text(r, 0, 'Total', **g); p.x(r, 1, SUM(p.at(4 + i, 1, x) for i, (_, x) in enumerate(z['people'])), 0, **g); p.x(r, 2, X(f'SUM(C5:C{r})', total(h.v for h in a) - heads), 0, **g); s.heads = p.x(r, 3, SUM(a), 0, **g); s.lab = p.x(r, 5, SUM(b), 2, **g); s.laby = p.x(r, 6, SUM(c), 1, **g); p.x(r, 4, s.lab / s.heads * LAKH, 0, **g); p.bars(4, 6, r - 1, 6); p.when(4, 2, r - 1, 2, 'AND(ISNUMBER($C5),$C5<>0)', bg_color='#FFD966', bold=True); p.w.data_validation(4, 2, r - 1, 2, dict(validate='integer', criteria='between', minimum=-200, maximum=500, error_message='Type a whole number, such as 2 or -1', ignore_blank=True)); r += 2
        p.th(r, 0, ['Output', '', fy(back(s.year, 12)), fy(s.year), 'Change'], 20); r += 1; x = z['add']['packed'][1] / heads; y = s.Ty / s.heads; p.w.set_row(r, 20); p.text(r, 0, 'Tablets Packed per Person'); p.text(r, 1, 'Lakh Tab', align='center', indent=0, font_color=GREY); o = p.v(r, 2, x, 1); q = p.x(r, 3, y, 1, bold=True); p.x(r, 4, q / o - 1, nf='+0.0%;-0.0%;0.0%'); p.signs(r, 4, r, 4); p.w.freeze_panes(4, 1)
    def cost(s):
        p = s.p['Cost Plan']; z = s.z; U = s.U; p.months(s.year, 'ENERGY'); r = 4; s.e = []; 
        for i, (t, u, fix, var, rate, _) in enumerate(z['power']):
            m, y, _ = p.line(r, f'{t}, Use', u, [X.of(round(fix, 4)) + round(var, 6) * s.T[j] for j in range(12)], 'sum', (z['add']['grd'] if i == 0 else (None, None)), 0, font_color=GREY); c = p.line(r + 1, t, 'INR Lakh', [m[j] * round(rate, 4) * (1 + U[f'e{i}'] / 100) / LAKH for j in range(12)], 'sum', (z['add']['pow'] if i == 0 else (None, None)), 2); s.e.append((m, y, c[0], c[1])); r += 2
        s.kwh = s.e[0][1]; s.E, s.Ey, s.Eo = p.line(r, 'Total Energy', 'INR Lakh', [s.e[0][2][j] + s.e[1][2][j] + s.e[2][2][j] + s.e[3][2][j] for j in range(12)], 'sum', z['old']['Lpf'], 1, key=True); r += 1; p.bar(r, 0, CY, 'REPAIRS AND SERVICE'); r += 1; r0 = r; f = []
        for k, t in (('BREAKDOWN', 'Breakdown Repairs'), ('PREVENTIVE', 'Planned Service'), ('CALIBRATION', 'Calibration')): f.append(p.line(r, t, 'INR Lakh', [X.of(round(z['fix'].get(k, 0) / 12, 6)) * (1 + U['mnt'] / 100)] * 12, 'sum', d=2)); r += 1
        s.F, s.Fy, s.Fo = p.line(r, 'Total Repairs', 'INR Lakh', [SUM(x[0][j] for x in f) for j in range(12)], 'sum', z['old']['Lrp'], 1, key=True); r += 1; p.bar(r, 0, CY, 'PEOPLE AND OTHER COST'); r += 1; s.H = p.line(r, 'Salaries', 'INR Lakh', [s.lab] * 12, 'sum', z['old']['Llab'], 1); r += 1; s.ql = p.line(r, 'Quality & Laboratory', 'INR Lakh', [X.of(round(z['qlb'] * 12, 6)) * (1 + U['qlb'] / 100) * s.B[j] / s.By for j in range(12)], 'sum', z['old']['Lqlb'], 1); r += 1; s.ov = p.line(r, 'Factory Overhead', 'INR Lakh', [X.of(round(z['ovh'], 6)) * (1 + U['ovh'] / 100)] * 12, 'sum', z['old']['Lovh'], 1); r += 1; a, b = s.cap_row; ms = months(s.year, 12); cap = f"SUMPRODUCT((Capex!$D${a}:$D${b}<>\"\")*(Capex!$D${a}:$D${b}<%s)*IFERROR(Capex!$C${a}:$C${b}/Capex!$E${a}:$E${b}/12,0))"
        new = lambda d: total(float(c.v) / float(y.v) / 12 for c, m, y in s.cap if c.v and y.v and m.v and day(m.v) < d); s.De = p.line(r, 'Depreciation', 'INR Lakh', [X(f"{round(z['dep'], 6)}+" + cap % f'{L(C0 + j)}$4', z['dep'] + new(ms[j]), 1) for j in range(12)], 'sum', z['old']['Ldep'], 1); r += 1; s.mk = p.line(r, 'Marketing', 'INR Lakh', [X.of(round(z['mkt'], 6)) * (1 + U['mkt'] / 100)] * 12, 'sum', z['add'].get('jms', (None, None)), 1); s.new_dep = new
    def pnl(s):
        p = s.p['P&L']; z = s.z; p.months(s.year, 'PARTICULARS'); r = 4; o = z['old']; pc = dict(nf='0.0%', font_color=GREY, italic=True); s.L = {}
        def ln(k, t, cells, old=(None, None), year='sum', key=False, **g): nonlocal r; s.L[k] = p.line(r, t, 'INR Lakh' if 'nf' not in g else '%', cells, year, old, key=key, **g); r += 1; return s.L[k]
        R = ln('R', 'Revenue', s.R, s.Ro, key=True); rm = ln('rm', 'Raw Material', [s.k[0][0][j] + s.k[1][0][j] for j in range(12)]); pm = ln('pm', 'Packing Material', s.k[2][0]); ch = ln('ch', 'Change in Finished Goods', [(s.op[j] - s.cl[j]) * s.unit / 1000 for j in range(12)]); T = ln('mt', 'Total Material', [rm[0][j] + pm[0][j] + ch[0][j] for j in range(12)], o['Lmt'], key=True); G = ln('gm', 'Gross Margin', [R[0][j] - T[0][j] for j in range(12)], (R[2][0] - T[2][0], R[2][1] - T[2][1]), key=2)
        ln('gmp', 'Gross Margin %', [a / b for a, b in zip(G[0], R[0])], tuple(a / b for a, b in zip(G[2], R[2])), G[1] / R[1], **pc); lab = ln('lab', 'Salaries', s.H[0], o['Llab']); en = ln('en', 'Energy', s.E, o['Lpf']); mn = ln('mn', 'Repairs & Maintenance', s.F, o['Lrp']); ql = ln('ql', 'Quality & Laboratory', s.ql[0], o['Lqlb']); ov = ln('ov', 'Factory Overhead', s.ov[0], o['Lovh']); opx = [lab, en, mn, ql, ov]; Ox = ln('ox', 'Total Operating Cost', [SUM(x[0][j] for x in opx) for j in range(12)], tuple(SUM(x[2][i] for x in opx) for i in (0, 1)), key=True)
        E = ln('eb', 'EBITDA', [G[0][j] - Ox[0][j] for j in range(12)], (G[2][0] - Ox[2][0], G[2][1] - Ox[2][1]), key=2); ln('ebp', 'EBITDA %', [a / b for a, b in zip(E[0], R[0])], tuple(a / b for a, b in zip(E[2], R[2])), E[1] / R[1], **pc); De = ln('dep', 'Depreciation', s.De[0], o['Ldep']); I = ln('ei', 'EBIT', [E[0][j] - De[0][j] for j in range(12)], (E[2][0] - De[2][0], E[2][1] - De[2][1]), key=2); ln('eip', 'EBIT %', [a / b for a, b in zip(I[0], R[0])], tuple(a / b for a, b in zip(I[2], R[2])), I[1] / R[1], **pc); mk = ln('mk', 'Marketing', s.mk[0], z['add'].get('jms', (None, None))); ln('em', 'EBIT after Marketing', [I[0][j] - mk[0][j] for j in range(12)], (I[2][0] - mk[2][0], I[2][1] - mk[2][1]), key=2)
        for k in ('eb', 'ei', 'em'): q = int(re.search(r'(\d+)$', s.L[k][1].t)[1]) - 1; p.when(q, C0, q, CY, f'{L(C0)}{q + 1}<0', bg_color=BAD, font_color='#9C0006')
    def cashflow(s):
        p = s.p['Cash Flow']; z = s.z; U = s.U; p.months(s.year, 'BALANCES AT MONTH END', False); y2 = list(z['feb_mar'].values()); ms = months(s.year, 12); dm = s.dm; dp = [month_end(back(s.year, 1)).day]; r = 4; g = round(z['gst'], 6); eb = s.L['eb'][0]
        def balance(flow, before, days):
            """Money of the last so many days: this month first, then the month before."""
            out = []
            for j in range(12):
                f0 = flow[j]; f1 = flow[j - 1] if j else X.of(round(before[1], 6)); d1 = dm[j - 1] if j else dp[0]; n = days(j); out.append(f0 * least(1, n / dm[j]) + f1 * least(1, most(0, n - dm[j]) / d1))
            return out
        bill = [s.R[j] * g for j in range(12)]; sooner = lambda j: U['col'] - total_x([q['sooner'] * s.on[j][i] for i, q in enumerate(s.I) if q['sooner'].v]); op = lambda f1, f2, n: f1 * min(1, n / dp[0]) + f2 * min(1, max(0, n - dp[0]) / 28)
        col0 = X.of(round(y2[1][0] * g, 6)) * least(1, U['col'] / dp[0]) + X.of(round(y2[0][0] * g, 6)) * least(1, most(0, U['col'] - dp[0]) / 28); p.v(r, 3, None); D_, _, Do = p.line(r, 'Owed by Customers', 'INR Lakh', balance(bill, [y[0] * g for y in y2], sooner), None, (None, col0), 1); r += 1; nx = lambda j: (s.M[j + 1], dm[j + 1]) if j < 11 else (s.M[0], dm[0]); K, _, Ko = p.line(r, 'Material Stock', 'INR Lakh', [nx(j)[0] / nx(j)[1] * U['rmd'] for j in range(12)], None, (None, s.M[0] / dm[0] * U['rmd'])); r += 1
        N, _, No = p.line(r, 'Finished Goods Stock', 'INR Lakh', [s.cl[j] * s.unit / 1000 for j in range(12)], None, (None, s.op[0] * s.unit / 1000)); r += 1; buy = [s.M[j] + K[j] - (K[j - 1] if j else Ko[1]) for j in range(12)]; pr = r + 4; B_, _, _ = p.line(pr, 'Material Bought', 'INR Lakh', buy, 'sum', font_color=GREY); sup0 = X.of(round(y2[1][1], 6)) * least(1, U['sup'] / dp[0]) + X.of(round(y2[0][1], 6)) * least(1, most(0, U['sup'] - dp[0]) / 28); Y, _, Yo = p.line(r, 'Owed to Suppliers', 'INR Lakh', balance(B_, [y[1] for y in y2], lambda j: U['sup']), None, (None, sup0)); r += 1
        V, _, Vo = p.line(r, 'GST to Pay', 'INR Lakh', [s.R[j] * (g - 1) for j in range(12)], None, (None, X.of(round(y2[1][0] * (g - 1), 6)))); r += 1; s.wc = p.line(r, 'Net Working Capital', 'INR Lakh', [D_[j] + K[j] + N[j] - Y[j] - V[j] for j in range(12)], None, (None, Do[1] + Ko[1] + No[1] - Yo[1] - Vo[1]), key=True); r += 1; s.dn = D_; s.bal = dict(col=(Do[1], D_[-1]), rm=(Ko[1], K[-1]), fg=(No[1], N[-1]), sup=(Yo[1], Y[-1]))
        s.cyc = p.line(r, 'Cash Cycle', 'Days', [sooner(j) + U['rmd'] + s.sd[j] - U['sup'] for j in range(12)], None, d=0); r += 2; p.bar(r, 0, CY, 'CASH'); r += 1; f = {}; d_ = lambda x, o, j: x[j] - (x[j - 1] if j else o[1])
        def ln(k, t, cells, key=False): nonlocal r; f[k] = p.line(r, t, 'INR Lakh', cells, 'sum', key=key); r += 1
        ln('eb', 'EBITDA', eb, True); ln('col', 'Customers', [0 - (d_(D_, Do, j)) for j in range(12)]); ln('stk', 'Stock', [0 - (d_(K, Ko, j) + d_(N, No, j)) for j in range(12)]); ln('sup', 'Suppliers', [d_(Y, Yo, j) for j in range(12)]); ln('gst', 'GST', [d_(V, Vo, j) for j in range(12)]); ln('mk', 'Marketing', [0 - s.mk[0][j] for j in range(12)]); ops = ('eb', 'col', 'stk', 'sup', 'gst', 'mk'); ln('op', 'Cash from Operations', [SUM(f[k][0][j] for k in ops) for j in range(12)], True); a, b = s.cap_row
        ln('cap', 'Capex', [X(f"-SUMIF(Capex!$D${a}:$D${b},{L(C0 + j)}$4,Capex!$C${a}:$C${b})", -total(float(c.v) for c, m, _ in s.cap if c.v and m.v and day(m.v) == ms[j])) for j in range(12)]); ln('net', 'Net Cash', [f['op'][0][j] + f['cap'][0][j] for j in range(12)], 2); q = r; w = U['cash'].v; cl = []
        for j in range(12): w += f['net'][0][j].v; cl.append(w)
        s.close = p.line(r, 'Closing Bank Balance', 'INR Lakh', [(U['cash'] if not j else p.at(q, C0 + j - 1, cl[j - 1])) + f['net'][0][j] for j in range(12)], X(f'{L(C0 + 11)}{q + 1}', cl[-1]), key=True); s.cf = f; p.signs(q - 1, C0, q - 1, CY); p.when(q, C0, q, C0 + 11, f'{L(C0)}{q + 1}<0', bg_color=BAD, font_color='#9C0006')
        r += 2; p.bar(r, 0, 3, 'FROM EBITDA TO CASH'); r += 1; s.br = r
        for t, k in (('EBITDA', 'eb'), ('Customers', 'col'), ('Stock', 'stk'), ('Suppliers', 'sup'), ('GST', 'gst'), ('Marketing', 'mk'), ('Capex', 'cap'), ('Net Cash', 'net')): key = dict(bold=True, bg_color=KEY) if k in ('eb', 'net') else {}; p.w.set_row(r, 18); p.text(r, 0, t, **key); p.text(r, 1, 'INR Lakh', align='center', indent=0, **{**key, 'bold': False}); p.x(r, 2, f[k][1], 1, nf=signed(1), **key); r += 1
        p.signs(s.br, 2, r - 1, 2); ch = s.b.chart('column', 'Net Cash by Month, INR Lakh', (820, 220), None, False); ch.add_series(dict(categories=['Cash Flow', 3, C0, 3, C0 + 11], values=['Cash Flow', q - 1, C0, q - 1, C0 + 11], fill={'color': PURPLE}, border={'none': True}, gap=60, invert_if_negative=True, invert_if_negative_color='#ED7D31')); ch.set_x_axis({'num_format': 'mmm-yy', 'text_axis': True, 'num_font': {'name': 'Calibri', 'size': 9}, 'label_position': 'low'}); p.w.insert_chart(s.br - 1, 5, ch, {'x_offset': 4})
    def worth(s):
        """What each initiative is worth, now that material and revenue are known."""
        p = s.p['Initiatives']; g = round(s.z['gst'], 6); rows = []; s.full = []
        for i, q in enumerate(s.I):
            on = [s.on[j][i] for j in range(12)]; full = part = None
            if q['cut'].v: full = 0 - s.My * s.U['rej'] / 100 * q['cut']; part = 0 - SP_t(s.M, on) * s.U['rej'] / 100 * q['cut']
            if q['extra'].v: full = full - s.k[0][1] * q['extra']; part = part - SP_t(s.k[0][0], on) * q['extra']
            cash = q['sooner'].v; full = s.Ry * g / 365 * q['sooner'] if cash else full; part = (s.R[-1] * g / s.dm[-1] * q['sooner'] * on[-1]) if cash else part; s.full.append(p.x(q['row'], 8, full, 1)); rows.append((cash, p.x(q['row'], 9, part, 1, bold=True)))
        r = s.irow; g_ = dict(bold=True, bg_color=PALE); w = p.w; w.set_row(r, 20); p.text(r, 0, 'EBIT', **g_); [p.text(r, c, '', **g_) for c in range(1, 9)]; e = [x for c, x in rows if not c]; s.saved = p.x(r, 9, SUM(e), 1, **g_); a, b = 5, r; inc = total(p_.v for (c, p_), q, f in zip(rows, s.I, s.full) if not c and str(q['yes'].v) == 'Yes' for p_ in [f]); s.upside = X(f"SUMIFS(«Initiatives»$I${a}:$I${b},«Initiatives»$C${a}:$C${b},\"Yes\",«Initiatives»$H${a}:$H${b},\"\")", inc) - s.saved; w.set_row(r + 1, 20); p.text(r + 1, 0, 'Cash, once', **g_); [p.text(r + 1, c, '', **g_) for c in range(1, 9)]; c = [x for k, x in rows if k]; s.freed = p.x(r + 1, 9, SUM(c) if c else X('0', 0.0), 1, **g_); p.signs(4, 8, r - 1, 9); k = [L(1 + j) for j in range(len(s.I))]
        [w.write(s.on_at, 1 + j, f'{j + 1}', p.F(bg_color=BLACK, border_color=BLACK, font_color='#FFFFFF', bold=True, align='center')) for j in range(len(s.I))]; p.when(s.on_at + 1, 1, s.on_at + 12, len(s.I), f'B{s.on_at + 2}>0', bg_color=GOOD)
    def matrix(s):
        """The whole plan on one page: months, quarters, the year, and the change against the outlook."""
        p = s.p['Key Matrix']; w = p.w; z = s.z; ms = months(s.year, 12); w.set_row(3, 30); p.th(3, 0, ['Area', 'Figure', 'Unit', f'{fy(back(s.year, 24))}\nActual', f'{fy(back(s.year, 12))}\nOutlook'] + ms + ['Q1', 'Q2', 'Q3', 'Q4', f'AOP\n{fy(s.year)}', 'Change'], 30); r = 4; Lp = s.L; A = z['add']; Q3 = lambda f: [f(range(i, i + 3)) for i in (0, 3, 6, 9)]; s.km = {}
        def add(area, name, unit, m, y, old, how, d=1, nf=None, up=1, key=False, den=None, k=1):
            """how: sum, last, or ratio of two rows of cells."""
            nonlocal r; g = dict(bold=True, bg_color=KEY) if key else {}; w.set_row(r, 17); p.text(r, 0, area, bold=True); p.text(r, 1, name, **g); p.text(r, 2, unit, align='center', indent=0, **{**g, 'bold': False, 'font_color': GREY}); o = [p.x(r, 3 + i, e, d, nf, **g, font_color=GREY) if isinstance(e, X) else p.v(r, 3 + i, e, d, nf, **g, font_color=GREY) for i, e in enumerate(old)]; row = [p.x(r, 5 + j, e, d, nf, **g) for j, e in enumerate(m)]
            q = Q3(lambda t: SUM(row[j] for j in t) if how == 'sum' else row[t[-1]] if how == 'last' else SUM(how[j] for j in t) / SUM(den[j] for j in t) * k); [p.x(r, 17 + i, e, d, nf, **{**g, 'bg_color': '#EFE8F6'}) for i, e in enumerate(q)]; yc = p.x(r, 21, y if y is not None else SUM(row), d, nf, **{**g, 'bold': True, 'bg_color': KEY if key else PALE})
            if o[1].v: p.x(r, 22, (yc - o[1]) if nf else yc / o[1] - 1, nf='+0.0%;-0.0%;0.0%', **g); up and p.signs(r, 22, r, 22, up > 0)
            else: w.write_blank(r, 22, None, p.F(**g))
            s.km[name] = (row, [p.at(r, 17 + i, e.v) for i, e in enumerate(q)], yc, o); r += 1
        T0, T1 = A['packed']; Qo, Ro = s.Qo, s.Ro; per = lambda k: tuple(Lp[k][2][i] / Qo[i] * 1000 for i in (0, 1)); pt = lambda k: [Lp[k][0][j] / s.Q[j] * 1000 for j in range(12)]
        add('Sales', 'Tablets Sold', 'Lakh Tab', s.Q, s.Qy, Qo, 'sum', 0); add('', 'Average Price', 'INR per 1000', [a / b * 1000 for a, b in zip(s.R, s.Q)], s.Ry / s.Qy * 1000, tuple(a / b * 1000 for a, b in zip(Ro, Qo)), s.R, 0, den=s.Q, k=1000); add('', 'Revenue', 'INR Lakh', s.R, s.Ry, Ro, 'sum', 0, key=True)
        add('Production', 'Working Days', 'Days', s.wd, None, (None, None), 'sum', 0); add('', 'Tablets Packed', 'Lakh Tab', s.T, s.Ty, (T0, T1), 'sum', 0); add('', 'Batches', 'Nos', s.B, s.By, A['bpk'], 'sum', 0); add('', 'Batches Rejected', '%', s.rj, s.rjy, tuple(x / 100 for x in z['rat']['rejp']), s.Rb, nf='0.00%', up=-1, den=s.B); add('', 'Batch Yield', '%', [s.U['yld'] / 100] * 12, s.U['yld'] / 100, tuple(x / 100 for x in z['rat']['yld']), 'last', nf='0.0%')
        if 'PACKAGING' in s.ld: m, y, _ = s.ld['PACKAGING']; add('', 'Load on the Packing Lines', '%', m, y, (None, None), 'last', nf='0%'); p.when(r - 1, 5, r - 1, 21, f'F{r}>{s.n.set["packing_load_limit_pct"] / 100}', bg_color=AMBER)
        add('Energy', 'Electricity', 'kWh', s.e[0][0], s.e[0][1], A['grd'], 'sum', 0, up=-1); add('', 'Electricity per 1000 Tablets', 'kWh', [a / b / 100 for a, b in zip(s.e[0][0], s.T)], s.e[0][1] / s.Ty / 100, tuple(a / b / 100 for a, b in zip(A['grd'], A['packed'])), s.e[0][0], 2, up=-1, den=s.T, k=.01); add('People', 'People', 'Nos', [s.heads] * 12, s.heads, (None, s.heads0), 'last', 0, up=0)
        add('Cost', 'Material', 'INR Lakh', Lp['mt'][0], Lp['mt'][1], Lp['mt'][2], 'sum', 0, up=-1)
        for k, t in (('lab', 'Salaries'), ('en', 'Energy'), ('mn', 'Repairs & Maintenance'), ('ql', 'Quality & Laboratory'), ('ov', 'Factory Overhead')): add('', t, 'INR Lakh', Lp[k][0], Lp[k][1], Lp[k][2], 'sum', 1, up=-1)
        add('Profit', 'Gross Margin', 'INR Lakh', Lp['gm'][0], Lp['gm'][1], Lp['gm'][2], 'sum', 0); add('', 'EBITDA', 'INR Lakh', Lp['eb'][0], Lp['eb'][1], Lp['eb'][2], 'sum', 0, key=True); add('', 'EBITDA %', '%', Lp['ebp'][0], Lp['ebp'][1], Lp['ebp'][2], Lp['eb'][0], nf='0.0%', den=s.R); add('', 'EBIT', 'INR Lakh', Lp['ei'][0], Lp['ei'][1], Lp['ei'][2], 'sum', 0, key=True); add('', 'EBIT after Marketing', 'INR Lakh', Lp['em'][0], Lp['em'][1], Lp['em'][2], 'sum', 0)
        for i, (k, t, up) in enumerate((('mt', 'Material', -1), ('lab', 'Salaries', -1), ('en', 'Energy', -1), ('eb', 'EBITDA', 1))): add('For 1000 Tablets' if not i else '', t + ' per 1000', 'INR', pt(k), Lp[k][1] / s.Qy * 1000, per(k), Lp[k][0], 0, up=up, den=s.Q, k=1000)
        wc = s.wc; add('Cash', 'Net Working Capital', 'INR Lakh', wc[0], wc[0][-1], (None, wc[2][1]), 'last', 0, up=-1); add('', 'Cash Cycle', 'Days', s.cyc[0], s.cyc[0][-1], (None, None), 'last', 0, up=-1); add('', 'Capex', 'INR Lakh', [0 - x for x in s.cf['cap'][0]], 0 - s.cf['cap'][1], (None, None), 'sum', 0, up=0); add('', 'Net Cash', 'INR Lakh', s.cf['net'][0], s.cf['net'][1], (None, None), 'sum', 0, key=True); w.freeze_panes(4, 3); w.repeat_rows(3)
    def targets(s):
        """What each department has to deliver, by quarter. A target the plan does not calculate is the better of the last two years."""
        p = s.p['Targets']; w = p.w; z = s.z; p.th(3, 0, ['Area', 'Target', 'Unit', 'Weight', fy(back(s.year, 24)), fy(back(s.year, 12)), 'Your Target', 'Q1', 'Q2', 'Q3', 'Q4', f'AOP {fy(s.year)}', 'Owner'], 24); r = 4; K = s.km; R = z['rat']; best = lambda k, up: (max if up else min)(R[k])
        T = [('Finance', 'Revenue', 'INR Lakh', 10, 'Sales', K['Revenue'], 0, None, 1), ('', 'EBITDA', 'INR Lakh', 25, 'Plant Head', K['EBITDA'], 0, None, 1), ('', 'Net Cash', 'INR Lakh', 10, 'Finance', K['Net Cash'], 0, None, 1), ('Quality', 'Batches Rejected', '%', 15, 'Quality', K['Batches Rejected'], 2, '0.00%', 0), ('', 'Right First Time', '%', 5, 'Production', 'rft', 1, '0.0%', 1), ('Production', 'Tablets Packed', 'Lakh Tab', 10, 'Production', K['Tablets Packed'], 0, None, 1), ('', 'Packing OEE', '%', 5, 'Engineering', 'oek', 1, '0.0%', 1), ('', 'PM Compliance', '%', 5, 'Engineering', 'pmc', 1, '0.0%', 1), ('Energy', 'Electricity per 1000 Tablets', 'kWh', 5, 'Engineering', K['Electricity per 1000 Tablets'], 2, None, 0), ('Supply', 'Supplier Delivery on Time', '%', 5, 'Purchasing', 'otp', 1, '0.0%', 1)]
        if 'jot' in R: T.append(('Customers', 'Delivered by the Asked Day', '%', 5, 'Stores', 'jot', 1, '0.0%', 1))
        T.append(('People', 'Absenteeism', '%', 0, 'HR', 'abp', 1, '0.0%', 0)); W0 = []
        for a, t, u, wt, own, src, d, nf, up in T:
            w.set_row(r, 20); p.text(r, 0, a, bold=True); p.text(r, 1, t); p.text(r, 2, u, align='center', indent=0, font_color=GREY); W0.append(s.yellow('Targets', r, 3, wt / 100, num_format='0%'))
            if isinstance(src, str): o = [x / 100 for x in R[src]]; mine = s.yellow('Targets', r, 6, None, num_format='0.0%'); b_ = round(best(src, up) / 100, 6); q = [X(f'IF({mine.t}="",{b_},{mine.t})', b_ if mine.v in (None, '') else float(mine.v))] * 4; y = q[0]
            else: o = src[3]; q = src[1]; y = src[2]; p.text(r, 6, '')
            [p.x(r, 4 + i, e, d, nf, font_color=GREY) if isinstance(e, X) and e.v is not None else p.v(r, 4 + i, e if not isinstance(e, X) else None, d, nf) for i, e in enumerate(o)]; [p.x(r, 7 + i, e, d, nf) for i, e in enumerate(q)]; p.x(r, 11, y, d, nf, bold=True, bg_color=KEY); p.text(r, 12, own); r += 1
        w.set_row(r, 20); [p.text(r, c, 'Total' if not c else '', bold=True, bg_color=PALE) for c in range(13)]; p.x(r, 3, SUM(W0), nf='0%', bold=True, bg_color=PALE); p.when(r, 3, r, 3, f'ROUND($D${r + 1},4)<>1', bg_color=BAD, font_color='#9C0006'); p.bars(4, 3, r - 1, 3); w.freeze_panes(4, 2)
    def risks(s):
        p = s.p['Risks']; w = p.w; U = s.U; Lp = s.L; My, Ry = s.My, s.Ry; g = round(s.z['gst'], 6); var = total_x([X.of(round(v, 6)) * s.Ty * round(rate, 4) * (1 + U[f'e{i}'] / 100) / LAKH for i, (_, _, _, v, rate, _) in enumerate(s.z['power'])]); Y = U['yld']
        T = [('Selling Price', '2% lower or higher', Ry * .02, 1), ('Volume', '5% lower or higher', (Ry - Lp['mt'][1] - var) * .05, 1), ('API Price', '10% higher or lower', s.k[0][1] * .1, 1), ('Other Material Price', '5% higher or lower', (s.k[1][1] + s.k[2][1]) * .05, 1), ('Batch Yield', '1 point lower or higher', My * (Y / (Y - 1) - 1), 1), ('Rejected Batches', 'Twice as many, or half', My * s.rjy, .5), ('Salaries', '2 points more or less', s.laby / (1 + U['wage'] / 100) * .02, 1), ('Electricity Rate', '10% higher or lower', s.e[0][3] * .1, 1), ('Initiatives', 'None works, or all in full', s.saved, 1)]; T.sort(key=lambda t: -abs(t[2].v)); p.th(3, 0, ['Risk', 'Change', 'EBIT if Worse', 'EBIT if Better', 'Plan EBIT\nafter Risk'], 32); r = 4; E = Lp['ei'][1]; a = []
        for t, c, v, k in T:
            w.set_row(r, 20); p.text(r, 0, t, bold=True); p.text(r, 1, c); x = p.x(r, 2, 0 - v, nf=signed(1)); a.append(x); p.x(r, 3, v * k if t != 'Initiatives' else s.upside, nf=signed(1)); p.x(r, 4, E + x, 0); r += 1
        p.signs(4, 2, r - 1, 3); p.heat(4, 4, r - 1, 4, False); r += 1; g_ = dict(bold=True, bg_color=KEY); w.set_row(r, 21); p.text(r, 0, 'Plan EBIT', **g_); p.text(r, 1, '', **g_); p.x(r, 2, E, 0, **g_); r += 1; w.set_row(r, 21); p.text(r, 0, 'If the three largest risks come together', bold=True); p.text(r, 1, ''); s.worst = p.x(r, 2, E + SUM(a[:3]), 0, bold=True); p.when(r, 2, r, 2, f'C{r + 1}<0', bg_color=BAD); r += 1; w.set_row(r, 21); p.text(r, 0, 'Customers pay 10 days later'); p.text(r, 1, 'Cash, once'); p.x(r, 2, 0 - Ry * g / 365 * 10, nf=signed(0)); p.signs(r, 2, r, 2); w.freeze_panes(4, 1); n = len(T)
        ch = s.b.chart('bar', 'EBIT if Worse or Better, INR Lakh', (640, 330), 'stacked'); [ch.add_series(dict(name=t, categories=['Risks', 4, 0, 3 + n, 0], values=['Risks', 4, c, 3 + n, c], fill={'color': col}, border={'none': True}, gap=35)) for t, c, col in (('Worse', 2, '#ED7D31'), ('Better', 3, '#70AD47'))]; ch.set_y_axis({'reverse': True, 'num_font': {'name': 'Calibri', 'size': 9}, 'label_position': 'low', 'line': {'color': '#BFBFBF'}}); ch.set_x_axis({'num_format': '#,##0', 'num_font': {'name': 'Calibri', 'size': 9}, 'major_gridlines': {'visible': True, 'line': {'color': '#EBEBEB'}}}); w.insert_chart(r + 2, 0, ch, {'x_offset': 4})
    def summary(s):
        p = s.p['Summary']; w = p.w; z = s.z; K = s.km; Lp = s.L; p.on_black(1, X_status(s), align='left'); w.write_formula(1, 1, "='Assumptions'!$E$4", p.F(border=0, bg_color=BLACK, font_color='#FFD966', bold=True), str(s.status.v)); p.th(3, 0, ['Year at a Glance', 'Unit', f'{fy(back(s.year, 24))}\nActual', f'{fy(back(s.year, 12))}\nOutlook', f'AOP\n{fy(s.year)}', 'Change'], 32); r = 4
        for t, u, d, nf, up, key in (('Tablets Sold', 'Lakh Tab', 0, None, 1, 0), ('Average Price', 'INR per 1000', 0, None, 1, 0), ('Revenue', 'INR Lakh', 0, None, 1, 1), ('EBITDA', 'INR Lakh', 0, None, 1, 1), ('EBITDA %', '%', 1, '0.0%', 1, 0), ('EBIT', 'INR Lakh', 0, None, 1, 1), ('EBIT after Marketing', 'INR Lakh', 0, None, 1, 0), ('Net Cash', 'INR Lakh', 0, None, 1, 1), ('Batches Rejected', '%', 2, '0.00%', -1, 0), ('People', 'Nos', 0, None, 0, 0)):
            _, _, y, o = K[t]; g = dict(bold=True, bg_color=KEY) if key else {}; w.set_row(r, 21); p.text(r, 0, t, **g); p.text(r, 1, u, align='center', indent=0, **{**g, 'bold': False, 'font_color': GREY}); e = [p.x(r, 2 + i, a, d, nf, **g, font_color=GREY) if a.v is not None else p.v(r, 2 + i, None, **g) for i, a in enumerate(o)]; c = p.x(r, 4, y, d, nf, **{**g, 'bold': True})
            if e[1].v: p.x(r, 5, (c - e[1]) if nf else c / e[1] - 1, nf='+0.0%;-0.0%;0.0%', **g); up and p.signs(r, 5, r, 5, up > 0)
            else: w.write_blank(r, 5, None, p.F(**g))
            r += 1
        # from this year's outlook to the plan
        w.set_row(r, 10); r += 1; r = max(r, 15); Ro, Qo = s.Ro[1], s.Qo[1]; Eo = Lp['ei'][2][1]; Mo = Lp['mt'][2][1]; price = total_x([s.qy[i] * (p1 - p0) / 1000 for i, (p1, p0) in enumerate(zip([m[0] for m in s.pr], s.po))]); um = (Ro - Mo) / Qo; vol = (s.Qy - Qo) * um; mt_unit = Mo / Qo; mix = total_x([s.qy[i] * s.po[i] / 1000 for i in range(5)]) - s.Qy * Ro / Qo; mat = s.Qy * mt_unit - Lp['mt'][1]; dl = lambda k: Lp[k][2][1] - Lp[k][1]; steps = [('Selling Price', price), ('Volume', vol), ('Product Mix', mix), ('Material', mat), ('Salaries', dl('lab')), ('Energy', dl('en')), ('Repairs', dl('mn')), ('Other Cost', dl('ql') + dl('ov') + dl('dep'))]
        p.bar(r, 0, 1, 'FROM OUTLOOK TO PLAN, EBIT'); r += 1; b0 = r; w.set_row(r, 19); p.text(r, 0, 'Outlook', bold=True, bg_color=PALE); start = p.x(r, 1, Eo, 1, bold=True, bg_color=PALE); r += 1; cells = []
        for t, e in steps: w.set_row(r, 19); p.text(r, 0, t); cells.append(p.x(r, 1, e, nf=signed(1))); r += 1
        w.set_row(r, 19); p.text(r, 0, 'Plan', bold=True, bg_color=KEY); end = p.x(r, 1, Lp['ei'][1], 1, bold=True, bg_color=KEY); p.signs(b0 + 1, 1, r - 1, 1); p.heat(b0 + 1, 1, r - 1, 1, False); s.check('Outlook to plan closes', start.v + total(c.v for c in cells), end.v); h = 14; run = start.v
        for i in range(r - b0 + 1):
            q = b0 + i; z_ = q + 1
            if q in (b0, r): v = (0, start.v if q == b0 else end.v, 0, 0, start.v if q == b0 else end.v); f = ('0', f'N(B{z_})', '0', '0', f'N(B{z_})')
            else: x = cells[i - 1].v; v = (min(run, run + x), 0, max(x, 0), max(-x, 0), run + x); run += x; f = (f'MIN({L(h + 4)}{z_ - 1},{L(h + 4)}{z_})', '0', f'MAX(B{z_},0)', f'MAX(-B{z_},0)', f'{L(h + 4)}{z_ - 1}+B{z_}')
            [p.f(q, h + j, f[j], v[j], 2) for j in range(5)]
        w.set_column(h, h + 4, None, None, {'hidden': True}); ch = s.b.chart('column', 'What Moves EBIT, INR Lakh', (760, 278), 'stacked', False)
        for j, col in ((0, None), (1, PURPLE), (2, '#70AD47'), (3, '#ED7D31')): ch.add_series(dict(name=['', 'EBIT', 'Up', 'Down'][j], categories=['Summary', b0, 0, r, 0], values=['Summary', b0, h + j, r, h + j], gap=45, fill={'color': col} if col else {'none': True}, border={'none': True}, **({'data_labels': {'value': True, 'num_format': {1: '#,##0;;', 2: '+#,##0;;', 3: '-#,##0;;'}[j], 'position': 'center' if j == 1 else 'inside_base', 'font': {'name': 'Calibri', 'size': 9, 'bold': True, 'color': '#FFFFFF' if j == 1 else '#262626'}}} if j else {})))
        ch.show_hidden_data(); w.insert_chart(b0 - 1, 2, ch, {'x_offset': 8, 'y_offset': 2, 'object_position': 3})
        c2 = s.b.chart('column', 'Revenue and EBITDA by Month, INR Lakh', (640, 262)); [c2.add_series(dict(name=t, categories=['P&L', 3, C0, 3, C0 + 11], values=['P&L', int(re.search(r'(\d+)$', Lp[k][1].t)[1]) - 1, C0, int(re.search(r'(\d+)$', Lp[k][1].t)[1]) - 1, C0 + 11], fill={'color': col}, border={'none': True}, gap=60, overlap=-5)) for k, t, col in (('R', 'Revenue', PURPLE), ('eb', 'EBITDA', '#92D050'))]; c2.set_x_axis({'num_format': 'mmm-yy', 'text_axis': True, 'num_font': {'name': 'Calibri', 'size': 9}}); w.insert_chart(3, 6, c2, {'x_offset': 10, 'y_offset': 0}); r += 2
        # what to watch
        p.bar(r, 0, 5, 'BEFORE APPROVAL'); r += 1; most_load = max((c.v for c in s.ld['PACKAGING'][0]), default=0) if 'PACKAGING' in s.ld else 0; rv, qv = z['last_plan']; W1 = [('Busiest Month on the Packing Lines', X("MAX('Production Plan'!%s)" % rng(s.ld['PACKAGING'][0]), most_load) if s.ld.get('PACKAGING') else None, '0%', f'{{c}}>{s.n.set["packing_load_limit_pct"] / 100}'), ('Lowest Stock of Finished Goods, Days', X("MIN('Production Plan'!%s)" % rng(s.sd), min(x.v for x in s.sd)), '0', '{c}<10'), ('EBIT if the Three Largest Risks Come Together', s.worst, num(0), '{c}<0')]
        if rv: W1.append((f"Last Plan: Revenue against Plan, {fy(back(s.year, 12))}", Ro / round(rv, 4) - 1, '+0.0%;-0.0%;0.0%', '{c}<-0.03')); W1.append((f"Last Plan: Volume against Plan, {fy(back(s.year, 12))}", Qo / round(qv, 4) - 1, '+0.0%;-0.0%;0.0%', '{c}<-0.03'))
        for t, e, nf, bad in W1:
            if e is None: continue
            w.set_row(r, 20); w.merge_range(r, 0, r, 1, t, p.F(indent=1)); p.x(r, 2, e, nf=nf, bold=True); p.when(r, 2, r, 2, bad.format(c=f'C{r + 1}'), bg_color=AMBER); r += 1
        w.freeze_panes(4, 0); w.activate(); w.set_first_sheet()
    def build(s, path):
        b = Book(path, f'Annual Operating Plan {fy(s.year)}'); b.wb.set_properties(dict(title=f'Annual Operating Plan {fy(s.year)}', subject='Synthetic data, plant PH01', keywords=f'layout {s.VERSION}')); s.mine = {}; s.pages(b); s.hid = b.wb.add_worksheet('Use'); s.hid.set_column(0, 0, 32); s.hid.set_column(1, 5, 16); s.hid.hide()
        s.assumptions(); s.initiatives(); s.capex(); s.sales(); s.production(); s.material(); s.manpower(); s.cost(); s.pnl(); s.cashflow(); s.worth(); s.matrix(); s.targets(); s.risks(); s.summary(); b.wb.close(); s.count = b.count; s.proof()
    def proof(s):
        """The plan counted a second way, without the workbook."""
        z = s.z; U = {k: v.v for k, v in s.U.items()}; Lp = s.L; q = [z['qty'][p][1] * (1 + U['v' + p] / 100) for p in P]; rev = total(a * z['rev'][p][1] / z['qty'][p][1] * (1 + U['p' + p] / 100) for a, p in zip(q, P)); s.check('Revenue from outlook, growth and price', Lp['R'][1].v, rev); s.check('Finished goods: opening + made - sold = closing', z['fg_open'] + s.Gy.v - total(q), s.cl[-1].v); s.check('Closing stock is the days asked for', s.cl[-1].v, U['fgd'] / 365 * total(q))
        yv = s.Ty.v; mat = total(total(a * b / total(q) for a, b in zip(m[5], q)) * yv * z['yield'] / U['yld'] * m[4] * (1 + U[f'm{m[1]}'] / 100) / LAKH for m in z['mat']); prem = s.k[0][1].v - total(v for v in [total(total(a * b / total(q) for a, b in zip(m[5], q)) * yv * z['yield'] / U['yld'] * m[4] * (1 + U['m0'] / 100) / LAKH for m in z['mat'] if m[1] == 0)]); s.check('Material from recipe use and price', s.My.v - prem, mat, .05)
        eb = Lp['eb'][1].v; wc = s.wc; s.check('Cash: EBITDA, working capital, marketing, capex', s.cf['net'][1].v, eb - (wc[0][-1].v - wc[2][1].v) - Lp['mk'][1].v + s.cf['cap'][1].v); y2 = months(back(s.year, 12), 12); n = s.n; e = n.year_end() if any(m not in s.C for m in y2) else None; out = total(x[0] - x[1] - x[2] - x[3] for x in [(e['actual'].get(m) or e['guess'][m]) for m in y2]) if e else total(n.L('Lei', m) for m in y2); s.check('Outlook EBIT against Profit Analysis', Lp['ei'][2][1].v, out, .05); s.check('EBIT = revenue less every cost', Lp['ei'][1].v, Lp['R'][1].v - s.My.v - total(x.v for x in Lp['ch'][0]) - s.laby.v - s.Ey.v - s.Fy.v - s.ql[1].v - s.ov[1].v - s.De[1].v)
    def numbers(s, status):
        """The plan by month, for the budget files and the assistant."""
        ms = months(s.year, 12); Lp = s.L; el = dict(rm=Lp['rm'][0], pm=Lp['pm'][0], lab=Lp['lab'][0], pow=s.e[0][2], ful=None, mnt=Lp['mn'][0], qlb=Lp['ql'][0], dep=Lp['dep'][0], ovh=Lp['ov'][0]); out = {}
        for j, m in enumerate(ms): out[f'{m:%Y-%m}'] = dict(sales={p: dict(tablets=round(s.q[i][j].v * LAKH), price=round(s.pr[i][j].v, 2)) for i, p in enumerate(P)}, cost={e: round((el[k][j].v if el[k] else Lp['en'][0][j].v - s.e[0][2][j].v) * LAKH, 2) for k, e in ELEMENT}, stock_change=round(Lp['ch'][0][j].v, 6), lines={t: round(v[0][j].v, 6) for t, v in s.km.items()})
        year = {t: dict(actual_before=v[3][0].v, outlook=v[3][1].v, plan=v[2].v, q1=v[1][0].v, q2=v[1][1].v, q3=v[1][2].v, q4=v[1][3].v) for t, v in s.km.items()}; units = {}
        return dict(label='SYNTHETIC', year=label(s.year), starts=s.year.isoformat(), status=status, approved_by=str(s.by.v or '') if status == 'Approved' else '', approved_on=s.now().date().isoformat() if status == 'Approved' else '', base_until=month_end(s.C[-1]).isoformat(), months=out, figures=year, assumptions={k: v.v for k, v in s.U.items()}, typed={k: v for k, v in s.mine.items() if v})

    # ------------------------------------------------------------ run
    def target_year(s):
        """From October to March the next year is planned. From April to September there is nothing to plan."""
        f = fy_start(s.n.asof); return back(f, -12) if s.n.asof.month >= 10 or s.n.asof.month <= 3 else f
    def run(s):
        t0 = time.time(); s.dir.mkdir(exist_ok=True); s.checks = []; s.count = 0; bad = []; note = ''; res = 'OK'; s.typed = {}
        try:
            s.n = D.Numbers(s.home, s.fixed); s.n.lock(); s.year = s.target_year(); s.file = f'AOP_{fy(s.year)}.xlsx'; j = s.dir / f'aop_{fy(s.year)}.json'; have = json.loads(j.read_text(encoding='utf-8')) if j.exists() else None; lock = s.dir / f'~${s.file}'; s.old_typing(); st_ = str(s.typed.get(('Assumptions', 3, 4)) or 'Draft'); who = str(s.typed.get(('Assumptions', 4, 4)) or '').strip(); started = s.n.asof >= s.year
            if not started and lock.exists() and time.time() - lock.stat().st_mtime < 86400: res, note = 'WAITING', f'{s.file} is open in Excel, so it was left alone'
            elif have and have['status'] == 'Approved' and (st_ == 'Approved' or started): note = f"{label(s.year)} is approved by {have['approved_by']} since {have['approved_on']}. The file is left as it is"
            elif started: note = f"{label(s.year)} has started without an approved plan, so finance's own budget file is used. The next plan starts in October"
            else:
                status = 'Approved' if st_ == 'Approved' and who else 'Draft'
                if st_ == 'Approved' and not who: note = 'Type a name next to Approved by. Until then the plan stays a draft'
                p = s.dir / f'building_{s.file}'; s.base()
                try:
                    s.build(p)
                    with zipfile.ZipFile(p) as z:
                        if z.testzip() or p.stat().st_size < 20000: raise RuntimeError('the new file is not whole')
                except Exception: p.unlink(missing_ok=True); raise
                if [c for c in s.checks if not c[3]] and status == 'Approved': status = 'Draft'; note = 'A check failed, so the plan was not approved'
                (s.dir / 'archive').mkdir(exist_ok=True)
                if (s.dir / s.file).exists(): shutil.copyfile(s.dir / s.file, s.dir / 'archive' / s.file.replace('.xlsx', '_before.xlsx'))
                os.replace(p, s.dir / s.file); q = j.with_suffix('.new'); q.write_text(json.dumps(s.numbers(status), indent=1), encoding='utf-8'); os.replace(q, j); note = note or f'{s.file}, {status.lower()}: revenue {s.L["R"][1].v:,.0f}, EBIT {s.L["ei"][1].v:,.0f} lakh'
        except Exception as e: bad.append(f'{type(e).__name__}: {e}'[:300])
        finally:
            if getattr(s, 'n', None): s.n.close()
        off = [c[0] for c in s.checks if not c[3]]; res = 'FAILED' if bad else 'CHECK FAILED' if off else res
        (s.dir / 'aop_status.json').write_text(json.dumps(dict(at=f'{s.now():%Y-%m-%d %H:%M:%S}', result=res, message='; '.join(bad + off) or (note if res != 'OK' or 'Type a name' in note else ''), note=note, data_until=s.n.asof.isoformat() if getattr(s, 'n', None) else None, checks=[dict(check=c[0], file=round(c[1], 4), second_way=round(c[2], 4), passed=c[3]) for c in s.checks]), indent=1), encoding='utf-8'); s.ok = not bad
        return note + (f'. {sum(c[3] for c in s.checks)} of {len(s.checks)} checks passed, {s.count:,} formulas, {time.time() - t0:.1f} s' if s.checks else '') + (f'. FAILED: {"; ".join(bad + off)}' if bad or off else '')
    def status(s): p = s.dir / 'aop_status.json'; return p.read_text(encoding='utf-8') if p.exists() else 'not made yet'
def rng(z): return f"{z[0].t.split('»')[1]}:{z[-1].t.split('»')[1]}"
def total_x(z): z = list(z); out = z[0] if z else X('0', 0.0); [out := out + e for e in z[1:]]; return out
def SP_t(a, on):
    """Months across in one sheet, months down in the other: added up one by one."""
    return total_x([x * y for x, y in zip(a, on)])
def X_status(s): return ''
def main(a=None):
    p = argparse.ArgumentParser(); p.add_argument('--home', default=str(M.HOME)); p.add_argument('--now'); p.add_argument('cmd', choices=['run', 'status']); a = p.parse_args(a); m = Aop(a.home, dt.datetime.fromisoformat(a.now) if a.now else None)
    if a.cmd == 'status': print(m.status()); return 0
    x = m.run(); print('AOP:', x); return 0 if m.ok else 1
if __name__ == '__main__': sys.exit(main())
