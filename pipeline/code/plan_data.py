#!/usr/bin/env python3
"""The sums behind the planning workbooks (plan.py). Nothing is written here, except the list of locked months.

Money is INR lakh and tablets are lakh tablets, the same as in the MIS. Daily figures come from finance.py, so there is one definition of each.
"""
import bisect, datetime as dt, json, math, statistics as st
from collections import defaultdict
from pathlib import Path
import finance as F, mis as M
from mis import FIRST, LAKH, PRODUCT, CUSTOMER, month_end, back, fy_start, day

P = [p for p, _ in PRODUCT]; NAME = dict(PRODUCT); WHO = dict(CUSTOMER)
FIXED = [('Llab', 'Salaries'), ('Lqlb', 'Quality & Laboratory'), ('Lovh', 'Factory Overhead'), ('Ldep', 'Depreciation')]
LOCK = ['Lrv', 'Lmt', 'Lgm', 'Llab', 'Lpf', 'Lrp', 'Lqlb', 'Lovh', 'Ldep', 'Leb', 'Lei'] + [a + p for p in P for a in 'trx']
LOCK_NAME = {'Lrv': 'Revenue', 'Lmt': 'Material Cost', 'Lgm': 'Gross Margin', 'Llab': 'Employee Cost', 'Lpf': 'Power & Fuel', 'Lrp': 'Repairs & Maintenance', 'Lqlb': 'Quality & Laboratory', 'Lovh': 'Factory Overhead', 'Ldep': 'Depreciation', 'Leb': 'EBITDA', 'Lei': 'EBIT'}
for p in P: LOCK_NAME.update({'t' + p: NAME[p] + ', Quantity', 'r' + p: NAME[p] + ', Revenue', 'x' + p: NAME[p] + ', Material'})
STEPS = ['Selling Price', 'Volume', 'Product Mix', 'Material Price', 'Material Usage & Stock', 'Power & Fuel', 'Repairs & Maintenance', 'Employee Cost', 'Other Fixed Cost']
def months(a, n): return [back(a, -i) for i in range(n)]
def monday(d): return d - dt.timedelta(d.weekday())

class Numbers:
    def __init__(s, home=M.HOME, now=None, until=None):
        s.home = Path(home); s.f = F.Finance(home, now)
        if until: s.f.until = until
        s.f.read(); s.q = s.f.q; s.asof = s.f.asof; s.closed = s.f.closed; s.last = s.closed[-1]
        p = s.home / 'settings' / 'plan.json'; s.set = json.loads((p if p.exists() else Path(__file__).parent.parent / 'settings' / 'plan.json').read_text(encoding='utf-8'))
        sold = {p: s.f.value('t' + p, FIRST, s.asof) for p in P}; s.std = {p: s.f.value('x' + p, FIRST, s.asof) / sold[p] for p in P}        # material in one lakh tablets at standard price
        s.has_sales = bool(s.q("SELECT 1 FROM sqlite_master WHERE name='customer_invoices'"))
    def close(s): s.f.db.close()
    def v(s, k, a, b):
        x = s.f.value(k, a, b); return 0.0 if x == '' else x
    def m(s, k, m): return s.v(k, m, month_end(m))
    def by_month(s, sql, *a):
        """SQL that gives a date and an amount, added up by month."""
        out = defaultdict(float)
        for d, x in s.q(sql, *a):
            if d: out[day(d).replace(day=1)] += float(x or 0)      # a repair that is still open has no final cost yet
        return out

    # ------------------------------------------------------------ closed months stay as they were closed
    def lock(s, save=True):
        """The figures of a month are written down once, the first time the month is closed. Later corrections do not move them; they go on their own sheet."""
        p = s.home / '7_mis' / 'locked_months.json'; s.locked = json.loads(p.read_text(encoding='utf-8')) if p.exists() else {}; new = 0
        s.price_gap()
        for m in s.closed:
            if f'{m:%Y-%m}' not in s.locked: s.locked[f'{m:%Y-%m}'] = dict(locked_on=s.asof.isoformat(), figures={**{k: round(s.m(k, m), 6) for k in LOCK}, 'gap': round(s.gap[m], 6)}); new += 1
        if new and save: p.parent.mkdir(exist_ok=True); t = p.with_suffix('.new'); t.write_text(json.dumps(s.locked, indent=1), encoding='utf-8'); t.replace(p)
        s.late = [(m, LOCK_NAME[k], x['figures'][k], s.m(k, m), day(x['locked_on'])) for m in s.closed for x in [s.locked[f'{m:%Y-%m}']] for k in LOCK if abs(x['figures'][k] - s.m(k, m)) > .005]
        return new
    def L(s, k, m): return s.locked[f'{m:%Y-%m}']['figures'][k]
    def price_gap(s):
        """What the material used cost above its standard price."""
        s.gap = s.by_month('SELECT issued_at, quantity*(unit_price_inr-base_price_inr)/? FROM material_consumption JOIN materials USING(material_id)', LAKH)

    # ------------------------------------------------------------ profit bridge
    def facts(s, ms, plan=False):
        """One line of figures for a list of months: quantity, revenue and standard material by product, then the cost lines."""
        if plan: aop = M.approved_plan(s.home); g = lambda k: math.fsum(s.v(k, m, m) for m in ms); z = lambda k: math.fsum(s.m('zz' + k, m) for m in ms); Q = [g('bq' + p) for p in P]; R = [g('br' + p) for p in P]; X = [q * s.std[p] for q, p in zip(Q, P)]; return Q + R + X + [z('rm') + z('pm') + math.fsum(aop[m]['stock_change'] for m in ms if m in aop), 0.0, z('pow') + z('ful'), z('mnt'), z('lab'), z('qlb') + z('ovh') + z('dep')]
        g = lambda k: math.fsum(s.L(k, m) for m in ms); return [g('t' + p) for p in P] + [g('r' + p) for p in P] + [g('x' + p) for p in P] + [g('Lmt'), g('gap'), g('Lpf'), g('Lrp'), g('Llab'), g('Lqlb') + g('Lovh') + g('Ldep')]
    @staticmethod
    def ebit(x): return math.fsum(x[5:10]) - x[15] - math.fsum(x[17:21])
    @staticmethod
    def bridge(b, a):
        """From line b (budget or an earlier period) to line a (actual). The steps add up to the whole change, with nothing left over."""
        Qa, Ra, Xa, Qb, Rb, Xb = a[:5], a[5:10], a[10:15], b[:5], b[5:10], b[10:15]; pb = [r / q for r, q in zip(Rb, Qb)]; mb = [(r - x) / q for r, x, q in zip(Rb, Xb, Qb)]; avg = math.fsum(q * m for q, m in zip(Qb, mb)) / sum(Qb)
        price = [r - q * p for r, q, p in zip(Ra, Qa, pb)]; volume = (sum(Qa) - sum(Qb)) * avg; mix = math.fsum(q * m for q, m in zip(Qa, mb)) - sum(Qa) * avg; usage = lambda x: x[15] - math.fsum(x[10:15]) - x[16]
        # standard material of one tablet is the same in both lines, so nothing is left between price, volume and mix
        left = math.fsum(Ra) - math.fsum(Xa) - math.fsum(Rb) + math.fsum(Xb) - math.fsum(price) - volume - mix
        return [math.fsum(price), volume, mix, b[16] - a[16], usage(b) - usage(a) + left] + [b[i] - a[i] for i in range(17, 21)]
    def budgeted(s): return [m for m in s.closed if s.v('sf', m, m) > 0 and s.m('zzrm', m) > 0]

    # ------------------------------------------------------------ year end
    def line(s, m):
        """Revenue, material, other operating cost, depreciation of one closed month."""
        return [s.L('Lrv', m), s.L('Lmt', m), s.L('Llab', m) + s.L('Lpf', m) + s.L('Lrp', m) + s.L('Lqlb', m) + s.L('Lovh', m), s.L('Ldep', m)]
    def guess(s, cut, ms):
        """The months ms, seen from the end of month cut. Revenue: the same month a year before. Material: its share of revenue in the last 12 months. Other cost: the last 6 months.
        Tried against five other ways on 17 past dates; this one missed least."""
        seen = [m for m in s.closed if m <= cut]; last = seen[-12:]; rev = math.fsum(s.L('Lrv', m) for m in last); share = math.fsum(s.L('Lmt', m) for m in last) / rev; other = st.mean(s.line(m)[2] for m in last[-6:]); dep = s.line(cut)[3]; out = {}
        for m in ms: b = back(m, 12); r = s.L('Lrv', b) if b in seen[1:] else rev / len(last); out[m] = [r, r * share, other, dep]        # the first month was the start of the plant
        return out
    def year_end(s):
        y = fy_start(s.last); ms = months(y, 12); done = [m for m in ms if m in s.closed]; todo = [m for m in ms if m not in done]; g = s.guess(s.last, todo); actual = {m: s.line(m) for m in done}; now = s.asof.replace(day=1)
        if now in g and s.asof.day >= 10:                                                                 # the month that is running: what is sold already, and the usual pace for the days left
            left = 1 - s.asof.day / month_end(now).day; r = s.v('Lrv', now, s.asof) + left * g[now][0]; g[now] = [r, r * g[now][1] / g[now][0]] + g[now][2:]
        e = lambda x: x[0] - x[1] - x[2] - x[3]
        s.year_test = []
        for cut in s.closed[11:-1]:
            ahead = [m for m in months(back(cut, -1), max(1, len(todo))) if m in s.closed]
            if len(ahead) < max(1, len(todo)): continue
            z = s.guess(cut, ahead); s.year_test.append((cut, math.fsum(e(z[m]) for m in ahead), math.fsum(e(s.line(m)) for m in ahead), math.fsum(z[m][0] for m in ahead), math.fsum(s.line(m)[0] for m in ahead)))
        miss = sorted(a - b for _, a, b, _, _ in s.year_test); k = max(0, math.floor(.1 * (len(miss) + 1)) - 1); wide = (miss[-1 - k], miss[k]) if todo and miss else (0.0, 0.0)          # 8 of 10 past forecasts fell inside
        bud = {}
        for m in ms: r = math.fsum(float(x) for x, in s.q('SELECT budget_revenue_inr FROM sales_budget WHERE date(month_start)=?', m.isoformat())) / LAKH; c = math.fsum(float(x) for x, in s.q('SELECT budget_inr FROM monthly_costs WHERE date(month_start)=?', m.isoformat())) or math.fsum(float(x) for x, in s.q('SELECT budget_inr FROM cost_budget WHERE date(month_start)=?', m.isoformat())); bud[m] = (r, c / LAKH if c else None)
        for m, x in M.approved_plan(s.home).items():                                                        # the approved plan holds all twelve months from the start
            if m in bud: bud[m] = (math.fsum(q['tablets'] * q['price'] / 1000 for q in x['sales'].values()) / LAKH, math.fsum(x['cost'].values()) / LAKH + x['stock_change'])
        return dict(months=ms, done=done, todo=todo, actual=actual, guess=g, wide=wide, budget=bud, ly={m: s.line(back(m, 12)) if back(m, 12) in s.closed else None for m in ms})

    # ------------------------------------------------------------ cash, week by week
    def cash_facts(s):
        d = lambda x: day(x).toordinal() if x else None
        credit = defaultdict(list); [credit[i].append((d(a), float(x))) for i, a, x in s.q('SELECT l.invoice_id, returned_on, credit_gross_inr FROM customer_returns JOIN invoice_lines l USING(invoice_line_id)')]
        s.inv = [(i, c, d(a), d(b), d(e), float(g), credit.get(i, [])) for i, c, a, b, e, g in s.q('SELECT invoice_id, customer_id, invoice_date, due_date, paid_on, gross_inr FROM customer_invoices ORDER BY invoice_date')]
        s.ord = [(c, d(a), d(r), d(x), d(z), float(v)) for c, a, r, x, z, v in s.q('SELECT customer_id, order_date, requested_date, delivered_on, cancelled_on, order_value_inr FROM sales_orders')]
        s.po = [(i, u, int(t), d(a), d(p), d(r), d(b), d(e), float(v or 0), n) for i, u, t, a, p, r, b, e, v, n in s.q("SELECT purchase_order_id, supplier_id, payment_terms_days, order_date, promised_date, received_date, invoice_date, payment_date, COALESCE(invoice_amount_inr, order_value_inr), material_name FROM purchase_orders JOIN suppliers USING(supplier_id) JOIN materials USING(material_id) WHERE order_status<>'RETURNED TO SUPPLIER'")]
        s.terms = {c: round(st.mean(b - a for _, k, a, b, *_ in s.inv if k == c)) for c in WHO if any(k == c for _, k, *_ in s.inv)}; net = dict(s.q('SELECT customer_id, SUM(gross_inr)/SUM(net_inr) FROM customer_invoices GROUP BY 1')); s.gst = net
    def cash(s, cut, weeks=13):
        """Money in and out for the weeks after the day cut, using only what was known on that day."""
        c = cut.toordinal(); H = weeks * 7; IN = {k: [0.0] * weeks for k in ('inv', 'ord', 'new')}; OUT = {k: [0.0] * weeks for k in ('bill', 'po', 'new')}; when = {}; lag = defaultdict(list); slag = defaultdict(list)
        def add(row, dday, x):
            w = (dday - c - 1) // 7
            if 0 <= w < weeks: row[w] += x
        for _, k, a, b, e, g, _ in s.inv:
            if e and e <= c and e > c - 400: lag[k].append(e - b)
        for _, u, t, a, p, r, b, e, v, _ in s.po:
            if e and e <= c and e > c - 400: slag[u].append(e - b - t)
        pool = sorted(x for z in lag.values() for x in z) or [0]; spool = sorted(x for z in slag.values() for x in z) or [0]
        for z in (lag, slag): [z[k].sort() for k in z]
        some = lambda z, k, pool: z[k] if len(z.get(k, [])) >= 8 else pool
        def spread(row, due, L, x, key=None):
            """Shares the amount over the days on which this customer or supplier usually pays, leaving out days that are already gone."""
            q = L[bisect.bisect_right(L, c - due):] or [c - due + 7, c - due + 14, c - due + 21]
            for j in q: add(row, due + j, x / len(q))
            if key: when[key] = due + st.mean(q)
        billed = defaultdict(lambda: [0.0] * weeks); base = defaultdict(float)
        for i, k, a, b, e, g, cr in s.inv:
            if a > c: continue
            if a > c - 182: base[k] += g / 26
            if e is None or e > c: spread(IN['inv'], b, some(lag, k, pool), (g - math.fsum(x for d, x in cr if d <= c)) / LAKH, i)
        for k, a, r, x, z, v in s.ord:
            if a <= c and (x is None or x > c) and (z is None or z > c):
                ship = max(r - 1, c + 1); g = v * s.gst.get(k, 1) * .98 / LAKH; spread(IN['ord'], ship + s.terms[k], some(lag, k, pool), g); w = (ship - c - 1) // 7
                if w < weeks: billed[k][w] += g
        for k, b in base.items():
            for w in range(weeks): x = max(0.0, b / LAKH - billed[k][w]); x and spread(IN['new'], c + 4 + 7 * w + s.terms[k], some(lag, k, pool), x)
        known = [0.0] * weeks; sb = 0.0; tt = []
        for i, u, t, a, p, r, b, e, v, _ in s.po:
            if a > c: continue
            v /= LAKH; L = some(slag, u, spool)
            if b and b <= c:
                if b > c - 182: sb += v / 26; tt.append((t, v))
                if e is None or e > c: spread(OUT['bill'], b + t, L, v, i)
            else:
                b2 = (r if r and r <= c else max(p + 1, c + 1)) + 2; spread(OUT['po'], max(b2, c + 1) + t, L, v, i); w = (max(b2, c + 1) - c - 1) // 7
                if w < weeks: known[w] += v
        t = round(math.fsum(a * v for a, v in tt) / math.fsum(v for _, v in tt)) if tt else 40
        for w in range(weeks):                                                                            # what is usually bought in a week, less what is on order already
            x = max(0.0, sb - st.mean(known[max(0, w - 2):w + 3])); x and spread(OUT['new'], c + 4 + 7 * w + t, spool, x)
        return IN, OUT, when
    def cash_actual(s, cut, weeks=13):
        c = cut.toordinal(); a = [0.0] * weeks; b = [0.0] * weeks
        for d, x in s.q('SELECT received_on, amount_inr FROM customer_receipts'):
            w = (day(d).toordinal() - c - 1) // 7
            if 0 <= w < weeks: a[w] += float(x) / LAKH
        for d, x in s.q('SELECT paid_on, amount_inr FROM supplier_payments'):
            w = (day(d).toordinal() - c - 1) // 7
            if 0 <= w < weeks: b[w] += float(x) / LAKH
        return a, b
    def cash_test(s, weeks=13):
        """The same forecast made on past days, against the money that really moved."""
        s.cash_facts(); out = []; d = s.asof - dt.timedelta(weeks * 7)
        while d >= dt.date(2025, 4, 30): i, o, _ = s.cash(d, weeks); a, b = s.cash_actual(d, weeks); add = lambda z: [math.fsum(x) for x in zip(*z.values())]; out.append((d, add(i), a, add(o), b)); d -= dt.timedelta(28)
        return out[::-1]
    def cash_range(s, weeks=13):
        """How far the running total was off after each week, in 8 of 10 past forecasts. Also counts how often a forecast fell inside the range made from the others."""
        T = s.cash_test(weeks); run = lambda x: [math.fsum(x[:i + 1]) for i in range(len(x))]; E = [[a - b for a, b in zip(run([x - y for x, y in zip(i, o)]), run([x - y for x, y in zip(ai, ao)]))] for _, i, ai, o, ao in T]
        def band(E, w): z = sorted(e[w] for e in E); k = max(0, math.floor(.1 * (len(z) + 1)) - 1); return z[k], z[-1 - k]
        inside = [lo <= E[j][w] <= hi for j in range(len(E)) for w in range(weeks) for lo, hi in [band(E[:j] + E[j + 1:], w)]]
        s.tests = T; return [band(E, w) for w in range(weeks)], (sum(inside) / len(inside) if inside else 0)
    def other_payments(s, weeks=13):
        """Payments the files do not hold: wages, bills, repairs, marketing and GST. Taken from the last three closed months and put on their usual day."""
        three = s.closed[-3:]; avg = lambda k: st.mean(s.L(k, m) for m in three); rows = {k: [0.0] * weeks for k in ('pay', 'bill', 'gst')}; c = s.asof.toordinal(); bill = avg('Lpf') + avg('Lrp') + avg('Lqlb') + avg('Lovh') + (st.mean(s.m('jms', m) for m in three) if s.has_sales else 0)
        for i in range(-1, 5):
            m = back(s.asof.replace(day=1), -i); before = back(m, 1); gst = s.m('jgs', before) if before <= s.asof else st.mean(s.m('jgs', x) for x in three)
            if before == s.asof.replace(day=1) and s.asof < month_end(s.asof): gst *= month_end(s.asof).day / s.asof.day
            for k, d, x in (('pay', month_end(m), avg('Llab')), ('bill', m.replace(day=s.set['bills_day']), bill), ('gst', m.replace(day=s.set['gst_day']), gst)):
                w = (d.toordinal() - c - 1) // 7
                if 0 <= w < weeks and d.toordinal() > c: rows[k][w] += x
        return rows
    def customers(s, when):
        """Every customer: what is owed, how late it is, how late this customer usually pays. And every open invoice."""
        c = s.asof.toordinal(); out, bills = [], []
        for k, n in CUSTOMER:
            mine = [x for x in s.inv if x[1] == k]; L = [e - b for _, _, a, b, e, _, _ in mine if e and e > c - 365]; row = [0.0] * 4
            for i, _, a, b, e, g, cr in mine:
                if e: continue
                x = (g - math.fsum(v for _, v in cr)) / LAKH; late = c - b; row[0 if late <= 0 else 1 if late <= 30 else 2 if late <= 60 else 3] += x; bills.append((n, i, dt.date.fromordinal(a), dt.date.fromordinal(b), max(late, 0), x, dt.date.fromordinal(max(c + 1, round(when.get(i, b))))))
            out.append((k, n, row, s.terms.get(k, 0), st.mean(L) if L else 0.0))
        return out, sorted(bills, key=lambda x: (-x[4], x[6]))
    def suppliers(s, when):
        c = s.asof.toordinal(); out = []; name = {a: b.replace(' (fictional)', '') for a, b in s.q('SELECT supplier_id, supplier_name FROM suppliers')}
        for i, u, t, a, p, r, b, e, v, n in s.po:
            if b and not e: out.append((name[u], i, n, dt.date.fromordinal(b), dt.date.fromordinal(b + t), max(0, c - b - t), v / LAKH, dt.date.fromordinal(max(c + 1, round(when.get(i, b + t))))))
        return sorted(out, key=lambda x: x[4])

    # ------------------------------------------------------------ money lost
    def hour_cost(s, m): m = min(m, s.last); return (s.L('Llab', m) + s.L('Lpf', m)) / max(1.0, s.m('run', m))
    def losses(s):
        """INR lakh by month for each kind of loss. True: booked cost. False: worked out with the rule on the last sheet."""
        s.months = [m for m in months(FIRST, 60) if m <= s.asof]; J = 'JOIN batches b USING(batch_id)'; share = {p: 1 - s.std[p] * s.v('t' + p, FIRST, s.asof) / s.v('r' + p, FIRST, s.asof) for p in P}
        bad = s.by_month(f"SELECT qa_decision_at, cost_inr/{LAKH} FROM material_consumption {J} WHERE batch_status='REJECTED'"); rew = defaultdict(float); proc = defaultdict(float)
        for d, h in s.q('SELECT finished_at, run_hours FROM batch_steps WHERE is_rework=1 AND finished_at IS NOT NULL'): m = day(d).replace(day=1); rew[m] += (h or 0) * s.hour_cost(m)
        for d, p, x in s.q(f"SELECT finished_at, b.product_id, rejected_tablets/{LAKH}.0 FROM batch_steps {J} WHERE step_status='COMPLETED' AND rejected_tablets>0 AND COALESCE(batch_status,'')<>'REJECTED'"): proc[day(d).replace(day=1)] += x * s.std[p]
        fix = s.by_month(f"SELECT finished_at, total_cost_inr/{LAKH} FROM maintenance_orders WHERE order_type='BREAKDOWN'"); canc = defaultdict(float)
        if s.has_sales:
            for d, p, x in s.q(f'SELECT cancelled_on, product_id, order_value_inr/{LAKH} FROM sales_orders WHERE cancelled_on IS NOT NULL'): canc[day(d).replace(day=1)] += x * share[p]
        overdue = [math.fsum(x) for x in zip(*(s.f.v[k] for k in ('jl1', 'jl2', 'jl3')))]; late = {m: math.fsum(overdue[(m - FIRST).days:(min(month_end(m), s.asof) - FIRST).days + 1]) * s.set['interest_pct_a_year'] / 36500 for m in s.months}; back_ = s.by_month(f'SELECT returned_on, credit_net_inr/{LAKH} FROM customer_returns') if s.has_sales else {}
        end = lambda m: min(month_end(m), s.asof)
        return [('Rejected Batches', 'Quality', True, 'Material in batches that quality rejected', {m: bad.get(m, 0) for m in s.months}), ('Breakdown Repairs', 'Engineering', True, 'Labour, parts and outside service of repair orders', {m: fix.get(m, 0) for m in s.months}),
                ('Breakdown Waiting Time', 'Engineering', False, 'Hours stopped x people and energy cost of a running hour', {m: s.v('brh', m, end(m)) * s.hour_cost(m) for m in s.months}), ('Tablets Rejected in Process', 'Production', False, 'Rejected tablets x standard material cost, without rejected batches', {m: proc.get(m, 0) for m in s.months}),
                ('Rework', 'Production', False, 'Hours of repeated steps x people and energy cost of a running hour', {m: rew.get(m, 0) for m in s.months}), ('Material above Standard Price', 'Purchasing', True, 'Goods received at the paid price less the standard price of April 2024, so part of it is inflation', {m: s.v('grv', m, end(m)) - s.v('std', m, end(m)) for m in s.months}),
                ('Customer Returns', 'Quality', True, 'Credit notes before GST', {m: back_.get(m, 0) for m in s.months}), ('Customers Paying Late', 'Sales', False, f"Overdue money x {s.set['interest_pct_a_year']}% interest a year", late), ('Cancelled Orders', 'Sales', False, 'Order value x margin after material', {m: canc.get(m, 0) for m in s.months})]
    def bad_batches(s, since):
        return s.q(f"""SELECT date(qa_decision_at), batch_id, product_name, rejection_reason, (SELECT SUM(cost_inr) FROM material_consumption c WHERE c.batch_id=b.batch_id)/{LAKH} FROM batches b JOIN products USING(product_id) WHERE batch_status='REJECTED' AND date(qa_decision_at)>=? ORDER BY 1 DESC""", since.isoformat())
    def breakdowns(s, since):
        """By machine: stops, hours, repair cost and cost of the waiting time."""
        rate = st.mean(s.hour_cost(m) for m in s.closed[-12:]); fix = dict(s.q(f"SELECT equipment_id, SUM(total_cost_inr)/{LAKH} FROM maintenance_orders WHERE order_type='BREAKDOWN' AND date(finished_at)>=? GROUP BY 1", since.isoformat()))
        rows = [(e, n, a, c, h, fix.get(e, 0.0), h * rate if a != 'UTILITY' else 0.0) for e, n, a, c, h in s.q("SELECT equipment_id, equipment_name, process_stage, COUNT(*), SUM(duration_minutes)/60.0 FROM equipment_downtime JOIN equipment USING(equipment_id) WHERE downtime_category='BREAKDOWN' AND date(started_at)>=? GROUP BY 1", since.isoformat())]
        return sorted(rows, key=lambda r: -r[5] - r[6])

    # ------------------------------------------------------------ products and the busiest machines
    def packing(s, a, b):
        """Hours on the packing lines for one lakh tablets, with changeover and stops."""
        A, B = a.isoformat(), (b + dt.timedelta(1)).isoformat(); op = {p: (h, q) for p, h, q in s.q(f'SELECT b.product_id, SUM((julianday(p.finished_at)-julianday(p.started_at))*24), SUM(p.packed_tablets)/{LAKH}.0 FROM packaging_operations p JOIN batches b USING(batch_id) WHERE p.finished_at>=? AND p.finished_at<? GROUP BY 1', A, B)}
        ch = dict(s.q("SELECT b.product_id, SUM(duration_minutes)/60.0 FROM equipment_downtime JOIN equipment USING(equipment_id) JOIN batches b USING(batch_id) WHERE process_stage='PACKAGING' AND downtime_category='CHANGEOVER AND CLEANING' AND started_at>=? AND started_at<? GROUP BY 1", A, B)); return {p: (op[p][0] + ch.get(p, 0.0), op[p][1]) for p in P}
    def load(s, a, b): return s.q("SELECT process_stage, COUNT(DISTINCT equipment_id), SUM(used_minutes)/60.0, SUM(available_minutes)/60.0 FROM capacity_daily JOIN equipment USING(equipment_id) WHERE date(work_date) BETWEEN ? AND ? AND process_stage<>'UTILITY' GROUP BY 1 ORDER BY SUM(used_minutes)*1.0/SUM(available_minutes) DESC", a.isoformat(), b.isoformat()) if s.q("SELECT 1 FROM sqlite_master WHERE name='capacity_daily'") else []

    # ------------------------------------------------------------ what if: the last 12 closed months as the base
    def base(s):
        ms = s.closed[-12:]; a, b = ms[0], month_end(ms[-1]); g = lambda k: math.fsum(s.L(k, m) for m in ms); kind = defaultdict(float)
        for p, k, x in s.q(f"SELECT product_id, CASE material_type WHEN 'API' THEN 'API' WHEN 'PACKAGING' THEN 'PACKAGING' ELSE 'OTHER' END, SUM(cost_inr)/{LAKH} FROM material_consumption JOIN materials USING(material_id) JOIN batches USING(batch_id) WHERE date(issued_at) BETWEEN ? AND ? GROUP BY 1, 2", a.isoformat(), b.isoformat()): kind[p, k] = x
        scale = g('Lmt') / math.fsum(kind.values()); x = [s.m('packed', m) for m in s.closed[1:]]; y = [s.L('Lpf', m) for m in s.closed[1:]]; mx, my = st.mean(x), st.mean(y); slope = math.fsum((i - mx) * (j - my) for i, j in zip(x, y)) / math.fsum((i - mx) ** 2 for i in x); pack = s.packing(a, b); load = [r for r in s.load(a, b) if r[0] == 'PACKAGING']; fit = load[0][2] / math.fsum(g('t' + p) * pack[p][0] / pack[p][1] for p in P) if load else 1.0          # so that today's load is the load of the capacity list
        return dict(months=ms, qty=[g('t' + p) for p in P], rev=[g('r' + p) for p in P], mat={k: [kind[p, k] * scale for p in P] for k in ('API', 'OTHER', 'PACKAGING')}, energy=g('Lpf'), moves=min(1.0, max(0.0, slope * mx / my)), people=g('Llab'), repairs=g('Lrp'), other=g('Lqlb') + g('Lovh'), dep=g('Ldep'),
                    yield_=s.v('yld', a, b), bad=math.fsum(math.fsum([float(z[4] or 0)]) for z in s.bad_batches(a) if z[0] <= b.isoformat()), rejects=s.v('rejp', a, b), hours=[pack[p][0] / pack[p][1] * fit for p in P], room=load[0][3] if load else 0.0, owed=st.mean(s.v('jar', month_end(m), month_end(m)) for m in ms), stock=st.mean(s.v('Win', month_end(m), month_end(m)) for m in ms), due=st.mean(s.v('due', month_end(m), month_end(m)) for m in ms), gst=(math.fsum(s.m('jgr', m) for m in ms) / math.fsum(s.m('jnt', m) for m in ms)) if s.has_sales else 1.0, bought=math.fsum(s.m('pur', m) - s.m('prt', m) for m in ms))

    # ------------------------------------------------------------ what needs action
    # id, area, name, bad side (+1 high is bad), days in one block, owner
    WATCH = [('packed', 'Production', 'Tablets Packed', -1, 7, 'Production'), ('yld', 'Production', 'Batch Yield', -1, 7, 'Production'), ('rj5', 'Production', 'Compression Rejection', 1, 7, 'Production'), ('rj7', 'Production', 'Packing Rejection', 1, 7, 'Production'), ('rejp', 'Quality', 'Batch Rejection', 1, 28, 'Quality'), ('rft', 'Quality', 'Right First Time', -1, 28, 'Quality'), ('oos', 'Quality', 'OOS', 1, 7, 'Quality'), ('dev', 'Quality', 'Deviations Raised', 1, 7, 'Quality'), ('dop', 'Quality', 'Open Deviations', 1, 7, 'Quality'), ('tat', 'Quality', 'Packing to QA Release', 1, 7, 'Quality'),
             ('oep', 'Engineering', 'Compression OEE', -1, 7, 'Engineering'), ('oek', 'Engineering', 'Packing OEE', -1, 7, 'Engineering'), ('brh', 'Engineering', 'Breakdown Hours', 1, 7, 'Engineering'), ('pmc', 'Engineering', 'PM Compliance', -1, 28, 'Engineering'), ('kpt', 'Utilities', 'Power per 1000 Tablets', 1, 7, 'Engineering'), ('abp', 'People', 'Absenteeism', 1, 7, 'HR'), ('ot', 'People', 'Overtime', 1, 7, 'Production'),
             ('otp', 'Purchasing', 'Supplier Delivery on Time', -1, 28, 'Purchasing'), ('ppv', 'Purchasing', 'Price over Standard', 1, 28, 'Purchasing'), ('srm', 'Stock', 'Material Stock', 1, 7, 'Stores'), ('sfg', 'Stock', 'Finished Goods Stock', 1, 7, 'Sales'), ('rev', 'Sales', 'Revenue', -1, 7, 'Sales'), ('jot', 'Sales', 'Delivered by the Asked Day', -1, 28, 'Sales'), ('jer', 'Sales', 'Win Rate', -1, 28, 'Sales'), ('jod', 'Cash', 'Overdue from Customers', 1, 7, 'Finance')]
    def blocks(s, k, w, n, end): return [s.f.value(k, end - dt.timedelta(w * (i + 1) - 1), end - dt.timedelta(w * i)) for i in range(n)][::-1]
    @staticmethod
    def limits(x):
        """Usual range from the figure's own past: the average, and how much it moves from one block to the next."""
        a = st.mean(x); d = 2.66 * st.mean(abs(p - q) for p, q in zip(x, x[1:])); return a - d, a + d
    def watch(s, end=None):
        end = end or s.asof; out = []
        for k, area, name, side, w, owner in s.WATCH:
            if k[0] == 'j' and not s.has_sales: continue
            x = s.blocks(k, w, 27 if w == 7 else 14, end)
            if any(v == '' for v in x): continue
            lo, hi = s.limits(x[:-1]); unit = M.ITEM[k][2]; lo = max(0, lo) if k != 'ppv' else lo; hi = min(100, hi) if unit == '%' and k != 'ppv' else hi; now = x[-1]; bad = (now > hi) if side > 0 else (now < lo); out.append(dict(k=k, area=area, name=name, unit=unit, side=side, days=w, owner=owner, x=x, lo=lo, hi=hi, now=now, bad=bad, dec=M.ITEM[k][5]))
        return out
    def worth(s, r):
        """INR lakh of the distance to the usual average in this block, where the plant's own books allow a sum."""
        a, b = s.asof - dt.timedelta(r['days'] - 1), s.asof; gap = abs(r['now'] - st.mean(r['x'][:-1])); std = st.mean(s.std.values()); k = r['k']
        if k == 'yld': return gap / 100 * s.v('could', a, b) * std
        if k in ('rj5', 'rj7'): return gap / 100 * s.v('packed', a, b) * std
        if k == 'rejp': n = s.q('SELECT COUNT(*), SUM(x) FROM (SELECT (SELECT SUM(cost_inr) FROM material_consumption c WHERE c.batch_id=b.batch_id) x FROM batches b WHERE batch_status=? AND date(qa_decision_at) BETWEEN ? AND ?)', 'REJECTED', a.isoformat(), b.isoformat())[0]; return (n[1] or 0) / LAKH * gap / r['now'] if r['now'] else None
        if k == 'brh': return gap * s.hour_cost(s.last)
        if k == 'kpt': return gap * s.v('packed', a, b) * 100 * s.v('pow', a, b) / max(1, s.v('grd', a, b))
        if k == 'ppv': return gap / 100 * s.v('std', a, b)
        return None
    def flags_past(s, weeks=52): return [sum(r['bad'] for r in s.watch(s.asof - dt.timedelta(7 * i))) for i in range(weeks)]
    def next_day(s, n):
        """The n-th working day after the last data day. Sundays and plant holidays do not count."""
        if not hasattr(s, 'free'): s.free = {day(d) for d, in s.q("SELECT calendar_date FROM calendar WHERE day_type<>'WORKING'")}
        d = s.asof
        while n: d += dt.timedelta(1); n -= d.weekday() != 6 and d not in s.free
        return d
    DO = {'packed': 'Find out why packing fell', 'yld': 'Find the yield loss', 'rj5': 'Check the presses for rejects', 'rj7': 'Check the packing lines for rejects', 'rejp': 'Review the rejected batches', 'rft': 'Review repeated steps', 'oos': 'Review the OOS results', 'dev': 'Look for a common cause in the new deviations', 'dop': 'Close old deviations', 'tat': 'Speed up batch release', 'oep': 'Review lost time on the presses', 'oek': 'Review lost time on the packing lines', 'brh': 'Review the breakdowns', 'pmc': 'Catch up on planned service', 'kpt': 'Find the extra power use', 'abp': 'Check absence by department', 'ot': 'Review overtime',
          'otp': 'Talk to the late suppliers', 'ppv': 'Check the prices paid', 'srm': 'Hold back material orders that can wait', 'sfg': 'Move finished goods stock', 'rev': 'Find out why sales fell', 'jot': 'Review late customer deliveries', 'jer': 'Review the lost enquiries', 'jod': 'Collect overdue money'}
    def actions(s):
        """What a manager should do next: figures outside their usual range, money that is late, and the alarms of the forecasts."""
        out = []; add = lambda area, what, now, usual, lakh, owner, n, first=1: out.append(dict(area=area, what=what, now=now, usual=usual, lakh=lakh, owner=owner, due=s.next_day(n), first=first)); f = lambda x, d: f'{x:,.{d}f}'; c = s.asof.toordinal(); many = lambda n, one, d: f'1 {one}, {d} day' + ('' if d == 1 else 's') + ' late' if n == 1 else f'{n} {one}s, up to {d} days late'
        s.seen = s.watch()
        for r in s.seen:
            if r['bad'] and r['k'] != 'jod': d = 0 if r['unit'] in ('Nos', 'Hrs', 'INR Lakh') else 1; u = '' if r['unit'] == 'Nos' else ' %' if r['unit'] == '%' else ' lakh' if r['unit'] == 'INR Lakh' else ' ' + r['unit']; add(r['area'], s.DO[r['k']], f(r['now'], d) + u, f"{f(r['lo'], d)} to {f(r['hi'], d)}{u}", s.worth(r), r['owner'], 5)
        if s.has_sales:
            s.cash_facts(); _, _, when = s.cash(s.asof); s.who, s.bills = s.customers(when)
            late = sorted(((n, [b for b in s.bills if b[0] == n and b[4]]) for n in WHO.values()), key=lambda x: -math.fsum(b[5] for b in x[1]))
            for n, b in late[:3]:
                x = math.fsum(q[5] for q in b)
                if x >= 10 or b and max(q[4] for q in b) >= 7: add('Cash', f'Collect from {n}', many(len(b), 'invoice', max(q[4] for q in b)), '', x, 'Finance', 2)
            o = [(c - r, v / LAKH) for _, a, r, x, z, v in s.ord if not x and not z and r < c]
            if o: add('Sales', 'Ship the late customer orders', many(len(o), 'order', max(x for x, _ in o)), '', math.fsum(v for _, v in o), 'Stores', 1)
            p = [(c - p, v / LAKH) for _, _, _, a, p, r, b, e, v, _ in s.po if not r and p < c]
            if p: add('Purchasing', 'Chase the late deliveries', many(len(p), 'order', max(x for x, _ in p)), '', math.fsum(v for _, v in p), 'Purchasing', 1)
        if s.f.v.get('Yhr') and s.q("SELECT 1 FROM sqlite_master WHERE name='safety_actions'"):
            n = s.asof.isoformat(); late = [x for x, in s.q('SELECT CAST(julianday(?1)-julianday(date(due_date)) AS INT) FROM safety_actions WHERE completed_on IS NULL AND date(due_date)<?1', n)]
            if late: add('Safety', 'Finish the late safety actions', many(len(late), 'action', max(late)), '', None, 'Plant Head', 1, 0)
            old = s.q("SELECT CAST(julianday(?1)-julianday(date(MIN(generated_on))) AS INT), SUM(quantity_kg) FROM waste_records WHERE hazard_class='HAZARDOUS' AND disposed_on IS NULL", n)[0]
            if old[0] and old[0] >= 75: add('Environment', 'Send the hazardous waste away', f'oldest {old[0]} days in the store, {old[1]:,.0f} kg', '90 days at most', None, 'Engineering', 1, 0)
            for t, who, d in s.q('SELECT obligation, owner_department, CAST(julianday(date(due_date))-julianday(?1) AS INT) FROM compliance_tasks WHERE done_on IS NULL AND julianday(date(due_date))-julianday(?1)<=7 ORDER BY due_date', n): add('Compliance', t, f'{-d} days late' if d < 0 else f'due in {d} days', '', None, who, 1 if d < 2 else 2, 0)
        y = back(fy_start(s.asof), -12); p = s.home / '7_mis' / f'aop_{y.year}-{(y.year + 1) % 100:02d}.json'
        if (y - s.asof).days <= 45 and p.exists():
            j = json.loads(p.read_text(encoding='utf-8'))
            if j.get('status') != 'Approved': add('Finance', f"Approve the plan for {j['year'][2:]}", f"still a draft, {(y - s.asof).days} days left", '', None, 'Plant Head', 3)
        t = s.home / '6_analysis' / 'today.json'; t = json.loads(t.read_text(encoding='utf-8')) if t.exists() else {}
        if str(t.get('data_until', ''))[:10] in (s.asof.isoformat(), (s.asof + dt.timedelta(1)).isoformat()):
            names = dict(s.q('SELECT equipment_id, equipment_name FROM equipment'))
            for a in t.get('alarms', []): b = a['kind'] == 'BATCH'; add('Quality' if b else 'Engineering', f"Test batch {a['item']} before packing" if b else f"Service {names.get(a['item'], a['item'])}", ('over 98' if a['risk_pct'] > 98 else f"{a['risk_pct']:.0f}") + ' % risk of ' + ('failing' if b else 'a breakdown'), f"{a['usual_pct']:.0f} %", (a.get('worth_inr') or 0) / LAKH, 'Quality' if b else 'Engineering', 1)
            for x in t.get('lab', []):              # too late to save the packing cost, but the result is still needed soon
                if x.get('packed') and x['fail_pct'] >= 50:
                    risk = 'over 98' if x['fail_pct'] > 98 else f"{x['fail_pct']:.0f}"
                    add('Quality', f"Test batch {x['batch']} first in the laboratory", f'{risk} % risk of failing, already packed', f"{x['usual_pct']:.0f} %", None, 'Quality', 1)
            rest = []
            for r in t.get('stock', []):
                left = r.get('days_left'); use = r.get('use_per_day') or 0
                if left is None or not use: continue
                todo = str(r['action'])                 # decided once, in ml/prescribe.py, so the slide and this list say the same
                if todo.startswith('TEST'):
                    add('Stock', f"Test the waiting lots of {r['name']} first", f"{left:.1f} days of stock, {r['in_test']:,.0f} {r['unit']} in the lab", '', None, 'Quality', 1, 0)
                    if 'ORDER' in todo: rest.append((r['name'], left + r['in_test'] / use))
                elif todo.startswith('CHASE') and r['risk_pct'] >= 25: add('Stock', f"Chase the open order for {r['name']}", f"{left:.0f} days of stock left", f"{r['lead_days']:.0f} days to deliver", None, 'Purchasing', 1, 0)
                elif todo.startswith('ORDER') and left < r['lead_days']: add('Stock', f"Order {r['name']}", f"{left:.0f} days of stock left", f"{r['lead_days']:.0f} days to deliver", None, 'Purchasing', 1, 0)
                elif todo.startswith('ORDER'): rest.append((r['name'], left))
            if rest: x = [n for n, _ in rest]; d = [l for _, l in rest]; add('Stock', 'Order ' + (', '.join(x[:-1]) + ' and ' if len(x) > 1 else '') + x[-1], f'{min(d):.0f} to {max(d):.0f} days of stock left' if len(d) > 1 else f'{d[0]:.0f} days of stock left', '', None, 'Purchasing', 2)
        return sorted(out, key=lambda r: (r['due'], r['first'], -(r['lakh'] or 0)))[:s.set['actions_on_the_page']]

    # ------------------------------------------------------------ decisions
    def measures(s):
        """Figures by which a decision can be judged: name, daily top, daily bottom, factor, good side, INR lakh a day for one unit."""
        n = s.f.n; one = [1.0] * n; v = s.f.v; add = lambda *k: [math.fsum(x) for x in zip(*(v[i] for i in k))]; a = back(s.asof, 12) + dt.timedelta(1); days = (s.asof - a).days + 1; std = st.mean(s.std.values()); V = lambda k: s.v(k, a, s.asof); J = s.has_sales
        brh = add(*[f'b{x}' for x in M.AREAS]); packed = add(*P); bad = [float(x[4] or 0) for x in s.bad_batches(a)]; repair = math.fsum(float(x) for x, in s.q("SELECT total_cost_inr FROM maintenance_orders WHERE order_type='BREAKDOWN' AND date(finished_at)>=?", a.isoformat())) / LAKH; grv = add(*[f'g{k}' for k, _ in M.KIND])
        out = [('Batches Rejected, %', v['rej'], [x + y for x, y in zip(v['rel'], v['rej'])], 100, -1, (st.mean(bad) if bad else 0) * V('dec') / days / 100), ('Batch Yield, %', v['decided'], v['could'], 100, 1, V('could') / days * std / 100), ('Breakdown Hours a Day', brh, one, 1, -1, s.hour_cost(s.last) + repair / max(1, V('brh'))),
               ('Power per 1000 Tablets, kWh', add('grd', 'dgp'), packed, .01, -1, V('packed') / days * 100 * V('pow') / max(1, V('grd'))), ('Material Price above Standard, %', [x - y for x, y in zip(grv, v['std'])], v['std'], 100, -1, V('std') / days / 100), ('Tablets Packed a Day, Lakh', packed, one, 1, 1, None), ('Overtime Hours a Day', v['ot'], one, 1, -1, None), ('Supplier Deliveries on Time, %', v['ont'], v['dlv'], 100, 1, None), ('Right First Time, %', v['rftn'], [x + y for x, y in zip(v['rel'], v['rej'])], 100, 1, None)]
        if J: out += [('Overdue from Customers, INR Lakh', add('jl1', 'jl2', 'jl3'), one, 1, -1, s.set['interest_pct_a_year'] / 36500), ('Orders Delivered on Time, %', v['jdt'], v['jdn'], 100, 1, None)]
        return out
    def proposals(s):
        """The actions that the analysis suggests. The low worth counts material only; the high one adds lost sales, which a plant with free hours does not lose."""
        p = s.home / '6_analysis' / 'results.json'
        try: return [(a['action'], a['owner'], a['low'], a['high']) for a in json.loads(p.read_text(encoding='utf-8'))['actions']]
        except (OSError, ValueError, KeyError): return []
