#!/usr/bin/env python3
"""Management review packs: weekly, monthly, quarterly, yearly. Each pack is one Excel, one PowerPoint and one Word file with the same figures.

  python3 code/review.py run                    make every pack whose period has ended and that is not there yet (done by every scheduled run)
  python3 code/review.py run --kind monthly --period 2026-11-01 --again      make one pack again
  python3 code/review.py status

Files: 8_reviews/<Weekly|Monthly|Quarterly|Yearly>/<period>/. Targets, owners and due days: settings/review.json.
This file holds the figures, the rules and the words. review_excel.py, review_slides.py and review_word.py only draw them.
A month, quarter or year is reviewed only when all its month-end cost files are in. A finished pack is a record and is not changed by later runs.
"""
import argparse, datetime as dt, json, math, os, sys, time, zipfile
from pathlib import Path
import mis as M, finance as F
from mis import per, PRODUCT, COSTS, FIXED, DONE, LAKH, FIRST, MACHINE, month_end, back, fy_start, day
OPEX = ['lab', 'pow', 'ful', 'mnt', 'qlb', 'ovh']; VAR = ['pow', 'ful', 'mnt']; ALL = F.ORDER
KINDS = {'weekly': 'Weekly', 'monthly': 'Monthly', 'quarterly': 'Quarterly', 'yearly': 'Yearly'}
raw = lambda k, n, u='INR Lakh': (k, n, u, 'raw:', 1, 2, ''); calc = lambda k, n, how, u='INR Lakh', d=2, look='': (k, n, u, '=' + how, 1, d, look); plus = lambda ks: '+'.join('{%s}' % k for k in ks)
B1 = '/({dS}>={days}-0.5)'; B2 = '/({dC}>={days}-0.5)'                       # a budget counts only when every day of the period has one
X = [raw('dS', 'Sales Budget Days', 'Days'), raw('dC', 'Cost Budget Days', 'Days'), *[raw('dc' + k, f'Budget per Day: {F.HEADS[k]}') for k in ALL], *[raw('dq' + p, f'Budget Quantity per Day: {n}', 'Lakh Tab') for p, n in PRODUCT], *[raw('dr' + p, f'Budget Revenue per Day: {n}') for p, n in PRODUCT],
 *[('pl' + p, f'Production Plan: {n}', 'Lakh Tab', per('planned_start', 'SUM(order_quantity_tablets)', 'production_orders', f"product_id='{p}'"), LAKH, 2, '') for p, n in PRODUCT],
 ('evr', 'Room Readings', 'Nos', per('reading_at', 'COUNT(*)', 'environmental_monitoring'), 1, 0, ''), ('evx', 'Room Readings out of Limit', 'Nos', per('reading_at', 'SUM(is_excursion)', 'environmental_monitoring'), 1, 0, ''), calc('evp', 'Room Readings out of Limit', '{evx}/{evr}*100', '%', 2),
 *[calc('BC' + k, F.HEADS[k], '{dc%s}%s' % (k, B2)) for k in ALL], *[calc('BR' + p, n, '{dr%s}%s' % (p, B1)) for p, n in PRODUCT], *[calc('BQ' + p, n, '{dq%s}%s' % (p, B1), 'Lakh Tab') for p, n in PRODUCT], calc('BRT', 'Sales Budget', plus('BR' + p for p, _ in PRODUCT)), calc('BQT', 'Quantity Budget', plus('BQ' + p for p, _ in PRODUCT), 'Lakh Tab'),
 calc('Bmt', 'Material Budget', '{BCrm}+{BCpm}'), calc('Bgm', 'Gross Margin Budget', '{BRT}-{Bmt}'), calc('Bgp', 'Gross Margin Budget %', '{Bgm}/{BRT}*100', '%', 1), calc('Box', 'Operating Expense Budget', plus('BC' + k for k in OPEX)), calc('Beb', 'EBITDA Budget', '{Bgm}-{Box}'), calc('Bep', 'EBITDA Budget %', '{Beb}/{BRT}*100', '%', 1), calc('Bei', 'EBIT Budget', '{Beb}-{BCdep}'), calc('Bto', 'Total Cost Budget', plus('BC' + k for k in ALL)),
 calc('Vex', 'Power, Fuel and Repairs', plus(VAR)), calc('Bve', 'Power, Fuel and Repairs Budget', plus('BC' + k for k in VAR)), calc('Ctr', 'Contribution before Fixed Cost', '{Lgm}-{Vex}'), calc('Bct', 'Contribution Budget', '{Bgm}-{Bve}')]
F.LINES.update({x[0]: x for x in X})
# Section > figures: id, +1 more is better / -1 less is better / 0 no judgement, target: another figure, 'set' for settings/review.json, None
SECTIONS = [
 ('Production', [('packed', 1, 'plan'), ('ach', 1, 'set'), ('bpk', 0, None), ('wip', 0, None), ('yld', 1, 'set'), ('rj5', -1, 'set'), ('rj6', -1, 'set'), ('rj7', -1, 'set')]),
 ('Quality', [('rel', 0, None), ('rej', 0, None), ('rejp', -1, 'set'), ('rft', 1, 'set'), ('tat', -1, 'set'), ('oos', 0, None), ('dev', 0, None), ('d1', -1, 'set'), ('dop', -1, 'set'), ('cap', 0, None), ('cop', -1, 'set'), ('evp', -1, 'set')]),
 ('Engineering', [('oep', 1, 'set'), ('oek', 1, 'set'), ('brk', 0, None), ('brh', 0, None), ('mttr', -1, 'set'), ('mtbf', 1, 'set'), ('pmc', 1, 'set')]),
 ('Supply Chain', [('pov', 0, None), ('grv', 0, None), ('otp', 1, 'set'), ('ppv', -1, 'set'), ('ret', 0, None), ('srm', 0, None), ('sfg', 0, None), ('Win', 0, None), ('Wid', -1, 'set'), ('due', 0, None), ('ovd', -1, 'set')]),
 ('Sales', [('rev', 1, 'BRT'), ('tab', 1, 'BQT'), ('prc', 0, None), ('dom', 0, None), ('exp', 0, None), ('exs', 0, None)]),
 ('Finance', [('Lrv', 1, 'BRT'), ('Lmt', -1, 'Bmt'), ('Lgm', 1, 'Bgm'), ('Lgp', 1, 'Bgp'), ('Vex', -1, 'Bve'), ('Ctr', 1, 'Bct'), ('Lox', -1, 'Box'), ('Leb', 1, 'Beb'), ('Lep', 1, 'Bep'), ('Lei', 1, 'Bei'), ('tot', -1, 'Bto')]),
 ('People & Energy', [('pre', 0, None), ('abp', -1, 'set'), ('ot', 0, None), ('tpm', 0, None), ('kwh', 0, None), ('kpt', -1, 'set')])]
FULL = ['Lox', 'Leb', 'Lep', 'Lei', 'tot']; NOT_WEEK = FULL + ['Wid', 'ach']; WEEK_ONLY = ['Vex', 'Ctr']      # fixed cost is known by month only
NAME = {'wip': 'Batches in Process (Closing)', 'rev': 'Net Sales', 'tab': 'Quantity Sold', 'prc': 'Net Sales per 1000 Tablets', 'dop': 'Open Deviations (Closing)', 'cop': 'Open CAPA (Closing)', 'due': 'Payables (Closing)', 'ovd': 'Payables Overdue (Closing)', 'd1': 'Critical Deviations', 'packed': 'Tablets Packed', 'ach': 'Plan Achieved', 'Win': 'Total Inventory (Closing)', 'srm': 'Material Stock (Closing)', 'sfg': 'Finished Goods Stock (Closing)', 'Vex': 'Power, Fuel and Repairs', 'pre': 'Man-days Present', 'ot': 'Overtime', 'tot': 'Total Cost', 'grv': 'Goods Received Value', 'pov': 'Purchase Order Value', 'ppv': 'Purchase Price over Standard'}
SCORE = ['packed', 'yld', 'rejp', 'rft', 'd1', 'dop', 'oep', 'oek', 'pmc', 'otp', 'rev', 'Ctr', 'Leb', 'Lep', 'tot', 'abp', 'kpt']
TARGETS = dict(ach=97, yld=96, rj5=1.3, rj6=.5, rj7=1.1, rejp=1, rft=98, tat=8, d1=0, dop=10, cop=6, evp=1, oep=60, oek=65, mttr=2, mtbf=110, pmc=95, otp=85, ppv=3, Wid=50, ovd=5, abp=2, kpt=3.5)
OWNER = {'Production': 'Head - Production', 'Quality': 'Head - Quality', 'Engineering': 'Head - Engineering', 'Supply Chain': 'Head - Supply Chain', 'Sales': 'Head - Sales', 'Finance': 'Head - Finance', 'People & Energy': 'Head - HR & Utilities'}
ACT = dict(packed='Agree a recovery plan for {x}', ach='Agree a recovery plan for {x}', yld='Review yield loss by stage, starting with {x}', rj5='Check punch wear and press settings', rj6='Check spray rate and pan load', rj7='Check blister forming and camera rejects', rejp='Close the investigation of {x}', rft='Close the investigation of {x}', tat='Release the laboratory queue by batch age', d1='Complete root cause and CAPA for every critical deviation', dop='Close open deviations by age, oldest first', cop='Close CAPA past the due date, starting with {x}', evp='Check air handling in {x}', oep='Cut stops on {x}', oek='Cut stops on {x}', mttr='Keep critical spares at the line for {x}', mtbf='Review wear history of {x}', pmc='Fix the preventive maintenance calendar with production for {x}',
 otp='Agree a delivery plan with {x}', ppv='Renegotiate price with {x}', Wid='Cut slow stock, starting with {x}', ovd='Clear overdue invoices, starting with {x}', rev='Recover sales of {x}', tab='Recover sales of {x}', Lrv='Recover sales of {x}', Lmt='Review material use against standard for {x}', Lgm='Review margin of {x}', Lgp='Review margin of {x}', Vex='Review {x} spending', Ctr='Review {x}', Lox='Review {x} spending', Leb='Review {x}', Lep='Review {x}', Lei='Review {x}', tot='Review {x} spending', abp='Review absence in {x}', kpt='Review idle running of compressors and chillers')
FIRSTLY = ['Leb', 'Ctr', 'Lep', 'Lei', 'Lgm', 'rejp', 'd1', 'packed', 'oep', 'oek', 'otp', 'rev', 'pmc', 'dop', 'yld', 'ovd', 'tot', 'Lox', 'cop', 'rft', 'tat', 'ppv']                      # what a review must talk about first
SAME = [{'rev', 'tab', 'Lrv'}, {'Leb', 'Lep', 'Lei', 'Ctr', 'Lgm', 'Lgp'}, {'packed', 'ach'}, {'rejp', 'rft'}, {'Lox', 'tot', 'Vex'}, {'mttr', 'mtbf'}]                      # one action for figures that tell the same story

class Review(F.Finance):
    def __init__(s, home=M.HOME, now=None):
        super().__init__(home, now); p = s.home / 'settings' / 'review.json'; d = dict(targets=TARGETS, amber_within_pct=5, owners=OWNER, due_days=dict(weekly=7, monthly=21, quarterly=30, yearly=45))
        if not p.exists(): p.parent.mkdir(exist_ok=True); p.write_text(json.dumps(d, indent=1), encoding='utf-8')
        s.set = {**d, **json.loads(p.read_text(encoding='utf-8'))}
    def budgets(s):
        super().budgets()
        for new, old, flag in [('dS', 'sf', 'sf'), ('dC', 'yf', 'yf')] + [('dc' + k, 'y' + k, 'yf') for k in ALL] + [(a + p, b + p, 'sf') for p, _ in PRODUCT for a, b in (('dq', 'bq'), ('dr', 'br'))]:
            v = [0.0] * s.n
            for i, d in enumerate(s.days): j = (d.replace(day=1) - FIRST).days; v[i] = (1.0 if old == flag else s.v[old][j] / month_end(d).day) if j >= 0 and s.v[flag][j] else 0.0
            s.v[new] = v

    # ------------------------------------------------------------ periods
    def firsts(s, r):
        a, b = r; d = a.replace(day=1); out = []
        while d <= b: out.append(d); d = back(d, -1)
        return out
    def span(s, kind, d):
        """The period of a kind that holds day d."""
        if kind == 'weekly': a = d - dt.timedelta(d.weekday()); return a, a + dt.timedelta(6)
        if kind == 'monthly': return d.replace(day=1), month_end(d)
        if kind == 'yearly': a = fy_start(d); return a, back(a, -12) - dt.timedelta(1)
        a = back(fy_start(d), -((d.month - 4) % 12 // 3 * 3)); return a, back(a, -3) - dt.timedelta(1)
    def before(s, kind, r): return s.span(kind, r[0] - dt.timedelta(1))
    def ly(s, kind, r): return (r[0] - dt.timedelta(364), r[1] - dt.timedelta(364)) if kind == 'weekly' else (back(r[0], 12), back(r[1], 12))
    def label(s, kind, r):
        a, b = r; fy = lambda d: f'FY{fy_start(d).year}-{(fy_start(d).year + 1) % 100:02d}'
        return f'Week {a.isocalendar()[1]}, {a:%d %b} - {b:%d %b %Y}' if kind == 'weekly' else f'{a:%B %Y}' if kind == 'monthly' else fy(a) if kind == 'yearly' else f'Q{(a.month - 4) % 12 // 3 + 1} {fy(a)}'
    def short(s, kind, r): a = r[0]; return f'W{a.isocalendar()[1]:02d}' if kind == 'weekly' else f'{a:%b-%y}' if kind == 'monthly' else s.label(kind, r).replace('FY20', 'FY')
    def slug(s, kind, r): a = r[0]; return f'{a.isocalendar()[0]}-W{a.isocalendar()[1]:02d}' if kind == 'weekly' else f'{a:%Y-%m}' if kind == 'monthly' else s.label(kind, r).replace(' ', '_') if kind == 'quarterly' else s.label(kind, r)
    def last(s, kind):
        """Newest period that is complete: all days in, and for months and longer all cost files in."""
        r = s.span(kind, s.asof)
        while r[1] > s.asof or (kind != 'weekly' and not all(d in s.closed for d in s.firsts(r))): r = s.before(kind, r)
        return r if r[0] >= FIRST else None

    # ------------------------------------------------------------ figures
    def val(s, k, r): return '' if not r or r[0] < FIRST or r[1] > s.asof else s.value(k, *r)
    def name(s, k): return NAME.get(k) or M.ITEM[k][1]
    def unit(s, k): return M.ITEM[k][2]
    def dec(s, k): return M.ITEM[k][5]
    def text(s, k, v, unit=True):
        if v == '' or v is None: return '-'
        t = f'{v:,.{s.dec(k)}f}'; t = t[1:] if float(t.replace(',', '')) == 0 and t[0] == '-' else t; u = s.unit(k); return t + '%' if u == '%' else t if not unit or u == 'Nos' else f'INR {t} lakh' if u == 'INR Lakh' else f'{t} lakh tablets' if u == 'Lakh Tab' else f'INR {t}' if u == 'INR' else f'{t} {u.lower() if u in ("Hrs", "Days") else u}'
    def lines(s, kind): return [(sec, [x for x in ls if not (x[0] in NOT_WEEK if kind == 'weekly' else x[0] in WEEK_ONLY)]) for sec, ls in SECTIONS]
    def target(s, k, t, r): return '' if t is None else float(s.set['targets'].get(k, TARGETS.get(k, 0))) if t == 'set' else s.val(t, r)
    def judge(s, good, a, t):
        """2 on target, 1 close, 0 missed, None not judged; and the distance in percent, plus is better."""
        if '' in (a, t) or not good: return None, 0
        if t == 0: return (2 if a * good >= 0 else 0), (0 if a * good >= 0 else -100 - abs(a))
        g = (a - t) / abs(t) * 100 * good; return (2 if g >= -1e-9 else 1 if g >= -s.set['amber_within_pct'] else 0), g
    def rows(s, kind, r):
        out = {}
        for sec, ls in s.lines(kind):
            for k, good, t in ls: a, tv = s.val(k, r), s.target(k, t, r); st, g = s.judge(good, a, tv); out[k] = dict(k=k, sec=sec, good=good, t=t, name=s.name(k), unit=s.unit(k), target=tv, actual=a, prev=s.val(k, s.before(kind, r)), ly=s.val(k, s.ly(kind, r)), status=st, gap=g)
        return out
    def misses(s, rows, r, n=8):
        """Missed figures, worst first, one for each story."""
        q = sorted((x for x in rows.values() if x['status'] in (0, 1)), key=lambda x: (x['status'], x['gap'])); out = []; used = []
        q.sort(key=lambda x: (x['status'], FIRSTLY.index(x['k']) if x['k'] in FIRSTLY else 99, x['gap']))
        for x in q:
            g = next((i for i, z in enumerate(SAME) if x['k'] in z), None)
            if g is not None and g in used: continue
            used.append(g); out.append({**x, **s.why(x['k'], r)})
        return out[:n]
    def hits(s, rows, n=6):
        q = sorted((x for x in rows.values() if x['status'] == 2 and x['t'] and x['actual'] != ''), key=lambda x: -x['gap']); out = []; used = []; q.sort(key=lambda x: x['k'] not in SCORE)
        for x in q:
            g = next((i for i, z in enumerate(SAME) if x['k'] in z), None)
            if g is not None and g in used: continue
            used.append(g); out.append(x)
        return out[:n]
    def top(s, sql, *a): q = s.q(sql, *a); return tuple(z.replace(' (fictional)', '') if isinstance(z, str) else z for z in q[0]) if q and q[0][0] is not None else None
    def why(s, k, r):
        """The largest single reason in the records behind a missed figure: x is the name used in the action, cause the sentence."""
        a, b = r[0].isoformat(), (r[1] + dt.timedelta(1)).isoformat(); P = dict(PRODUCT); f1 = lambda v: f'{v:,.1f}'; w = (a, b); x, c = 'the largest item', ''
        if k in ('packed', 'ach'): p = min(P, key=lambda p: s.val(p, r) - s.val('pl' + p, r)); x = P[p]; c = f'{x}: {f1(s.val(p, r))} lakh packed against {f1(s.val("pl" + p, r))} lakh planned'
        elif k in ('rejp', 'rft', 'yld'):
            q = s.top("SELECT o.product_id, COUNT(*) n FROM batches b JOIN production_orders o USING(production_order_id) WHERE b.batch_status='REJECTED' AND b.qa_decision_at>=? AND b.qa_decision_at<? GROUP BY 1 ORDER BY 2 DESC", *w); n = s.val('rej', r)
            if q and k != 'yld': x = f'{n:.0f} rejected batch' + ('' if n == 1 else 'es'); c = f'{n:.0f} batch{"" if n == 1 else "es"} rejected, {q[1]} of them {P[q[0]]}'
            elif k == 'yld': st = max((('Compression', 'rj5'), ('Coating', 'rj6'), ('Packing', 'rj7')), key=lambda z: s.val(z[1], r)); x = st[0].lower(); c = f'Highest loss is in {x}: {s.val(st[1], r):.1f}% rejected'
            else: c = f'{s.val("rft", r):.1f}% of batches were released without rework'
        elif k in ('d1', 'dop'):
            q = s.top("SELECT root_cause_category, COUNT(*) FROM deviations WHERE raised_at>=? AND raised_at<?" + (" AND severity='CRITICAL'" if k == 'd1' else '') + ' GROUP BY 1 ORDER BY 2 DESC', *w)
            if q: n = s.val('d1' if k == 'd1' else 'dev', r); u = q[0].lower(); c = ('Its root cause' if n == 1 else f'The root cause of {q[1]} of {n:.0f}') + ' is still under investigation' if u == 'under investigation' else f'Most common root cause is {u}, {q[1]} of {n:.0f}'
        elif k == 'cop':
            q = s.top("SELECT owner_department, COUNT(*) FROM capas WHERE opened_date<?2 AND (completed_date IS NULL OR completed_date>=?2) AND ?1<>'' GROUP BY 1 ORDER BY 2 DESC", *w)
            if q: x = q[0].title(); c = f'{x} holds {q[1]} of the open CAPA'
        elif k == 'evp':
            q = s.top('SELECT room_id, SUM(is_excursion) FROM environmental_monitoring WHERE reading_at>=? AND reading_at<? GROUP BY 1 ORDER BY 2 DESC', *w)
            if q: x = f'room {q[0]}'; c = f'Room {q[0]} had {q[1]:,.0f} readings out of limit'
        elif k in ('oep', 'oek', 'mttr', 'mtbf'):
            stage = {'oep': "='COMPRESSION'", 'oek': "='PACKAGING'"}.get(k, "<>'UTILITY'"); cat = " AND downtime_category='BREAKDOWN'" if k in ('mttr', 'mtbf') else ''
            q = s.top(f'SELECT d.equipment_id, SUM(duration_minutes)/60.0 h FROM equipment_downtime d JOIN equipment e USING(equipment_id) WHERE started_at>=? AND started_at<? AND e.process_stage{stage}{cat} GROUP BY 1 ORDER BY 2 DESC', *w)
            if q: z = s.top(f'SELECT downtime_reason, SUM(duration_minutes)/60.0 FROM equipment_downtime WHERE started_at>=? AND started_at<? AND equipment_id=?{cat} GROUP BY 1 ORDER BY 2 DESC', *w, q[0]); x = q[0]; c = f'{x} stopped for {q[1]:,.0f} hours, most for {z[0].lower().replace("_", " ")} ({z[1]:,.0f} hours)'
        elif k == 'pmc':
            q = s.top("SELECT equipment_id, COUNT(*) FROM preventive_maintenance WHERE planned_date>=? AND planned_date<? AND compliance_status<>'ON TIME' GROUP BY 1 ORDER BY 2 DESC", *w)
            if q: x = q[0]; c = f'{s.val("pmd", r) - s.val("pmt", r):.0f} of {s.val("pmd", r):.0f} jobs late, {q[1]} on {x}'
        elif k in ('otp', 'ppv'):
            q = s.top(f"SELECT s.supplier_name, {'SUM(days_late>0)' if k == 'otp' else 'SUM(received_qty*(unit_price_inr-m.base_price_inr))/1e5'} v, COUNT(*) n FROM purchase_orders o JOIN suppliers s USING(supplier_id) JOIN materials m USING(material_id) WHERE received_date>=? AND received_date<? GROUP BY 1 ORDER BY 2 DESC", *w)
            if q: x = q[0]; c = f'{x}: {q[1]:.0f} of {q[2]} deliveries late' if k == 'otp' else f'{x}: {q[1]:,.1f} lakh over standard price'
        elif k == 'Wid': q = max((('Raw and packing material', 'srm'), ('Finished goods', 'sfg'), ('Work in process', 'wvl')), key=lambda z: s.val(z[1], r)); x = q[0].lower(); c = f'{q[0]} is the largest part, {f1(s.val(q[1], r))} of {f1(s.val("Win", r))} lakh'
        elif k == 'ovd':
            q = s.top("SELECT supplier_name, SUM(invoice_amount_inr)/1e5 FROM purchase_orders JOIN suppliers USING(supplier_id) WHERE ?1<>'' AND date(invoice_date,'+'||CAST(payment_terms_days+1 AS INT)||' day')<=date(?2,'-1 day') AND (payment_date IS NULL OR payment_date>=?2) GROUP BY 1 ORDER BY 2 DESC", *w)
            if q: x = q[0]; c = f'{x} is owed {f1(q[1])} of the {f1(s.val("ovd", r))} lakh overdue'
        elif k in ('rev', 'tab', 'Lrv'): q = {p: s.val('r' + p, r) - s.val('BR' + p, r) for p in P if s.val('BR' + p, r) != ''}; x = P[min(q, key=q.get)] if q else x; c = f'{x} is {f1(-min(q.values()))} lakh below budget' if q else ''
        elif k in ('Lox', 'tot', 'Vex', 'Lmt'):
            ks = {'Lox': OPEX, 'Vex': VAR, 'Lmt': ['rm', 'pm']}.get(k, ALL); q = {h: (s.val('L' + h if h in FIXED else h, r) or 0) - (s.val('BC' + h, r) or 0) for h in ks}; h = max(q, key=q.get); x = F.HEADS[h].lower(); c = f'{F.HEADS[h]} is {f1(q[h])} lakh over budget'
        elif k in ('Leb', 'Lep', 'Lei', 'Ctr', 'Lgm', 'Lgp'):
            z = s.bridge(s.kind, r); q = min(z['steps'], key=lambda t: t[1]); x = q[0].lower() + (' with the order book' if q[0] == 'Sales Volume' else ' cost' if 'Cost' not in q[0] and 'Price' not in q[0] else ''); c = f'{q[0]} took {f1(-q[1])} lakh off {z["what"]} against {z["base"].lower()}'
        elif k == 'abp':
            q = s.top("SELECT shift_attendance.department, 100.0*SUM(attendance_status='ABSENT')/COUNT(*) FROM shift_attendance WHERE work_date>=? AND work_date<? AND attendance_status IN ('ABSENT','PRESENT') GROUP BY 1 ORDER BY 2 DESC", *w)
            if q: x = q[0].title(); c = f'{x} is highest at {q[1]:.1f}%'
        elif k == 'kpt': c = f'{s.val("kwh", r):,.0f} kWh used for {f1(s.val("packed", r))} lakh tablets'
        if not c: v = s.val(k, s.before(s.kind, r)); c = f'It was {s.text(k, v)} in the period before' if v != '' else 'No single cause stands out in the records'
        return dict(cause=c, action=ACT.get(k, 'Review {x}').format(x=x))
    def bridge(s, kind, r):
        """From budget to actual; from last year where there is no sales budget. The steps add up exactly."""
        wk = kind == 'weekly'; heads = VAR if wk else OPEX; what = 'contribution' if wk else 'EBITDA'; end = s.val('Ctr' if wk else 'Leb', r); start = s.val('Bct' if wk else 'Beb', r); base = 'Budget'; L_ = s.ly(kind, r); act = lambda h, q: s.val('L' + h if h in FIXED else h, q)
        if start != '': q0 = {p: s.val('BQ' + p, r) for p, _ in PRODUCT}; r0 = {p: s.val('BR' + p, r) for p, _ in PRODUCT}; mat = s.val('Bmt', r); c0 = {h: s.val('BC' + h, r) for h in heads}
        else: base = 'Last Year'; start = s.val('Ctr' if wk else 'Leb', L_); q0 = {p: s.val('t' + p, L_) for p, _ in PRODUCT}; r0 = {p: s.val('r' + p, L_) for p, _ in PRODUCT}; mat = s.val('Lmt', L_); c0 = {h: act(h, L_) for h in heads}
        if start == '' or end == '': return None
        vol = math.fsum((s.val('t' + p, r) - q0[p]) * r0[p] / q0[p] for p, _ in PRODUCT if q0[p]); price = s.val('rev', r) - math.fsum(r0.values()) - vol
        return dict(what=what, base=base, start=start, end=end, steps=[('Sales Volume', vol), ('Selling Price', price), ('Material Cost', mat - s.val('Lmt', r))] + [(F.HEADS[h], c0[h] - act(h, r)) for h in heads])
    def trend(s, kind, r):
        n = {'weekly': 8, 'monthly': 12, 'quarterly': 6, 'yearly': 2}[kind]; out = [r]
        while len(out) < n: p = s.before(kind, out[0]); out[:0] = [p] if p[0] >= FIRST else []; n = n if p[0] >= FIRST else len(out)
        return out
    def pack(s, kind, r):
        """Everything the three files show."""
        s.kind = kind; p = s.before(kind, r); now = s.rows(kind, r); old = s.rows(kind, p); bad = s.misses(now, r, 6 if kind == 'weekly' else 8); past = s.misses(old, p, 5) if p[0] >= FIRST else []; ytd = (fy_start(r[0]), r[1]); due = s.now().date() + dt.timedelta(int(s.set['due_days'][kind])); own = s.set['owners']
        if kind == 'weekly': ytd = (max(r[1].replace(day=1), FIRST), r[1])
        done = [dict(x, now=now[x['k']]['actual'], status_now='Closed' if now[x['k']]['status'] == 2 else 'Improving' if now[x['k']]['gap'] > x['gap'] else 'Open', owner=own[x['sec']]) for x in past if x['k'] in now]; remark = s.remarks(kind, p)
        for x in done: x['remark'] = remark.get(x['k'], '')
        plan = [dict(x, owner=own[x['sec']], due=due) for x in bad]; judged = [x for x in now.values() if x['status'] is not None]
        return dict(kind=kind, title=f'{KINDS[kind]} Management Review', label=s.label(kind, r), r=r, prev=p, ly=s.ly(kind, r), ytd=ytd, ytdly=(s.ly(kind, ytd) if kind != 'weekly' else (back(ytd[0], 12), back(ytd[1], 12))), rows=now, sections=s.lines(kind), hits=s.hits(now), misses=bad, done=done, plan=plan, bridge=s.bridge(kind, r), trend=s.trend(kind, r), made=s.now().date(), count=[sum(x['status'] == i for x in judged) for i in (2, 1, 0)], score=[now[k] for k in SCORE if k in now])
    def folder(s, kind, r): return s.home / '8_reviews' / KINDS[kind] / s.slug(kind, r)
    def file(s, kind, r, ext): return s.folder(kind, r) / f'{KINDS[kind]}_Review_{s.slug(kind, r)}.{ext}'
    def remarks(s, kind, r):
        """What people wrote in the action plan of the pack before."""
        p = s.file(kind, r, 'xlsx')
        if not p.exists(): return {}
        import openpyxl
        try: w = openpyxl.load_workbook(p, read_only=True, data_only=True)['Action Plan']; return {x[0]: str(x[-1]).strip() for x in w.iter_rows(min_row=5, values_only=True) if x and x[0] and x[-1]}
        except Exception: return {}
    def commentary(s, k):
        """One plain sentence for a judged figure."""
        x = k; t = lambda v: s.text(x['k'], v); a = f'{x["name"]} was {t(x["actual"])}'
        if x['target'] != '': a += f' against a target of {t(x["target"])}'
        if x['prev'] != '': d = x['actual'] - x['prev']; a += '; ' + ('unchanged from the period before' if s.text(x['k'], d) == s.text(x['k'], 0) else f'{"up" if d > 0 else "down"} from {t(x["prev"])} in the period before')
        return a + '.'

    # ------------------------------------------------------------ run
    def proof(s, p):
        """The same totals from the database without the workbook engine, and the bridge must close."""
        a, b = p['r'][0].isoformat(), (p['r'][1] + dt.timedelta(1)).isoformat(); one = lambda q: float(s.q(q, a, b)[0][0] or 0); v = lambda k: p['rows'][k]['actual']; out = []; add = lambda n, x, y: out.append((n, x, y, abs(x - y) <= .01))
        add('Tablets packed', v('packed'), one(f'SELECT SUM(packed_tablets) FROM packaging_operations p WHERE finished_at>=? AND finished_at<? AND {M.last_pack()}') / LAKH); add('Net sales', v('rev'), one('SELECT SUM(revenue_inr) FROM dispatches WHERE dispatch_date>=? AND dispatch_date<?') / LAKH); add('Batches rejected', v('rej'), one("SELECT COUNT(*) FROM batches WHERE batch_status='REJECTED' AND qa_decision_at>=? AND qa_decision_at<?")); add('Deviations', v('dev'), one('SELECT COUNT(*) FROM deviations WHERE raised_at>=? AND raised_at<?'))
        if 'tot' in p['rows']: add('Total cost', v('tot'), one('SELECT SUM(actual_inr) FROM monthly_costs WHERE month_start>=? AND month_start<?') / LAKH)
        if p['bridge']: z = p['bridge']; add('Bridge closes', z['start'] + math.fsum(q for _, q in z['steps']), z['end'])
        return out
    def make(s, kind, r):
        import review_excel, review_slides, review_word
        p = s.pack(kind, r); bad = [c[0] for c in s.proof(p) if not c[3]]
        if bad: raise RuntimeError('totals do not agree: ' + ', '.join(bad))
        d = s.folder(kind, r); d.mkdir(parents=True, exist_ok=True); done = []
        for ext, f in (('xlsx', review_excel.build), ('pptx', review_slides.build), ('docx', review_word.build)):
            q = s.file(kind, r, ext); t = q.with_name('building_' + q.name); f(s, p, t)
            with zipfile.ZipFile(t) as z:
                if z.testzip(): raise RuntimeError(f'{q.name} is not whole')
            done.append((t, q))
        for t, q in done: os.replace(t, q)
        return p
    def run(s, kind=None, period=None, again=False):
        t0 = time.time(); s.read(); made = []; kept = 0
        for k in [kind] if kind else KINDS:
            r = s.span(k, period) if period else s.last(k)
            if not r: continue
            if r[1] > s.asof or (k != 'weekly' and not all(d in s.closed for d in s.firsts(r))): raise RuntimeError(f'{s.label(k, r)} is not complete yet')
            if all(s.file(k, r, e).exists() for e in ('xlsx', 'pptx', 'docx')) and not again: kept += 1; continue
            p = s.make(k, r); made.append(f'{p["title"]} {p["label"]}')
        s.note('OK' if made or kept else 'NOTHING'); s.db.close()
        return (f'{len(made)} pack(s) made: ' + '; '.join(made) if made else f'nothing new, {kept} pack(s) up to date') + f', {time.time() - t0:.1f} s'
    def note(s, result, message=''): d = s.home / '8_reviews'; d.mkdir(exist_ok=True); (d / 'review_status.json').write_text(json.dumps(dict(at=f'{s.now():%Y-%m-%d %H:%M:%S}', result=result, message=message), indent=1), encoding='utf-8')
def main(a=None):
    p = argparse.ArgumentParser(); p.add_argument('--home', default=str(M.HOME)); p.add_argument('--now'); q = p.add_subparsers(dest='cmd', required=True); r = q.add_parser('run'); r.add_argument('--kind', choices=KINDS); r.add_argument('--period', help='any day in the period, YYYY-MM-DD'); r.add_argument('--again', action='store_true'); q.add_parser('status'); a = p.parse_args(a); s = Review(a.home, dt.datetime.fromisoformat(a.now) if a.now else None)
    if a.cmd == 'status': f = s.home / '8_reviews' / 'review_status.json'; print('Reviews:', f.read_text(encoding='utf-8') if f.exists() else 'none made yet'); return 0
    try: print('Reviews:', s.run(a.kind, dt.date.fromisoformat(a.period) if a.period else None, a.again)); return 0
    except Exception as e: s.note('FAILED', f'{type(e).__name__}: {e}'[:300]); print(f'REVIEWS FAILED ({type(e).__name__}: {e}). Finished packs are untouched', file=sys.stderr); return 1
if __name__ == '__main__': sys.exit(main())
