#!/usr/bin/env python3
"""Two reports for safety and ESG, made after every run: 7_mis/Safety_Report.xlsx and 7_mis/ESG_Report.xlsx.

  python3 code/esg.py run        make both files
  python3 code/esg.py status     when they were made, and did the checks pass

The figures come from the MIS engine, so a number here is the number in the MIS and in the assistant. The lists come from 5_master/master.db.
Limits and factors are written on the sheets. No injured person is named. Nothing here shows that a law or a standard is met.
"""
import argparse, datetime as dt, json, os, sys, time, zipfile
from pathlib import Path
import mis as M
from mis import L, month_end, back, fy_start, day, serial, excel
from plan import Book, Page, GOOD, BAD, AMBER, PALE, GREY, PURPLE, signed, num
FILES = {'Safety_Report': 'Safety Report', 'ESG_Report': 'ESG Report'}; HAZ = M.HAZ
nice = lambda t: str(t or '').capitalize().replace('Ppe', 'PPE'); B_ = dict(bold=True, bg_color=PALE)
def months(a, n): return [back(a, -i) for i in range(n)]
class Esg:
    FILES = FILES; NOTE = 'esg_status.json'; NAME = 'Safety and ESG'
    def build(s, f): return s.safety if f == 'Safety_Report' else s.esg
    def __init__(s, home=M.HOME, now=None): s.home = Path(home); s.dir = s.home / '7_mis'; s.fixed = now
    def now(s): return s.fixed or dt.datetime.now()
    def check(s, name, x, y, tol=.01): s.checks.append((name, x, y, abs(x - y) <= tol))
    def v(s, k, a, b): x = s.m.value(k, a, b); return None if x == '' else x
    def read(s):
        s.m = M.Mis(s.home, s.fixed); s.m.read(); s.q = s.m.q; s.checks = []
        if not s.q("SELECT 1 FROM sqlite_master WHERE name='emission_records'") or not s.q('SELECT 1 FROM emission_records LIMIT 1'): raise LookupError('the safety and ESG files are not in the master database yet')
        s.asof = min(s.m.asof, day(s.q('SELECT MAX(emission_date) FROM emission_records')[0][0])); s.a = back(s.asof, 12) + dt.timedelta(1); s.p, s.r = back(s.a, 12), s.a - dt.timedelta(1); s.room = dict(s.q('SELECT room_id, room_name FROM rooms')); s.until = (s.asof + dt.timedelta(1)).isoformat(); s.span = (s.a.isoformat(), s.until)
    def compare(s, p, r, rows, heads):
        """Figure, unit, this period, the one before, change. The change is a formula. Green is better, red is worse."""
        p.th(r, 0, ['Figure', 'UOM', *heads, 'Change'], 32); r += 1; r0 = r
        for k, name, d, side in rows:
            x = M.ITEM[k]; p.w.set_row(r, 19); p.text(r, 0, name or x[1].replace(' (Closing)', '')); p.text(r, 1, x[2], align='center', indent=0, font_color=GREY); a, b = s.v(k, *s.now_), s.v(k, *s.then); p.n(r, 2, a, d, bold=True); p.n(r, 3, b, d); z = r + 1; pts = x[2] == '%'
            p.f(r, 4, f'IF(OR(C{z}="",D{z}=""),"",C{z}-D{z})' if pts or not b else f'IF(OR(C{z}="",N(D{z})=0),"",C{z}/D{z}-1)', '' if a is None or b is None else a - b if pts or not b else a / b - 1, nf='+0.0" pts";-0.0" pts";0' if pts else signed(d) if not b else '+0%;-0%;0%')
            if side: g, w = ('>', '<') if side > 0 else ('<', '>'); p.when(r, 4, r, 4, f'AND(ISNUMBER(E{z}),ROUND(E{z},3){g}0)', bg_color=GOOD); p.when(r, 4, r, 4, f'AND(ISNUMBER(E{z}),ROUND(E{z},3){w}0)', bg_color=BAD)
            r += 1
        return r
    def table(s, p, r, heads, rows, forms=None, h=20):
        """A plain list. Dates, numbers and text find their own look."""
        p.th(r, 0, heads, 32); r += 1
        for x in rows:
            p.w.set_row(r, h)
            for c, v in enumerate(x):
                if isinstance(v, (dt.date, dt.datetime)): p.date(r, c, v)
                elif isinstance(v, tuple): p.f(r, c, v[0].replace('#', str(r + 1)), v[1], v[2] if len(v) > 2 else 0, **(dict(nf=v[3]) if len(v) > 3 else {}), **(dict(align='left', indent=1) if isinstance(v[1], str) and v[1] else {}))
                elif isinstance(v, (int, float)): p.n(r, c, v, 0 if isinstance(v, int) else 1)
                else: p.text(r, c, v or '', text_wrap=True)
            r += 1
        if not rows: p.w.merge_range(r, 0, r, len(heads) - 1, 'None', p.F(align='center')); r += 1
        return r

    # ------------------------------------------------------------ safety
    def safety(s, b):
        s.now_, s.then = (s.a, s.asof), (s.p, s.r); T = f'{s.asof:%d %B %Y}'; H12 = ['Last 12 Months', '12 Months\nBefore']; p = Page(b, 'Summary', 'PLANT MIS - SAFETY REPORT', [40, 12, 14, 14, 12, 3, 12, 12, 12, 12], T)
        r = s.compare(p, 3, [('Yin', None, 0, -1), ('Yfa', None, 0, -1), ('Ymt', None, 0, -1), ('Ylt', None, 0, -1), ('Yld', None, 0, -1), ('Yfr', 'LTIFR', 2, -1), ('Yds', None, 0, 1), ('Yhr', None, 0, 0), ('Ynm', None, 0, 0), ('Yuc', None, 0, 0), ('Ysp', None, 0, -1), ('Yfi', None, 0, -1), ('Yod', None, 0, -1), ('Ypl', None, 0, -1), ('Ypi', None, 0, -1), ('Yrs', None, 1, 1), ('Yta', None, 1, 1), ('Yxl', None, 0, -1)], H12)
        ms = months(back(s.asof.replace(day=1), 12), 13); d = b.wb.add_worksheet('Data'); d.hide(); K = ['Yin', 'Ynm', 'Yuc', 'Yhr']; d.write_row(0, 0, ['Month'] + [M.ITEM[k][1] for k in K], b.F(bold=True)); d.set_column(0, 5, 16)
        for i, m in enumerate(ms): d.write_datetime(i + 1, 0, excel(m), b.F(num_format='mmm-yy')); [d.write_number(i + 1, 1 + j, s.v(k, m, min(month_end(m), s.asof)) or 0, b.F()) for j, k in enumerate(K)]
        for title, cols, at in (('Injuries by Month', ((1, '#C0504D'),), 3), ('Reported before Someone Is Hurt', ((2, '#F4B183'), (3, PURPLE)), 13)):
            c = b.chart('column', title, (560, 250), 'stacked', len(cols) > 1, '0')
            for j, col in cols: c.add_series(dict(name=['Data', 0, j], categories=['Data', 1, 0, 13, 0], values=['Data', 1, j, 13, j], gap=60, fill={'color': col}, border={'none': True}))
            c.set_x_axis({'num_format': 'mmm-yy', 'text_axis': True, 'num_font': {'name': 'Calibri', 'size': 9}}); p.w.insert_chart(at, 6, c, {'object_position': 3})
        p.w.freeze_panes(4, 0); s.check('Injuries against the list', s.v('Yin', *s.now_), s.q("SELECT COUNT(*) FROM safety_incidents WHERE incident_type='INJURY' AND happened_at>=? AND happened_at<?", *s.span)[0][0])
        # where and why
        p = Page(b, 'Where and Why', 'PLANT MIS - WHERE AND WHY', [24, 13, 13, 13, 13, 13, 13], f'{s.a:%d %b %Y} to {s.asof:%d %b %Y}'); R = {(a, t): n for a, t, n in s.q('SELECT room_id, incident_type, COUNT(*) FROM safety_incidents WHERE happened_at>=? AND happened_at<? GROUP BY 1, 2', *s.span)}; kinds = ['INJURY', 'NEAR MISS', 'UNSAFE CONDITION', 'SPILL', 'FIRE']; p.bar(3, 0, 6, 'BY PLACE'); order = sorted(s.room, key=lambda x: -sum(R.get((x, t), 0) for t in kinds))
        r = s.table(p, 4, ['Place'] + [nice(t) for t in kinds] + ['Total'], [[s.room[x]] + [R.get((x, t), 0) for t in kinds] + [('SUM(B#:F#)', sum(R.get((x, t), 0) for t in kinds))] for x in order]); p.text(r, 0, 'Total', **B_); [p.f(r, c, f'SUM({L(c)}6:{L(c)}{r})', sum(R.get((x, t), 0) for x in order for t in ([kinds[c - 1]] if c < 6 else kinds)), 0, **B_) for c in range(1, 7)]; [p.heat(5, c, r - 1, c) for c in (1, 2, 3)]; p.bars(5, 6, r - 1, 6)
        s.check('Places add up', sum(R.values()), sum(s.v(k, *s.now_) for k in ('Yin', 'Ynm', 'Yuc', 'Ysp', 'Yfi'))); r += 2; p.bar(r, 0, 6, 'BY SHIFT'); E = dict(s.q('SELECT shift, COUNT(*) FROM safety_incidents WHERE happened_at>=? AND happened_at<? GROUP BY 1', *s.span)); I = dict(s.q("SELECT shift, COUNT(*) FROM safety_incidents WHERE incident_type='INJURY' AND happened_at>=? AND happened_at<? GROUP BY 1", *s.span)); W = {k: (h, o) for k, h, o in s.q('SELECT shift, SUM(COALESCE(regular_hours,0)+COALESCE(overtime_hours,0)), SUM(COALESCE(overtime_hours,0)) FROM shift_attendance WHERE work_date>=? AND work_date<? GROUP BY 1', *s.span)}; r0 = r + 2
        r = s.table(p, r + 1, ['Shift', 'Events', 'Injuries', 'Hours Worked', 'Overtime Hours', 'Events per\n10,000 Hours'], [[{'A': 'A, morning', 'B': 'B, evening', 'C': 'C, night'}.get(k, k), E.get(k, 0), I.get(k, 0), round(W[k][0]), round(W[k][1]), ('B#/D#*10000', E.get(k, 0) / round(W[k][0]) * 1e4, 1)] for k in sorted(W)]); p.heat(r0, 5, r - 1, 5); r += 1
        p.bar(r, 0, 6, 'CAUSES'); X = s.q("SELECT root_cause, COUNT(*) n, SUM(incident_type='INJURY') FROM safety_incidents WHERE happened_at>=? AND happened_at<? GROUP BY 1 ORDER BY 2 DESC, 1", *s.span); r0 = r + 2; r = s.table(p, r + 1, ['Cause', 'Events', 'Injuries', 'Share'], [[nice(a), n, i, (f'B#/SUM(B${r0 + 1}:B${r0 + len(X)})', n / sum(x[1] for x in X), 0, '0%')] for a, n, i in X]); p.bars(r0, 1, r - 1, 1); p.w.freeze_panes(3, 1)
        # open actions, with the day of the report in a cell
        p = Page(b, 'Open Actions', 'PLANT MIS - OPEN SAFETY ACTIONS', [38, 22, 22, 17, 17, 12, 12, 12], T); A = s.q('SELECT a.action_text, i.hazard, i.room_id, a.control_level, a.owner_department, a.opened_on, a.due_date FROM safety_actions a JOIN safety_incidents i USING(incident_id) WHERE a.opened_on<?1 AND (a.completed_on IS NULL OR a.completed_on>=?1) ORDER BY a.due_date, a.safety_action_id', s.until); n0 = serial(s.asof)
        r = s.table(p, 3, ['Action', 'Danger', 'Place', 'Kind', 'Owner', 'Opened', 'Due', 'Days Late'], [[a, nice(h), s.room[m], nice(l), o, day(x), day(d), (f'MAX(0,{n0}-G#)', max(0, n0 - serial(day(d))))] for a, h, m, l, o, x, d in A]); p.when(4, 7, max(4, r - 1), 7, 'N($H5)>0', bg_color=BAD, bold=True); p.when(4, 6, max(4, r - 1), 6, f'AND(ISNUMBER($G5),$G5>={n0},$G5<={n0}+7)', bg_color=AMBER); p.w.freeze_panes(4, 1); s.check('Open actions against MIS', len(A), s.v('Yop', s.asof, s.asof)); s.check('Overdue actions against MIS', sum(serial(day(x[6])) < n0 for x in A), s.v('Yod', s.asof, s.asof))
        # injuries, spills and fires
        p = Page(b, 'Injuries', 'PLANT MIS - INJURIES, SPILLS AND FIRES', [16, 9, 22, 21, 24, 38, 26, 11, 13], f'{s.a:%d %b %Y} to {s.asof:%d %b %Y}'); A = s.q("SELECT happened_at, shift, room_id, incident_type, severity, hazard, description, root_cause, lost_days, incident_status FROM safety_incidents WHERE incident_type IN ('INJURY','SPILL','FIRE') AND happened_at>=? AND happened_at<? ORDER BY 1 DESC", *s.span)
        r = s.table(p, 3, ['Day', 'Shift', 'Place', 'Result', 'Danger', 'What Happened', 'Cause', 'Days Lost', 'Case'], [[day(a), sh, s.room[m], nice(v if t == 'INJURY' else t), nice(h), t_, nice(c), int(l or 0), nice(z)] for a, sh, m, t, v, h, t_, c, l, z in A]); e = max(4, r - 1); p.when(4, 3, e, 3, '$D5="Lost time"', bg_color=BAD, bold=True); p.when(4, 3, e, 3, '$D5="Medical treatment"', bg_color=AMBER); p.when(4, 8, e, 8, '$I5="Open"', bg_color=AMBER); p.w.freeze_panes(4, 1)
        # permits and exposure
        p = Page(b, 'Permits and Exposure', 'PLANT MIS - PERMITS, DUST AND NOISE', [26, 24, 14, 14, 14, 14], f'{s.a:%d %b %Y} to {s.asof:%d %b %Y}'); p.bar(3, 0, 5, 'WORK PERMITS'); A = s.q('SELECT permit_type, COUNT(*), SUM(COALESCE(closed_at>valid_until,0)), SUM(isolation_checked=0) FROM work_permits WHERE issued_at>=? AND issued_at<? GROUP BY 1 ORDER BY 2 DESC', *s.span); r = s.table(p, 4, ['Permit', 'Issued', 'Closed Late', 'No Isolation\nCheck', 'In Order'], [[nice(a), n, l, i, ('1-(C#+D#)/B#', 1 - (l + i) / n, 1, '0.0%')] for a, n, l, i in A]); p.heat(5, 4, r - 1, 4, False); s.check('Permits against MIS', sum(x[1] for x in A), s.v('Ypt', *s.now_)); r += 1
        p.bar(r, 0, 5, 'DUST AND NOISE, LAST TEST IN EACH ROOM'); A = s.q('SELECT w.room_id, w.agent, w.measured_on, w.measured_value, w.plant_limit, w.unit FROM workplace_monitoring w WHERE w.measured_on<?1 AND w.measured_on=(SELECT MAX(z.measured_on) FROM workplace_monitoring z WHERE z.room_id=w.room_id AND z.agent=w.agent AND z.measured_on<?1) ORDER BY w.agent DESC, w.measured_value/w.plant_limit DESC', s.until); r0 = r + 2; r = s.table(p, r + 1, ['Room', 'Test', 'Day', 'Result', 'Plant Limit', 'Of the Limit'], [[s.room[a], f'{nice(g)}, {u}', day(d), v, l, ('D#/E#', v / l, 0, '0%')] for a, g, d, v, l, u in A]); p.heat(r0, 5, r - 1, 5)
    # ------------------------------------------------------------ ESG
    def esg(s, b):
        y = fy_start(s.asof); s.now_, s.then = (y, s.asof), (back(y, 12), back(s.asof, 12)); T = f'{s.asof:%d %B %Y}'; p = Page(b, 'Summary', 'PLANT MIS - ESG REPORT', [38, 12, 14, 14, 12, 3, 12, 12, 12, 12], T); H = [f'{y:%b-%y} to\n{s.asof:%b-%y}', 'Same Months\nLast Year']; r = 3
        for t, rows in (('ENVIRONMENT', [('Ygt', None, 0, -1), ('Yg1', None, 0, -1), ('Yg2', None, 0, -1), ('Ygp', None, 2, -1), ('Ywi', None, 0, -1), ('Ywt', None, 1, -1), ('Ywp', 'Share of Water Reused', 1, 1), ('Yex', None, 0, -1), ('Ywa', None, 0, -1), ('Ywh', None, 0, -1), ('Yrp', None, 1, 1)]), ('SOCIAL', [('Yin', None, 0, -1), ('Ylt', None, 0, -1), ('Yfr', None, 2, -1), ('Yth', 'Safety Training', 0, 1), ('abp', None, 2, -1), ('ot', None, 0, -1)]), ('GOVERNANCE', [('Yct', 'Compliance Tasks Done', 0, 0), ('Ycl', 'Compliance Tasks Overdue', 0, -1)])): p.bar(r, 0, 4, t); r = s.compare(p, r + 1, rows, H) + 1
        N = months(back(s.asof.replace(day=1), 23), 24); p.w.freeze_panes(3, 1)
        # carbon: quantity x factor, month by month
        G = {}
        for m, src, q, f, kg in s.q("SELECT strftime('%Y-%m', emission_date), emission_source, SUM(activity_qty), MAX(factor_kg_co2e), SUM(co2e_kg) FROM emission_records WHERE emission_date<? GROUP BY 1, 2", s.until): G[m, src] = (q, f, kg)
        c = Page(b, 'Carbon', 'PLANT MIS - CARBON', [11, 13, 11, 13, 13, 11, 11, 11, 12, 13, 14, 15], T); c.th(3, 0, ['Month', 'Grid Power,\nkWh', 'kg CO2e\nper kWh', 'Natural Gas,\nSCM', 'Diesel,\nLtr', 'Scope 1,\ntCO2e', 'Scope 2,\ntCO2e', 'Total,\ntCO2e', 'Tablets Packed,\nLakh', 'kg CO2e per\n1000 Tablets', 'Scope 2 at One\nGrid Factor', 'kg per 1000 at\nOne Factor'], 46); r0 = 4; g0, d0 = G[f'{N[-1]:%Y-%m}', 'NATURAL GAS'][1], G[f'{N[-1]:%Y-%m}', 'DIESEL'][1]; one = G[f'{N[-1]:%Y-%m}', 'GRID ELECTRICITY'][1]; e = r0 + len(N); fr = e + 3; tot = [0.0] * 4
        for i, m in enumerate(N):
            r = r0 + i; z = r + 1; k = f'{m:%Y-%m}'; w, f, _ = G[k, 'GRID ELECTRICITY']; n, _, _ = G[k, 'NATURAL GAS']; h, _, _ = G[k, 'DIESEL']; t = s.v('packed', m, min(month_end(m), s.asof)) or 0; s1, s2 = (n * g0 + h * d0) / 1000, w * f / 1000; c.w.set_row(r, 18); c.w.write_datetime(r, 0, excel(m), c.F(num_format='mmm-yy', align='center')); [c.n(r, j, v, d) for j, v, d in ((1, w, 0), (2, f, 3), (3, n, 0), (4, h, 0), (8, t, 1))]
            c.f(r, 5, f'(D{z}*$C${fr + 1}+E{z}*$C${fr + 2})/1000', s1); c.f(r, 6, f'B{z}*C{z}/1000', s2); c.f(r, 7, f'F{z}+G{z}', s1 + s2, bold=True); c.f(r, 9, f'IF(I{z}=0,"",H{z}/I{z}*10)', (s1 + s2) / t * 10 if t else '', 2, bold=True); c.f(r, 10, f'B{z}*$C${fr}/1000', w * one / 1000); c.f(r, 11, f'IF(I{z}=0,"",(F{z}+K{z})/I{z}*10)', (s1 + w * one / 1000) / t * 10 if t else '', 2); tot = [a + x for a, x in zip(tot, (s1, s2, s1 + s2, t))]
        c.w.set_row(e, 19); c.text(e, 0, 'Total', **B_); [c.f(e, j, f'SUM({L(j)}{r0 + 1}:{L(j)}{e})', v, d, **B_) for j, v, d in ((5, tot[0], 1), (6, tot[1], 1), (7, tot[2], 1), (8, tot[3], 1))]; [c.w.write_blank(e, j, None, c.F(bg_color=PALE)) for j in (1, 2, 3, 4, 9, 10, 11)]; c.heat(r0, 9, e - 1, 9); c.heat(r0, 11, e - 1, 11); c.bar(e + 1, 0, 11, 'FACTORS')
        for i, (t, v, u, src) in enumerate((('Grid power', one, 'kg CO2 per kWh', 'Average of the Indian grid 2025-26, CEA CO2 Baseline Database version 22. 2024-25: 0.710'), ('Natural gas', g0, 'kg CO2 per SCM', '56.1 kg per GJ (IPCC 2006) x 36 MJ per SCM, an assumed heat value'), ('Diesel', d0, 'kg CO2 per litre', '74.1 kg per GJ (IPCC 2006) x 43 MJ per kg x 0.84 kg per litre'))): r = fr - 1 + i; c.w.merge_range(r, 0, r, 1, t, c.F(indent=1)); c.n(r, 2, v, 3, bold=True); c.w.merge_range(r, 3, r, 4, u, c.F(indent=1)); c.w.merge_range(r, 5, r, 11, src, c.F(indent=1, font_color=GREY))
        c.w.freeze_panes(4, 1); s.check('Carbon against MIS', tot[2], s.v('Ygt', N[0], s.asof), .5)
        ch = b.chart('column', 'Carbon by Month, tCO2e', (560, 270), 'stacked')
        for j, col, nm in ((5, '#F4B183', 'Scope 1'), (6, PURPLE, 'Scope 2')): ch.add_series(dict(name=nm, categories=['Carbon', r0, 0, e - 1, 0], values=['Carbon', r0, j, e - 1, j], gap=50, fill={'color': col}, border={'none': True}))
        ch.set_x_axis({'num_format': 'mmm-yy', 'text_axis': True, 'num_font': {'name': 'Calibri', 'size': 8, 'rotation': -90}}); p.w.insert_chart(3, 6, ch, {'object_position': 3})
        # what changed: own use or a cleaner grid
        f1 = [G.get((f'{m:%Y-%m}', 'GRID ELECTRICITY')) for m in N]; a, z = (s.v('grd', *s.now_), s.v('grd', *s.then)); old = s.q("SELECT SUM(co2e_kg)/SUM(activity_qty) FROM emission_records WHERE scope=2 AND emission_date BETWEEN ? AND ?", *(f'{x} 00:00:00' for x in s.then))[0][0]; now = s.q("SELECT SUM(co2e_kg)/SUM(activity_qty) FROM emission_records WHERE scope=2 AND emission_date BETWEEN ? AND ?", *(f'{x} 00:00:00' for x in s.now_))[0][0]; r = 20; p.bar(r, 6, 9, 'WHY SCOPE 2 CHANGED, tCO2e')
        for i, (t, f, v) in enumerate((('More or less power used', f'({a!r}-{z!r})*{old!r}/1000', (a - z) * old / 1000), ('Grid factor of the year', f'{a!r}*({now!r}-{old!r})/1000', a * (now - old) / 1000))): p.w.merge_range(r + 1 + i, 6, r + 1 + i, 8, t, p.F(indent=1)); p.f(r + 1 + i, 9, f, v, nf=signed(1), bold=True)
        p.w.merge_range(r + 3, 6, r + 3, 8, 'Change in scope 2', p.F(indent=1, **B_)); p.f(r + 3, 9, f'J{r + 2}+J{r + 3}', a * now / 1000 - z * old / 1000, nf=signed(1), **B_); s.check('Scope 2 change against MIS', a * now / 1000 - z * old / 1000, s.v('Yg2', *s.now_) - s.v('Yg2', *s.then), .5)
        # water
        c = Page(b, 'Water', 'PLANT MIS - WATER', [11, 14, 14, 14, 14, 12, 13, 14, 14], T); W = {m: x for m, *x in s.q("SELECT strftime('%Y-%m', effluent_date), SUM(raw_water_kl), SUM(reused_kl), SUM(discharged_kl), SUM(within_limits=0), MAX(cod_mg_l), MAX(bod_mg_l) FROM effluent_daily WHERE effluent_date<? GROUP BY 1", s.until)}; r = s.table(c, 3, ['Month', 'Taken In,\nKL', 'Reused,\nKL', 'Discharged,\nKL', 'Used Up,\nKL', 'Reused', 'Days out\nof Limit', 'Highest COD,\nlimit 250', 'Highest BOD,\nlimit 30'], [[m, *W[f'{m:%Y-%m}'][:3], ('B#-C#-D#', W[f'{m:%Y-%m}'][0] - W[f'{m:%Y-%m}'][1] - W[f'{m:%Y-%m}'][2], 1), ('C#/B#', W[f'{m:%Y-%m}'][1] / W[f'{m:%Y-%m}'][0], 1, '0.0%'), *W[f'{m:%Y-%m}'][3:]] for m in N], h=18)
        for i, m in enumerate(N): c.w.write_datetime(4 + i, 0, excel(m), c.F(num_format='mmm-yy', align='center'))
        c.heat(4, 5, r - 1, 5, False); c.when(4, 6, r - 1, 6, 'N($G5)>0', bg_color=BAD, bold=True); c.when(4, 7, r - 1, 7, 'N($H5)>250', bg_color=BAD); c.when(4, 8, r - 1, 8, 'N($I5)>30', bg_color=BAD); c.w.freeze_panes(4, 1); s.check('Water against MIS', sum(W[f'{m:%Y-%m}'][0] for m in N), s.v('raw', N[0], s.asof), .5)
        # waste
        c = Page(b, 'Waste', 'PLANT MIS - WASTE', [27, 17, 16, 14, 14, 14, 14], f'{s.a:%d %b %Y} to {s.asof:%d %b %Y}'); A = s.q('SELECT waste_type, hazard_class, MAX(disposal_route), SUM(quantity_kg) FROM waste_records WHERE generated_on>=? AND generated_on<? GROUP BY 1, 2 ORDER BY 2, 4 DESC', *s.span); c.bar(3, 0, 6, 'WHAT CAME UP IN 12 MONTHS'); r = s.table(c, 4, ['Waste', 'Class', 'Way Out', 'Kg', 'Share'], [[nice(a), nice(h), nice(o), q, (f'D#/SUM(D$6:D${5 + len(A)})', q / sum(x[3] for x in A), 0, '0%')] for a, h, o, q in A]); c.bars(5, 3, r - 1, 3); s.check('Waste against MIS', sum(x[3] for x in A), s.v('Ywa', *(s.a, s.asof)), .5); r += 1; n0 = serial(s.asof)
        c.bar(r, 0, 6, 'HAZARDOUS WASTE IN THE STORE'); A = s.q(f'SELECT waste_type, MIN(generated_on), COUNT(*), SUM(quantity_kg) FROM waste_records WHERE {HAZ} AND generated_on<?1 AND (disposed_on IS NULL OR disposed_on>=?1) GROUP BY 1 ORDER BY 2', s.until); r0 = r + 2; r = s.table(c, r + 1, ['Waste', 'Oldest Came on', 'Entries', 'Kg', 'Days in Store', 'Must Leave by'], [[nice(a), day(d), n, q, (f'{n0}-B#', n0 - serial(day(d))), day(d) + dt.timedelta(90)] for a, d, n, q in A]); c.when(r0, 4, max(r0, r - 1), 4, f'N($E{r0 + 1})>90', bg_color=BAD, bold=True); c.when(r0, 4, max(r0, r - 1), 4, f'N($E{r0 + 1})>75', bg_color=AMBER); s.check('Waste in store against MIS', sum(x[3] for x in A), s.v('Yst', s.asof, s.asof), .5); r += 1
        c.bar(r, 0, 6, 'STOOD LONGER THAN 90 DAYS SINCE THE START'); A = s.q(f"SELECT MIN(generated_on), COALESCE(disposed_on,''), COUNT(*), SUM(quantity_kg), MAX(CAST(julianday(COALESCE(date(disposed_on),?2))-julianday(date(generated_on)) AS INT)) FROM waste_records WHERE {HAZ} AND generated_on<?1 AND julianday(COALESCE(date(disposed_on),?2))-julianday(date(generated_on))>90 GROUP BY 2 ORDER BY 1", s.until, s.asof.isoformat()); s.table(c, r + 1, ['Left with the Pick-up of', 'Oldest Came on', 'Entries', 'Kg', 'Longest, Days'], [[day(o) if o else 'Still here', day(d), n, q, x] for d, o, n, q, x in A])
        # compliance calendar
        c = Page(b, 'Compliance', 'PLANT MIS - COMPLIANCE CALENDAR', [42, 15, 20, 13, 13, 12, 12], T, high=True); A = s.q('SELECT obligation, area, owner_department, due_date, done_on FROM compliance_tasks WHERE opened_on<?1 AND (done_on IS NULL OR done_on>=?1) ORDER BY due_date', s.until); c.bar(3, 0, 6, 'STILL TO DO'); r = s.table(c, 4, ['Task', 'Area', 'Owner', 'Due', 'Days Left'], [[t, nice(a), o, day(d), (f'D#-{n0}', serial(day(d)) - n0)] for t, a, o, d, _ in A]); c.when(5, 4, max(5, r - 1), 4, 'AND(ISNUMBER($E6),$E6<0)', bg_color=BAD, bold=True); c.when(5, 4, max(5, r - 1), 4, 'AND(ISNUMBER($E6),$E6<=14)', bg_color=AMBER); s.check('Open tasks against MIS', len(A), s.v('Yco', s.asof, s.asof)); r += 1
        A = s.q('SELECT obligation, area, owner_department, due_date, done_on FROM compliance_tasks WHERE done_on>=? AND done_on<? ORDER BY done_on DESC', *s.span); c.bar(r, 0, 6, 'DONE IN 12 MONTHS'); r0 = r + 2; r = s.table(c, r + 1, ['Task', 'Area', 'Owner', 'Due', 'Done', 'Days Late'], [[t, nice(a), o, day(d), day(x), ('MAX(0,E#-D#)', max(0, serial(day(x)) - serial(day(d))))] for t, a, o, d, x in A], h=18); c.when(r0, 5, max(r0, r - 1), 5, f'N($F{r0 + 1})>0', bg_color=BAD, bold=True)
        # suppliers
        c = Page(b, 'Suppliers', 'PLANT MIS - SUPPLIER ESG REVIEW', [27, 13, 13, 12, 12, 12, 12, 13, 13, 14], T); A = s.q('SELECT p.supplier_name, r.assessed_on, r.environment_score, r.labour_score, r.safety_score, r.ethics_score, r.rating, (SELECT z.overall_score FROM supplier_esg_reviews z WHERE z.supplier_id=r.supplier_id AND z.assessed_on<r.assessed_on ORDER BY z.assessed_on DESC LIMIT 1), (SELECT SUM(received_qty*unit_price_inr)/1e5 FROM purchase_orders o WHERE o.supplier_id=r.supplier_id AND o.received_date>=?2 AND o.received_date<?1) FROM supplier_esg_reviews r JOIN suppliers p USING(supplier_id) WHERE r.assessed_on=(SELECT MAX(z.assessed_on) FROM supplier_esg_reviews z WHERE z.supplier_id=r.supplier_id AND z.assessed_on<?1) ORDER BY r.overall_score', s.until, s.a.isoformat())
        r = s.table(c, 3, ['Supplier', 'Reviewed', 'Environment', 'Labour', 'Safety', 'Ethics', 'Overall', 'Change since\nLast Review', 'Rating', 'Bought in 12\nMonths, INR Lakh'], [[n.replace(' (fictional)', ''), day(d), int(e1), int(l1), int(s1), int(g1), ('AVERAGE(C#:F#)', (e1 + l1 + s1 + g1) / 4, 1), (f'G#-{o!r}', (e1 + l1 + s1 + g1) / 4 - o, 1, signed(1)) if o is not None else None, nice(t), v or 0] for n, d, e1, l1, s1, g1, t, o, v in A]); c.heat(4, 2, r - 1, 6, False); c.when(4, 8, r - 1, 8, '$I5="High risk"', bg_color=BAD, bold=True); c.when(4, 8, r - 1, 8, '$I5="Improve"', bg_color=AMBER); c.when(4, 8, r - 1, 8, '$I5="Good"', bg_color=GOOD); c.w.freeze_panes(4, 1)
        # what a BRSR Core report would ask, and what is missing
        c = Page(b, 'BRSR Core', 'PLANT MIS - WHAT BRSR CORE ASKS FOR', [34, 46, 52, 13], T); c.th(3, 0, ['Topic', 'In This Project', 'Missing', 'Covered'], 22); c_ = [('Greenhouse gas footprint', 'Scope 1 and 2 by day, per 1000 tablets', 'Scope 3, cooling gas top-ups, an outside check', 'Partly'), ('Water footprint', 'Taken in, reused, discharged, tests of the treated water', 'Where the discharge goes, by source', 'Partly'), ('Energy footprint', 'Power, gas and diesel by day', 'Share of renewable power', 'Partly'), ('Circularity and waste', 'Waste by type and way out, days in store', 'Packing taken back after use, e-waste', 'Partly'), ('Employee wellbeing and safety', 'Injuries, LTIFR, hours, training', 'Contractor hours, spending on wellbeing', 'Partly'), ('Gender diversity', '', 'No gender is recorded in the HR data', 'No'), ('Inclusive development', '', 'Buying from small firms, wages in small towns', 'No'), ('Fairness to customers and suppliers', 'Days to pay suppliers, supplier reviews', 'Data breaches, share of late payables by rule', 'Partly'), ('Openness of business', 'Largest suppliers and customers', 'Dealings with related parties', 'Partly')]
        for i, x in enumerate(c_): c.w.set_row(4 + i, 21); [c.text(4 + i, j, v, bold=j == 0, text_wrap=True) for j, v in enumerate(x)]
        c.when(4, 3, 12, 3, '$D5="Partly"', bg_color=AMBER); c.when(4, 3, 12, 3, '$D5="No"', bg_color=BAD)

    # ------------------------------------------------------------ run
    def note(s, **k): (s.dir / s.NOTE).write_text(json.dumps(dict(at=f'{s.now():%Y-%m-%d %H:%M:%S}', **k), indent=1), encoding='utf-8')
    def run(s):
        t0 = time.time(); s.dir.mkdir(exist_ok=True); made, wait, cells = [], [], 0
        try:
            try: s.read()
            except LookupError as e: s.note(result='WAITING', message=str(e)); return f'nothing made: {e}'
            for f, title in s.FILES.items():
                if (s.dir / f'~${f}.xlsx').exists() and time.time() - (s.dir / f'~${f}.xlsx').stat().st_mtime < 86400: wait.append(f); continue
                p = s.dir / f'building_{f}.xlsx'; b = Book(p, title); s.build(f)(b); b.wb.close(); cells += b.count
                with zipfile.ZipFile(p) as z:
                    if z.testzip() or p.stat().st_size < 9000: raise RuntimeError(f'the new {f} is not whole')
                made.append((p, f))
            for p, f in made: os.replace(p, s.dir / f'{f}.xlsx')
        except Exception as e: s.note(result='FAILED', message=f'{type(e).__name__}: {e}'[:300]); raise
        finally:
            if getattr(s, 'm', None) and getattr(s.m, 'db', None): s.m.db.close()
        bad = [c[0] for c in s.checks if not c[3]]; s.note(result='CHECK FAILED' if bad else 'WAITING' if wait else 'OK', message='; '.join(bad)[:300] or (', '.join(wait) + ' is open in Excel' if wait else ''), data_until=s.asof.isoformat(), checks=[dict(check=c[0], file=round(c[1], 4), second_way=round(c[2], 4), passed=c[3]) for c in s.checks])
        return f'{len(made)} files, {len(s.checks) - len(bad)} of {len(s.checks)} checks passed' + (f" (FAILED: {'; '.join(bad)})" if bad else '') + (f', left alone: {", ".join(wait)}' if wait else '') + f', {cells:,} formulas, {time.time() - t0:.1f} s'
def main(a=None, kind=Esg):
    p = argparse.ArgumentParser(); p.add_argument('--home', default=str(M.HOME)); p.add_argument('--now'); p.add_argument('cmd', choices=['run', 'status']); a = p.parse_args(a); e = kind(a.home, dt.datetime.fromisoformat(a.now) if a.now else None)
    if a.cmd == 'status': f = e.dir / e.NOTE; print(e.NAME + ':', f.read_text(encoding='utf-8') if f.exists() else 'not made yet'); return 0
    try: print(e.NAME + ':', e.run()); return 0
    except Exception as x: print(f'{e.NAME.upper()} FAILED ({type(x).__name__}: {x}). The old files are still there', file=sys.stderr); return 1
if __name__ == '__main__': sys.exit(main())
