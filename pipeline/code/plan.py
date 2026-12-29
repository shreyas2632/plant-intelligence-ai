#!/usr/bin/env python3
"""Six planning workbooks in 7_mis, made after the MIS and the forecasts.

  python3 code/plan.py run        make them (done by every scheduled run)
  python3 code/plan.py status     when they were made, and did the checks pass

Action_List       what needs a person today, and the usual range of every figure
Profit_Analysis   why profit moved, margin per packing hour, the year end, late entries
Money_Lost        rejected batches, breakdowns, prices and late payers in rupees
Cash_Forecast     money in and out for 13 weeks, with every open invoice and bill
What_If           three cases side by side
Decision_Log      what was decided, and what the figure did afterwards

Yellow cells are for typing. What was typed there is read from the old file and put into the new one. If the old file cannot be read, it is left alone.
"""
import argparse, datetime as dt, json, math, os, shutil, sys, time, zipfile
from pathlib import Path
import mis as M, plan_data as D, warnings
warnings.filterwarnings('ignore', module='openpyxl')                                                   # only typed cells are read; colours that openpyxl does not know do not matter
from mis import L, LAKH, PRODUCT, month_end, back, fy_start, day, excel, serial, xlsxwriter
from plan_data import P, NAME, STEPS, months
PURPLE, BLACK, HEAD, PALE, EDGE, YELLOW, INK = '#5B2C83', '#262626', '#E4DAEF', '#F6F2FA', '#C9C1D3', '#FFF2CC', '#3B1B58'
GOOD, BAD, AMBER, GREY = '#C6E0B4', '#F8CBAD', '#FFE699', '#595959'
total = math.fsum
def num(d): x = '#,##0' + ('.' + '0' * d if d else ''); return f'{x};-{x};"-"'
def signed(d): x = '#,##0' + ('.' + '0' * d if d else ''); return f'+{x};-{x};"-"'

class Page:
    """One sheet in the house style: purple title, black line under it, ruled cells."""
    def __init__(s, book, name, title, widths, note='INR Lakh', high=False):
        s.b = book; s.name = name; s.w = w = book.wb.add_worksheet(name); s.last = len(widths) - 1; w.hide_gridlines(2); w.set_zoom(90); [w.set_column(i, i, x) for i, x in enumerate(widths)]; w.set_row(0, 30); w.set_row(1, 20); w.set_row(2, 6)
        for c in range(len(widths)): w.write_blank(0, c, None, s.F(border=0, bg_color=PURPLE)); w.write_blank(1, c, None, s.F(border=0, bg_color=BLACK))
        w.write(0, 0, title, s.F(border=0, bg_color=PURPLE, font_color='#FFFFFF', bold=True, font_size=17, indent=1)); w.write(1, 0, note, s.F(border=0, bg_color=BLACK, font_color='#FFFFFF', bold=True, indent=1))
        w.set_paper(9); w.fit_to_pages(1, 0 if high else 1); w.set_margins(.3, .3, .4, .5); w.set_footer('&L&8Synthetic data&R&8Page &P of &N'); high or w.set_landscape()
    def F(s, **k): return s.b.F(**k)
    def on_black(s, c, x, **k): s.w.write(1, c, x, s.F(border=0, bg_color=BLACK, font_color='#FFFFFF', bold=True, **k))
    def bar(s, r, a, b, text): s.w.set_row(r, 19); [s.w.write_blank(r, c, None, s.F(bg_color=BLACK, border_color=BLACK)) for c in range(a, b + 1)]; s.w.write(r, a, text, s.F(bg_color=BLACK, border_color=BLACK, font_color='#FFFFFF', bold=True, font_size=11, indent=1))
    def th(s, r, c, heads, h=20):
        s.w.set_row(r, h)
        for i, t in enumerate(heads):
            f = s.F(bold=True, bg_color=HEAD, font_color=INK, align='center', text_wrap=True, **(dict(num_format='mmm-yy') if isinstance(t, dt.date) else {})); s.w.write_datetime(r, c + i, excel(t), f) if isinstance(t, dt.date) else s.w.write(r, c + i, t, f)
    def text(s, r, c, t, **k): s.w.write(r, c, t, s.F(**{**dict(indent=1), **k}))
    def n(s, r, c, v, d=1, nf=None, **k):
        f = s.F(num_format=nf or num(d), align='right', **k); s.w.write_blank(r, c, None, f) if v is None or v == '' else s.w.write_number(r, c, v, f)
    def date(s, r, c, v, **k): f = s.F(**{**dict(num_format='dd-mmm-yy', align='center'), **k}); s.w.write_datetime(r, c, excel(v), f) if v else s.w.write_blank(r, c, None, f)
    def f(s, r, c, form, v, d=1, nf=None, **k): s.b.count += 1; s.w.write_formula(r, c, '=' + form, s.F(**{**dict(num_format=nf or num(d), align='right'), **k}), '' if v is None else v)
    def when(s, r1, c1, r2, c2, rule, **look): s.w.conditional_format(r1, c1, r2, c2, dict(type='formula', criteria='=' + rule, format=s.b.wb.add_format(look)))
    def bars(s, r1, c1, r2, c2, color='#B79AD0'): s.w.conditional_format(r1, c1, r2, c2, dict(type='data_bar', bar_color=color, bar_solid=True, bar_negative_color='#F4B183', min_type='num', min_value=0) if color != 'both' else dict(type='data_bar', bar_color='#92D050', bar_negative_color='#F4B183', bar_solid=True))
    def heat(s, r1, c1, r2, c2, high_is_bad=True): a, b = (GOOD, BAD) if high_is_bad else (BAD, GOOD); s.w.conditional_format(r1, c1, r2, c2, dict(type='3_color_scale', min_color=a, mid_color='#FFF9E5', max_color=b))
    def signs(s, r1, c1, r2, c2, plus_is_good=True): q = f'{L(c1)}{r1 + 1}'; g, b = ('>', '<') if plus_is_good else ('<', '>'); s.when(r1, c1, r2, c2, f'AND(ISNUMBER({q}),ROUND({q},2){g}0)', font_color='#2E6B1F'); s.when(r1, c1, r2, c2, f'AND(ISNUMBER({q}),ROUND({q},2){b}0)', font_color='#C00000')
    def yellow(s, r, c, v, d=1, **k):
        f = s.F(bg_color=YELLOW, **{**dict(align='right', num_format='#,##0' + ('.' + '0' * d if d else '')), **k})
        if v is None or v == '': s.w.write_blank(r, c, None, f)
        elif isinstance(v, (dt.date, dt.datetime)): s.w.write_datetime(r, c, dt.datetime(v.year, v.month, v.day), f)
        elif isinstance(v, (int, float)): s.w.write_number(r, c, v, f)
        else: s.w.write_string(r, c, str(v), f)
class Book:
    def __init__(s, path, title): s.wb = xlsxwriter.Workbook(str(path)); s.wb.set_properties(dict(title=title, subject='Synthetic data, plant PH01')); s.fm = {}; s.count = 0
    def F(s, **k):
        key = tuple(sorted(k.items()))
        if key not in s.fm: s.fm[key] = s.wb.add_format({**dict(font_name='Calibri', font_size=10, valign='vcenter', border=1, border_color=EDGE), **k})
        return s.fm[key]
    def chart(s, kind, title, size, sub=None, legend=True, nf='#,##0'):
        c = s.wb.add_chart({'type': kind, **({'subtype': sub} if sub else {})}); c.set_title({'name': title, 'name_font': {'name': 'Calibri', 'size': 12, 'color': INK}, 'overlay': False}); c.set_legend({'position': 'top', 'font': {'name': 'Calibri', 'size': 9}} if legend else {'none': True}); ax = {'num_font': {'name': 'Calibri', 'size': 9}, 'line': {'color': '#BFBFBF'}}; val = {'num_format': nf, 'num_font': {'name': 'Calibri', 'size': 9}, 'major_gridlines': {'visible': True, 'line': {'color': '#EBEBEB'}}, 'line': {'none': True}}
        c.set_x_axis({**ax, 'label_position': 'low'}); c.set_y_axis(val); c.set_chartarea({'border': {'color': EDGE}}); c.set_size({'width': size[0], 'height': size[1]}); return c

class Plan:
    FILES = ['Action_List', 'Profit_Analysis', 'Money_Lost', 'Cash_Forecast', 'What_If', 'Decision_Log']
    def __init__(s, home=M.HOME, now=None): s.home = Path(home); s.dir = s.home / '7_mis'; s.fixed = now; s.old = {}
    def now(s): return s.fixed or dt.datetime.now()
    def typed(s, file, sheet, cells):
        """What a person typed into the yellow cells of the file that is there now."""
        p = s.dir / f'{file}.xlsx'
        if not p.exists(): return None
        if file not in s.old: import openpyxl; s.old[file] = openpyxl.load_workbook(p, data_only=True)
        w = s.old[file][sheet]; return [w.cell(r + 1, c + 1).value for r, c in cells]
    def check(s, name, x, y, tol=.01): s.checks.append((name, x, y, abs(x - y) <= tol))

    # ------------------------------------------------------------ 1. what needs action
    def action_list(s, b):
        n = s.n; rows = n.actions(); p = Page(b, 'Action List', 'PLANT MIS - ACTION LIST', [5, 12, 50, 36, 22, 12, 13, 13], f'{n.asof:%d %B %Y}'); p.th(3, 0, ['No', 'Area', 'Action', 'Now', 'Usual', 'INR Lakh', 'Owner', 'Due'], 22); r = 4
        for i, a in enumerate(rows):
            p.w.set_row(r, 30 if len(a['what']) > 50 else 22); p.w.write_number(r, 0, i + 1, p.F(align='center')); p.text(r, 1, a['area']); p.text(r, 2, a['what'], bold=True, text_wrap=True); p.text(r, 3, a['now']); p.text(r, 4, a['usual'], font_color=GREY); p.n(r, 5, a['lakh'], 2 if (a['lakh'] or 0) < 1 else 1); p.text(r, 6, a['owner']); p.date(r, 7, a['due']); r += 1
        if not rows: p.w.merge_range(r, 0, r, 7, 'Nothing needs action today', p.F(align='center')); r += 1
        one = serial(n.next_day(1)); p.when(4, 7, r - 1, 7, f'$H5<={one}', bg_color=BAD, bold=True); p.when(4, 7, r - 1, 7, f'$H5<={serial(n.next_day(2))}', bg_color=AMBER); p.bars(4, 5, r - 1, 5); p.w.freeze_panes(4, 0); p.w.repeat_rows(3)
        w = n.seen; q = Page(b, 'Usual Range', 'PLANT MIS - USUAL RANGE', [13, 29, 10, 30, 11, 11, 11, 9], f'{n.asof:%d %B %Y}'); d = b.wb.add_worksheet('Data'); d.hide(); d.hide_gridlines(2); d.set_column(0, 0, 30); d.write_row(0, 0, ['Figure', 'Days in a Block'] + [f'{i} back' if i else 'Now' for i in range(26, -1, -1)], b.F(bold=True, bg_color=HEAD, font_color=INK)); q.th(3, 0, ['Area', 'Figure', 'UOM', 'Trend', 'Now', 'Usual Low', 'Usual High', 'Days']); area = None
        for i, x in enumerate(w):
            r = 4 + i; q.w.set_row(r, 20); m = len(x['x']); a = 2 + 27 - m; row = i + 2; R = f'Data!${L(a)}${row}:${L(27)}${row}'; now = f'Data!${L(28)}${row}'; d.write(i + 1, 0, x['name'], b.F()); d.write_number(i + 1, 1, x['days'], b.F()); [d.write_number(i + 1, a + j, v, b.F(num_format='#,##0.00')) for j, v in enumerate(x['x'])]
            move = f'2.66*SUMPRODUCT(ABS(Data!${L(a + 1)}${row}:${L(27)}${row}-Data!${L(a)}${row}:${L(26)}${row}))/{m - 2}'; keep = x['k'] == 'ppv'; dec = x['dec']; q.text(r, 0, x['area'] if x['area'] != area else '', bold=True); area = x['area']; q.text(r, 1, x['name']); q.text(r, 2, x['unit'], align='center', indent=0, font_color=GREY); q.w.write_blank(r, 3, None, q.F()); q.w.add_sparkline(r, 3, dict(range=f'Data!{L(a)}{row}:{L(28)}{row}', series_color='#7F6A9A', last_point=True, last_color='#C00000', weight=1.25, show_hidden=True))
            q.f(r, 4, now, x['now'], dec, bold=True); lo = f'AVERAGE({R})-{move}'; hi = f'AVERAGE({R})+{move}'; q.f(r, 5, lo if keep else f'MAX(0,{lo})', x['lo'], dec, font_color=GREY); q.f(r, 6, f'MIN(100,{hi})' if x['unit'] == '%' and not keep else hi, x['hi'], dec, font_color=GREY); q.w.write_number(r, 7, x['days'], q.F(align='center', font_color=GREY))
            z = f'E{r + 1}{">G" if x["side"] > 0 else "<F"}{r + 1}'; q.when(r, 4, r, 4, z, bg_color=BAD, font_color='#9C0006', bold=True); q.when(r, 4, r, 4, f'OR(E{r + 1}<F{r + 1},E{r + 1}>G{r + 1})', bg_color=GOOD)
        q.w.freeze_panes(4, 2)

    # ------------------------------------------------------------ 2. profit
    CHOICE = ['Budget', 'Last Month', 'Last Year', 'Budget, Year to Date', 'Last Year, Year to Date']
    def lines(s):
        """Rows of the Data sheet. The key is the month as a number: .00 actual, .25 actual in the year to date, .50 budget, .75 budget in the year to date."""
        n = s.n; bud = n.budgeted(); out = {}
        for m in n.closed:
            y = [x for x in months(fy_start(m), 12) if x <= m]; out[serial(m)] = (f'Actual {m:%b-%y}', n.facts([m])); out[serial(m) + .25] = (f'Actual, year to {m:%b-%y}', n.facts(y))
            if m in bud: out[serial(m) + .5] = (f'Budget {m:%b-%y}', n.facts([m], True))
            if all(x in bud for x in y): out[serial(m) + .75] = (f'Budget, year to {m:%b-%y}', n.facts(y, True))
        return out
    def profit(s, b):
        n = s.n; m = n.last; S = s.data = s.lines(); keys = sorted(S); p = Page(b, 'Profit Bridge', 'PLANT MIS - PROFIT BRIDGE', [30, 13, 13, 13, 13, 13, 13, 2.5, 13, 13, 13, 13, 13, 13]); N = len(keys) + 1; row = lambda k: keys.index(k); pick = 'Budget' if serial(m) + .5 in S else 'Last Month'
        p.on_black(1, 'Month', align='right', indent=1); p.w.write_datetime(1, 2, excel(m), p.F(bold=True, bg_color=YELLOW, align='center', num_format='mmm-yyyy', font_size=11)); p.on_black(3, 'Against', align='right', indent=1); p.w.merge_range(1, 4, 1, 5, pick, p.F(bold=True, bg_color=YELLOW, align='center', font_size=11)); K = len(D.LOCK)
        p.w.data_validation(1, 2, 1, 2, dict(validate='list', source=f'=Data!$Z$2:$Z${len(n.closed) + 1}')); p.w.data_validation(1, 4, 1, 4, dict(validate='list', source=s.CHOICE))
        # which two rows of Data are compared
        A = serial(m); B = A + .5 if pick == 'Budget' else serial(back(m, 1)); KEY = f'Data!$A$2:$A${N}'; ytd = 'ISNUMBER(SEARCH("Year to Date",$E$2))'; p.w.write_formula(2, 0, f'=IFERROR(MATCH($C$2+IF({ytd},0.25,0),{KEY},0),"")', None, row(A) + 1); p.w.write_formula(2, 1, f'=IFERROR(MATCH(IF(LEFT($E$2,6)="Budget",$C$2+0.5,IF($E$2="Last Month",EDATE($C$2,-1),EDATE($C$2,-12)))+IF({ytd},0.25,0),{KEY},0),"")', None, row(B) + 1); p.w.set_row(2, None, None, {'hidden': True})
        X = lambda i, which: f'INDEX(Data!${L(i + 2)}$2:${L(i + 2)}${N},${which}$3)'; a, q = S[A][1], S[B][1]; st = n.bridge(q, a); start, end = n.ebit(q), n.ebit(a); E = lambda w: f'SUM({",".join(X(i, w) for i in range(5, 10))})-{X(15, w)}-{"-".join(X(i, w) for i in range(17, 21))}'; T = 6; s.bridge_at = {}
        p.bar(3, 0, 1, 'EBIT'); p.th(4, 0, ['Step', 'INR Lakh']); prod = 18; first, tot = prod + 2, prod + 7
        p.text(5, 0, 'Start', bold=True, bg_color=PALE); p.w.write_formula(5, 0, '=$E$2&" EBIT"', p.F(bold=True, bg_color=PALE, indent=1), pick + ' EBIT'); p.f(5, 1, f'IFERROR({E("B")},"")', start, 2, bold=True, bg_color=PALE)
        use = lambda w: f'({X(15, w)}-{"-".join(X(i, w) for i in range(10, 15))}-{X(16, w)})'; vol = f'(SUM(C{first}:C{tot - 1})-SUM(B{first}:B{tot - 1}))*({"+".join(X(i, "B") for i in range(5, 10))}-{"-".join(X(i, "B") for i in range(10, 15))})/SUM(B{first}:B{tot - 1})'
        forms = [f'F{tot}', vol, f'G{tot}-B8', f'{X(16, "B")}-{X(16, "A")}', f'{use("B")}-{use("A")}'] + [f'{X(i, "B")}-{X(i, "A")}' for i in range(17, 21)]
        for i, (t, fo, v) in enumerate(zip(STEPS, forms, st)): r = T + i; p.w.set_row(r, 19); p.text(r, 0, t); p.f(r, 1, f'IFERROR({fo},"")', v, nf=signed(2))
        r = T + len(STEPS); p.text(r, 0, 'Actual EBIT', bold=True, bg_color=PALE); p.f(r, 1, f'IFERROR({E("A")},"")', end, 2, bold=True, bg_color=PALE); last = r; p.signs(T, 1, last - 1, 1); p.heat(T, 1, last - 1, 1, False)
        # product table
        r = prod - 1; p.bar(r, 0, 6, 'PRICE AND VOLUME BY PRODUCT'); p.th(r + 1, 0, ['Product', 'Quantity\nBefore', 'Quantity\nNow', 'Rate before,\nINR per 1000', 'Rate now,\nINR per 1000', 'Price Effect', 'Volume and\nMix Effect'], 32); r += 2; mb = [(q[5 + i] - q[10 + i]) / q[i] for i in range(5)]
        for i, (_, t) in enumerate(PRODUCT):
            p.w.set_row(r, 18); p.text(r, 0, t); z = r + 1; pr = lambda w: f'{X(5 + i, w)}/{X(i, w)}*1000'; p.f(r, 1, f'IFERROR({X(i, "B")},"")', q[i], 1); p.f(r, 2, f'IFERROR({X(i, "A")},"")', a[i], 1); p.f(r, 3, f'IFERROR({pr("B")},"")', q[5 + i] / q[i] * 1000, 0); p.f(r, 4, f'IFERROR({pr("A")},"")', a[5 + i] / a[i] * 1000, 0)
            p.f(r, 5, f'IFERROR(C{z}*(E{z}-D{z})/1000,"")', a[5 + i] - a[i] * q[5 + i] / q[i], nf=signed(2)); p.f(r, 6, f'IFERROR((C{z}-B{z})*({X(5 + i, "B")}-{X(10 + i, "B")})/B{z},"")', (a[i] - q[i]) * mb[i], nf=signed(2)); r += 1
        p.w.set_row(r, 18); p.text(r, 0, 'Total', bold=True, bg_color=PALE); vals = [total(q[:5]), total(a[:5]), None, None, st[0], st[1] + st[2]]
        for c, v in enumerate(vals, 1): p.f(r, c, f'IF(COUNT({L(c)}{first}:{L(c)}{tot - 1})<5,"",SUM({L(c)}{first}:{L(c)}{tot - 1}))', v, nf=signed(2) if c > 4 else num(1), bold=True, bg_color=PALE) if v is not None else p.w.write_blank(r, c, None, p.F(bg_color=PALE))
        p.signs(first - 1, 5, r, 6); p.heat(first - 1, 5, r - 1, 5, False); p.heat(first - 1, 6, r - 1, 6, False)
        # chart: a hidden foot, then total, up or down
        c0 = 16; run = start; H = []
        for i in range(last - 5 + 1):
            z = 6 + i; r = 5 + i
            if i == 0: v = (0, start, 0, 0, start); g = ('0', f'N(B{z})', '0', '0', f'N(B{z})')
            elif r == last: v = (0, end, 0, 0, end); g = ('0', f'N(B{z})', '0', '0', f'N(B{z})')
            else: x = st[i - 1]; v = (min(run, run + x), 0, max(x, 0), max(-x, 0), run + x); run += x; g = (f'MIN({L(c0 + 4)}{z - 1},{L(c0 + 4)}{z})', '0', f'MAX(N(B{z}),0)', f'MAX(-N(B{z}),0)', f'{L(c0 + 4)}{z - 1}+N(B{z})')
            [p.f(r, c0 + j, g[j], v[j], 2) for j in range(5)]
        p.w.set_column(c0, c0 + 4, None, None, {'hidden': True}); ch = b.chart('column', 'What Moved EBIT, INR Lakh', (820, 300), 'stacked', False)
        for j, col in ((0, None), (1, PURPLE), (2, '#70AD47'), (3, '#ED7D31')): ch.add_series(dict(name=['', 'EBIT', 'Up', 'Down'][j], categories=['Profit Bridge', 5, 0, last, 0], values=['Profit Bridge', 5, c0 + j, last, c0 + j], gap=45, fill={'color': col} if col else {'none': True}, border={'none': True}, **({'data_labels': {'value': True, 'num_format': {1: '#,##0;;', 2: '+#,##0;;', 3: '-#,##0;;'}[j], 'position': 'center' if j == 1 else 'inside_base', 'font': {'name': 'Calibri', 'size': 9, 'bold': True, 'color': '#FFFFFF' if j == 1 else '#262626'}}} if j else {})))
        ch.show_hidden_data(); p.w.insert_chart(3, 2, ch, {'x_offset': 8, 'y_offset': 2, 'object_position': 3}); p.w.freeze_panes(2, 0)
        s.check('Bridge closes', start + total(st), end); s.check('EBIT against Finance MIS', end, n.L('Lei', m), .02); s.products(b); s.year(b); s.late(b)
        # data
        d = b.wb.add_worksheet('Data'); d.hide(); d.hide_gridlines(2); d.freeze_panes(1, 2); d.set_column(0, 0, 11); d.set_column(1, 1, 24); d.set_column(2, 25, 12); d.set_row(0, 44); heads = ['Key', 'Line'] + [f'{t}: {x}' for x in ('Quantity', 'Revenue', 'Standard material') for _, t in PRODUCT] + ['Material Cost', 'Material Price above Standard', 'Power & Fuel', 'Repairs & Maintenance', 'Employee Cost', 'Other Fixed Cost']
        d.write_row(0, 0, heads, b.F(bold=True, bg_color=HEAD, font_color=INK, text_wrap=True, align='center')); d.write(0, 25, 'Months', b.F(bold=True, bg_color=HEAD, font_color=INK))
        for i, k in enumerate(keys): d.write_number(i + 1, 0, k, b.F(num_format='0.00')); d.write(i + 1, 1, S[k][0], b.F()); [d.write_number(i + 1, 2 + j, v, b.F(num_format='#,##0.00')) for j, v in enumerate(S[k][1])]
        for i, x in enumerate(n.closed[::-1]): d.write_datetime(i + 1, 25, excel(x), b.F(num_format='mmm-yyyy'))
    def products(s, b):
        n = s.n; z = n.closed[-12:]; a, e = z[0], month_end(z[-1]); p = Page(b, 'Product Profit', 'PLANT MIS - PRODUCT PROFIT', [29, 12, 12, 12, 12, 11, 15, 16, 12, 12]); p.on_black(2, f'{a:%b-%Y} to {e:%b-%Y}', align='left'); pack = n.packing(a, e); r = 3; p.bar(r, 0, 9, 'MARGIN PER HOUR ON THE PACKING LINES'); p.th(r + 1, 0, ['Product', 'Sold,\nLakh Tab', 'Net Sales', 'Material', 'Margin', 'Margin %', 'Packing Hours\nper Lakh Tab', 'Margin per Packing\nHour, INR', 'Rank by\nMargin %', 'Rank by\nHour'], 32); r += 2; r0 = r; R = []
        for q in P: g = lambda k: total(n.L(k + q, m) for m in z); t, v, x = g('t'), g('r'), g('x'); h = pack[q][0] / pack[q][1]; R.append((t, v, x, v - x, (v - x) / v, h, (v - x) / t / h * LAKH))
        place = lambda i, j: 1 + sum(o[j] > R[i][j] for o in R)
        for i, (_, t) in enumerate(PRODUCT):
            p.w.set_row(r, 19); z_ = r + 1; x = R[i]; p.text(r, 0, t); [p.n(r, c + 1, x[c], 1) for c in range(3)]; p.f(r, 4, f'C{z_}-D{z_}', x[3]); p.f(r, 5, f'E{z_}/C{z_}', x[4], nf='0.0%'); p.n(r, 6, x[5], 2); p.f(r, 7, f'E{z_}/B{z_}/G{z_}*100000', x[6], 0, bold=True); p.f(r, 8, f'RANK(F{z_},F${r0 + 1}:F${r0 + 5})', place(i, 4), 0, align='center'); p.f(r, 9, f'RANK(H{z_},H${r0 + 1}:H${r0 + 5})', place(i, 6), 0, align='center', bold=True); r += 1
        p.w.set_row(r, 19); p.text(r, 0, 'Total', bold=True, bg_color=PALE); tot = [total(x[c] for x in R) for c in range(4)]; [p.f(r, c + 1, f'SUM({L(c + 1)}{r0 + 1}:{L(c + 1)}{r})', tot[c], bold=True, bg_color=PALE) for c in range(4)]; p.f(r, 5, f'E{r + 1}/C{r + 1}', tot[3] / tot[1], nf='0.0%', bold=True, bg_color=PALE); hr = total(x[0] * x[5] for x in R); p.f(r, 6, f'SUMPRODUCT(B{r0 + 1}:B{r},G{r0 + 1}:G{r})/B{r + 1}', hr / tot[0], 2, bold=True, bg_color=PALE); p.f(r, 7, f'E{r + 1}/B{r + 1}/G{r + 1}*100000', tot[3] / hr * LAKH, 0, bold=True, bg_color=PALE); [p.w.write_blank(r, c, None, p.F(bg_color=PALE)) for c in (8, 9)]
        p.heat(r0, 5, r - 1, 5, False); p.heat(r0, 7, r - 1, 7, False); p.when(r0, 8, r - 1, 9, f'$I{r0 + 1}<>$J{r0 + 1}', bg_color=AMBER); s.check('Product revenue against P&L', tot[1], total(n.L('Lrv', m) for m in z), .05); load = n.load(a, e); r += 2
        if load:
            p.bar(r, 0, 4, 'HOW BUSY THE MACHINES ARE'); p.th(r + 1, 0, ['Area', 'Machines', 'Hours Used', 'Hours Open', 'Load']); r += 2; r1 = r
            for q, k, u, o in load: p.w.set_row(r, 18); p.text(r, 0, q.capitalize()); p.n(r, 1, k, 0); p.n(r, 2, u, 0); p.n(r, 3, o, 0); p.f(r, 4, f'C{r + 1}/D{r + 1}', u / o, nf='0%'); r += 1
            lim = s.n.set['packing_load_limit_pct'] / 100; p.w.conditional_format(r1, 4, r - 1, 4, dict(type='data_bar', bar_color='#B79AD0', bar_solid=True, min_type='num', min_value=0, max_type='num', max_value=1)); p.when(r1, 4, r - 1, 4, f'E{r1 + 1}>{lim}', font_color='#C00000', bold=True)
        p.w.freeze_panes(3, 1)
    def year(s, b):
        n = s.n; y = s.y = n.year_end(); ms = y['months']; k = len(y['done']); p = Page(b, 'Year End', f'PLANT MIS - YEAR END {ms[0]:%Y}-{ms[-1]:%y}', [29] + [9.6] * 12 + [12]); r = 3; w = p.w; p.th(r, 0, ['Particulars'] + ms + ['Full Year']); w.set_row(r + 1, 16); p.text(r + 1, 0, '', bg_color=PALE)
        for i in range(12): w.write(r + 1, 1 + i, 'Actual' if i < k else 'Forecast', p.F(align='center', font_size=8, bg_color=PALE if i < k else YELLOW, font_color=GREY))
        w.write(r + 1, 13, '', p.F(bg_color=PALE)); r += 2; X = [y['actual'].get(m) or y['guess'][m] for m in ms]; ebitda = [x[0] - x[1] - x[2] for x in X]; ebit = [e - x[3] for e, x in zip(ebitda, X)]; at = {}
        def row(t, vals, form=None, look={}, d=1, full=True):
            nonlocal r; w.set_row(r, 18); p.text(r, 0, t, **look); at[t] = r
            for i, v in enumerate(vals): g = {**look, **({'italic': True, 'font_color': '#6A4C93'} if i >= k and not look else {'italic': True} if i >= k else {})}; p.f(r, 1 + i, form(L(1 + i)), v, d, **g) if form else p.n(r, 1 + i, v, d, **g)
            p.f(r, 13, f'SUM(B{r + 1}:M{r + 1})', total(v for v in vals if v is not None), d, **{**look, 'bold': True}) if full else p.w.write_blank(r, 13, None, p.F(**look)); r += 1
        B = dict(bold=True, bg_color=PALE); row('Revenue', [x[0] for x in X]); row('Material Cost', [x[1] for x in X]); row('Other Operating Cost', [x[2] for x in X]); row('EBITDA', ebitda, lambda c: f'{c}6-{c}7-{c}8', B); row('Depreciation', [x[3] for x in X]); row('EBIT', ebit, lambda c: f'{c}9-{c}10', dict(bold=True, bg_color='#DCEBD9')); r += 1
        row('Budget Revenue', [y['budget'][m][0] or None for m in ms]); has = [m for m in ms if y['budget'][m][1] and y['budget'][m][0]]; row('Budget EBIT', [y['budget'][m][0] - y['budget'][m][1] if m in has else None for m in ms], full=len(has) == 12); ly = [y['ly'][m] for m in ms]; row('Last Year EBIT', [x[0] - x[1] - x[2] - x[3] if x else None for x in ly], full=all(ly)); r += 1
        full = total(ebit); p.bar(r, 0, 3, 'FULL YEAR'); p.th(r + 1, 0, ['', 'Lowest\nLikely', 'Forecast', 'Highest\nLikely'], 30); r += 2; w.set_row(r, 20); p.text(r, 0, 'EBIT', bold=True); wide = y['wide']; p.f(r, 1, f'C{r + 1}{-wide[0]:+.6f}', full - wide[0], 0); p.f(r, 2, f'N{at["EBIT"] + 1}', full, 0, bold=True, bg_color='#DCEBD9'); p.f(r, 3, f'C{r + 1}{-wide[1]:+.6f}', full - wide[1], 0); r += 1; rev = total(x[0] for x in X); br = total(v[0] for v in y['budget'].values())
        w.set_row(r, 20); p.text(r, 0, 'Revenue against Budget'); w.write_blank(r, 1, None, p.F()); p.f(r, 2, f'N{at["Revenue"] + 1}/N{at["Budget Revenue"] + 1}-1' if br else '""', rev / br - 1 if br else None, nf='+0.0%;-0.0%;0.0%', bold=True); w.write_blank(r, 3, None, p.F()); p.signs(r, 2, r, 2); r += 2; top = r - 4
        t = n.year_test
        if t:
            p.bar(r, 0, 3, f'PAST FORECASTS OF THE NEXT {len(y["todo"])} MONTHS, EBIT' if len(y['todo']) > 1 else 'PAST FORECASTS OF THE NEXT MONTH, EBIT'); p.th(r + 1, 0, ['Made at the End of', 'Forecast', 'Actual', 'Miss']); r += 2; r2 = r
            for m, f_, a_, _, _ in t[-12:]: w.write_datetime(r, 0, excel(m), p.F(num_format='mmm-yyyy', align='left', indent=1)); p.n(r, 1, f_, 0); p.n(r, 2, a_, 0); p.f(r, 3, f'B{r + 1}-C{r + 1}', f_ - a_, nf=signed(0)); r += 1
            p.when(r2, 3, r - 1, 3, f'ABS(D{r2 + 1})<=30', bg_color=GOOD); p.when(r2, 3, r - 1, 3, f'ABS(D{r2 + 1})<=80', bg_color=AMBER); p.when(r2, 3, r - 1, 3, f'ABS(D{r2 + 1})>80', bg_color=BAD)
        ch = b.chart('column', 'EBIT by Month, INR Lakh', (720, 290)); ch.add_series(dict(name='EBIT', categories=['Year End', 3, 1, 3, 12], values=['Year End', at['EBIT'], 1, at['EBIT'], 12], fill={'color': PURPLE}, border={'none': True}, gap=60, points=[None] * k + [{'fill': {'color': '#CDB8E0'}}] * (12 - k))); li = b.wb.add_chart({'type': 'line'})
        for t_, col in (('Budget EBIT', '#ED7D31'), ('Last Year EBIT', '#7F7F7F')): li.add_series(dict(name=t_, categories=['Year End', 3, 1, 3, 12], values=['Year End', at[t_], 1, at[t_], 12], line={'color': col, 'width': 2, **({'dash_type': 'dash'} if 'Last' in t_ else {})}))
        ch.combine(li); ch.set_x_axis({'num_format': 'mmm-yy', 'text_axis': True, 'num_font': {'name': 'Calibri', 'size': 9}, 'label_position': 'low'}); ch.show_blanks_as('gap'); w.insert_chart(top, 5, ch, {'x_offset': 4, 'y_offset': 2}); w.freeze_panes(5, 1); s.check('Year end: closed months against P&L', total(ebit[:k]), total(n.L('Lei', m) for m in y['done']), .02)
    def late(s, b):
        n = s.n; p = Page(b, 'Late Entries', 'PLANT MIS - LATE ENTRIES', [12, 44, 14, 14, 14, 14]); p.th(3, 0, ['Month', 'Figure', 'At Closing', 'Now', 'Difference', 'Locked On']); r = 4
        for m, t, a, z, d in n.late[:300]: p.w.write_datetime(r, 0, excel(m), p.F(num_format='mmm-yyyy', align='center')); p.text(r, 1, t); p.n(r, 2, a, 2); p.n(r, 3, z, 2); p.f(r, 4, f'D{r + 1}-C{r + 1}', z - a, nf=signed(2), bg_color=BAD); p.date(r, 5, d); r += 1
        if r == 4: p.w.merge_range(4, 0, 4, 5, 'No late entries', p.F(align='center')); r = 5
        p.w.freeze_panes(4, 0)

    # ------------------------------------------------------------ 3. money lost
    def money_lost(s, b):
        n = s.n; lo = s.lo = n.losses(); ms = n.months[-13:]; K = len(lo); cur = n.last; p = Page(b, 'Summary', 'PLANT MIS - MONEY LOST', [5, 32, 14, 12, 12, 13, 14, 12, 12]); p.on_black(2, 'Month', align='right', indent=1); p.w.write_datetime(1, 3, excel(cur), p.F(bold=True, bg_color=YELLOW, align='center', num_format='mmm-yyyy', font_size=11)); allm = n.months; Z = len(allm); C = 3; rng = lambda r: f'Data!$D${r}:${L(C + Z - 1)}${r}'; hd = f'Data!$D$1:${L(C + Z - 1)}$1'
        p.w.data_validation(1, 3, 1, 3, dict(validate='list', source=f'=Data!${L(C + max(0, Z - 24))}$1:${L(C + Z - 1)}$1')); p.th(3, 0, ['No', 'Loss', 'Area', 'Month', 'Last Month', 'Year to Date', 'Average Month,\nLast 12', 'Share of\nYear', 'Type'], 32); V = lambda x, m: x[4].get(m, 0.0)
        ytd = lambda x, m: total(V(x, q) for q in allm if fy_start(m) <= q <= m); av = lambda x, m: total(V(x, q) for q in months(back(m, 11), 12) if q in allm) / len([q for q in months(back(m, 11), 12) if q in allm]); rank = sorted(range(K), key=lambda i: -(ytd(lo[i], cur) + i * 1e-9)); h = L(C + Z + 1); FY = 'DATE(YEAR($D$2)-(MONTH($D$2)<4),4,1)'; all_y = total(ytd(x, cur) for x in lo)
        for j, i in enumerate(rank):
            r = 4 + j; x = lo[i]; z = r + 1; p.w.set_row(r, 20); p.w.write_number(r, 0, j + 1, p.F(align='center')); ix = f'MATCH(LARGE(Data!${h}$2:${h}${K + 1},$A{z}),Data!${h}$2:${h}${K + 1},0)'; g = lambda first, last: f'SUMPRODUCT(({hd}>={first})*({hd}<={last})*INDEX(Data!$D$2:${L(C + Z - 1)}${K + 1},{ix},0))'
            p.f(r, 1, f'INDEX(Data!$A$2:$A${K + 1},{ix})', x[0], align='left', indent=1, bold=True); p.f(r, 2, f'INDEX(Data!$B$2:$B${K + 1},{ix})', x[1], align='left', indent=1); p.f(r, 3, g('$D$2', '$D$2'), V(x, cur), bold=True); p.f(r, 4, g('EDATE($D$2,-1)', 'EDATE($D$2,-1)'), V(x, back(cur, 1))); p.f(r, 5, g(FY, '$D$2'), ytd(x, cur)); p.f(r, 6, f'{g("EDATE($D$2,-11)", "$D$2")}/SUMPRODUCT(({hd}>=EDATE($D$2,-11))*({hd}<=$D$2))', av(x, cur)); p.f(r, 7, f'F{z}/F${5 + K}', ytd(x, cur) / all_y, nf='0%'); p.f(r, 8, f'INDEX(Data!$C$2:$C${K + 1},{ix})', 'Booked' if x[2] else 'Estimate', align='center', font_color=GREY)
        r = 4 + K; p.w.set_row(r, 20); p.w.write_blank(r, 0, None, p.F(bg_color=PALE)); p.text(r, 1, 'Total', bold=True, bg_color=PALE); p.w.write_blank(r, 2, None, p.F(bg_color=PALE)); tv = [total(f_(x) for x in lo) for f_ in (lambda x: V(x, cur), lambda x: V(x, back(cur, 1)), lambda x: ytd(x, cur), lambda x: av(x, cur))]; [p.f(r, 3 + c, f'SUM({L(3 + c)}5:{L(3 + c)}{r})', v, bold=True, bg_color=PALE) for c, v in enumerate(tv)]; p.f(r, 7, f'SUM(H5:H{r})', 1, nf='0%', bold=True, bg_color=PALE); p.w.write_blank(r, 8, None, p.F(bg_color=PALE))
        p.bars(4, 5, r - 1, 5); p.when(4, 3, r - 1, 3, 'AND(D5>1.25*$G5,D5-$G5>1)', bg_color=BAD, font_color='#9C0006', bold=True); p.when(4, 3, r - 1, 3, 'AND(D5<0.75*$G5,$G5-D5>1)', bg_color=GOOD); ch = b.chart('bar', 'Money Lost in the Year so far, INR Lakh', (560, 290), None, False); ch.add_series(dict(categories=['Summary', 4, 1, r - 1, 1], values=['Summary', 4, 5, r - 1, 5], fill={'color': PURPLE}, border={'none': True}, gap=35, data_labels={'value': True, 'num_format': '#,##0', 'font': {'name': 'Calibri', 'size': 9}})); ch.set_y_axis({'reverse': True, 'num_font': {'name': 'Calibri', 'size': 9}, 'line': {'color': '#BFBFBF'}}); ch.set_x_axis({'visible': False, 'major_gridlines': {'visible': False}}); p.w.insert_chart(r + 2, 0, ch, {'x_offset': 4}); top = r + 2
        q = Page(b, 'By Month', 'PLANT MIS - MONEY LOST BY MONTH', [32] + [9.6] * len(ms) + [11]); q.th(3, 0, ['Loss'] + ms + ['Total']); r = 4
        for i, x in enumerate(lo): q.w.set_row(r, 19); q.text(r, 0, x[0]); [q.f(r, 1 + j, f'Data!{L(C + Z - len(ms) + j)}{i + 2}', V(x, m)) for j, m in enumerate(ms)]; q.f(r, 1 + len(ms), f'SUM(B{r + 1}:{L(len(ms))}{r + 1})', total(V(x, m) for m in ms), bold=True); q.heat(r, 1, r, len(ms)); r += 1
        q.w.set_row(r, 19); q.text(r, 0, 'Total', bold=True, bg_color=PALE); [q.f(r, 1 + j, f'SUM({L(1 + j)}5:{L(1 + j)}{r})', total(V(x, m) for x in lo for m in (ms if j == len(ms) else [ms[j]])), bold=True, bg_color=PALE) for j in range(len(ms) + 1)]; ct = b.chart('column', 'Total by Month, INR Lakh', (820, 260), None, False); ct.add_series(dict(categories=['By Month', 3, 1, 3, len(ms)], values=['By Month', r, 1, r, len(ms)], fill={'color': PURPLE}, border={'none': True}, gap=60, points=[None] * (len(ms) - 1) + ([{'fill': {'color': '#CDB8E0'}}] if ms[-1] > n.last else [None]))); ct.set_x_axis({'num_format': 'mmm-yy', 'text_axis': True, 'num_font': {'name': 'Calibri', 'size': 9}}); q.w.insert_chart(r + 2, 0, ct, {'x_offset': 4}); q.w.freeze_panes(4, 1)
        since = back(n.asof.replace(day=1), 12); B = n.bad_batches(since); q = Page(b, 'Rejected Batches', 'PLANT MIS - REJECTED BATCHES', [13, 13, 32, 46, 13], high=True); q.th(3, 0, ['Decided', 'Batch', 'Product', 'Reason', 'Material']); r = 4
        for d_, i, t, why, x in B: q.date(r, 0, day(d_)); q.text(r, 1, i); q.text(r, 2, t.replace(' Tablets', '').replace(' Film Coated', '')); q.text(r, 3, why or ''); q.n(r, 4, float(x or 0), 2); r += 1
        if B: q.f(r, 4, f'SUM(E5:E{r})', total(float(x[4] or 0) for x in B), 2, bold=True, bg_color=PALE); [q.text(r, c, 'Total' if not c else '', bold=True, bg_color=PALE) for c in range(4)]; q.bars(4, 4, r - 1, 4); q.w.autofilter(3, 0, r - 1, 4)
        q.w.freeze_panes(4, 0); q.w.repeat_rows(3); BR = n.breakdowns(since); q = Page(b, 'Breakdowns', 'PLANT MIS - BREAKDOWNS BY MACHINE', [12, 36, 16, 9, 10, 12, 13, 12], high=True); q.on_black(2, f'since {since:%b-%Y}', align='center'); q.th(3, 0, ['Machine', 'Name', 'Area', 'Stops', 'Hours', 'Repairs', 'Waiting Time', 'Total']); r = 4
        for e, t, a, c, h_, x, y in BR: q.text(r, 0, e); q.text(r, 1, t); q.text(r, 2, a.capitalize()); q.n(r, 3, c, 0); q.n(r, 4, h_, 1); q.n(r, 5, x, 2); q.n(r, 6, y, 2); q.f(r, 7, f'F{r + 1}+G{r + 1}', x + y, 2, bold=True); r += 1
        if BR: q.text(r, 0, 'Total', bold=True, bg_color=PALE); [q.text(r, c, '', bg_color=PALE) for c in (1, 2)]; [q.f(r, c, f'SUM({L(c)}5:{L(c)}{r})', total(z[c] if c < 7 else z[5] + z[6] for z in BR), 0 if c == 3 else 1 if c == 4 else 2, bold=True, bg_color=PALE) for c in range(3, 8)]; q.bars(4, 7, r - 1, 7); q.heat(4, 4, r - 1, 4)
        q.w.freeze_panes(4, 2); q = Page(b, 'Rules', 'PLANT MIS - HOW EACH LOSS IS COUNTED', [32, 12, 70], ''); q.th(3, 0, ['Loss', 'Type', 'Rule'])
        for i, x in enumerate(lo): q.w.set_row(4 + i, 19); q.text(4 + i, 0, x[0], bold=True); q.text(4 + i, 1, 'Booked' if x[2] else 'Estimate', align='center', indent=0); q.text(4 + i, 2, x[3])
        d = b.wb.add_worksheet('Data'); d.hide(); d.hide_gridlines(2); d.set_column(0, 0, 30); d.set_column(1, 2, 12); d.freeze_panes(1, 3); H = b.F(bold=True, bg_color=HEAD, font_color=INK, num_format='mmm-yyyy'); d.write_row(0, 0, ['Loss', 'Area', 'Type'], H); [d.write_datetime(0, C + j, excel(m), H) for j, m in enumerate(allm)]; d.write(0, C + Z + 1, 'Order', H)
        for i, x in enumerate(lo): d.write_row(i + 1, 0, [x[0], x[1], 'Booked' if x[2] else 'Estimate'], b.F()); [d.write_number(i + 1, C + j, V(x, m), b.F(num_format='#,##0.00')) for j, m in enumerate(allm)]; d.write_formula(i + 1, C + Z + 1, f"=SUMPRODUCT(({hd.replace('Data!', '')}>={FY.replace('$D$2', 'Summary!$D$2')})*({hd.replace('Data!', '')}<=Summary!$D$2)*{rng(i + 2).replace('Data!', '')})+ROW()*0.000000001", b.F(num_format='#,##0.00'), ytd(x, cur) + (i + 2) * 1e-9)
        one = lambda q_, *a: float(n.q(q_, *a)[0][0] or 0) / LAKH; s.check('Breakdown repairs against repair orders', total(lo[1][4].values()), one("SELECT SUM(total_cost_inr) FROM maintenance_orders WHERE order_type='BREAKDOWN' AND finished_at<?", (n.asof + dt.timedelta(1)).isoformat())); s.check('Rejected batches against material issued', total(lo[0][4].values()), one("SELECT SUM(cost_inr) FROM material_consumption WHERE batch_id IN (SELECT batch_id FROM batches WHERE batch_status='REJECTED')"))

    # ------------------------------------------------------------ 4. cash
    def cash(s, b):
        n = s.n; W = 13; wide, cover = n.cash_range(W); I, O, when = n.cash(n.asof, W); X = n.other_payments(W); old = s.typed('Cash_Forecast', '13 Weeks', [(5, 1)]); opening = old[0] if old and isinstance(old[0], (int, float)) else None; p = Page(b, '13 Weeks', 'PLANT MIS - 13-WEEK CASH FORECAST', [31] + [9.8] * W + [11]); w = p.w; p.on_black(1, f'as of {n.asof:%d %B %Y}', align='left'); ends = [n.asof + dt.timedelta(7 * (i + 1)) for i in range(W)]
        p.th(3, 0, ['Week Ending'] + [''] * W + ['13 Weeks']); [w.write_datetime(3, 1 + i, excel(d), p.F(bold=True, bg_color=HEAD, font_color=INK, align='center', num_format='dd-mmm')) for i, d in enumerate(ends)]; w.set_row(4, 4); r = 5; B = dict(bold=True, bg_color=PALE); at = {}
        p.text(r, 0, 'Opening Cash', bold=True); p.yellow(r, 1, opening, 1); w.write_comment(r, 1, 'Type the bank balance here. The books of this plant do not hold one.', {'x_scale': 1.6, 'y_scale': .6}); open_row = r; r += 1
        def block(t, rows, name):
            nonlocal r; p.bar(r, 0, W + 1, t); r += 1; a = r
            for k, v in rows: w.set_row(r, 18); p.text(r, 0, k); [p.n(r, 1 + i, x, 1) for i, x in enumerate(v)]; p.f(r, W + 1, f'SUM(B{r + 1}:{L(W)}{r + 1})', total(v), bold=True); r += 1
            T = [total(v[i] for _, v in rows) for i in range(W)]; w.set_row(r, 19); p.text(r, 0, name, **B); [p.f(r, 1 + i, f'SUM({L(1 + i)}{a + 1}:{L(1 + i)}{r})', x, **B) for i, x in enumerate(T)]; p.f(r, W + 1, f'SUM(B{r + 1}:{L(W)}{r + 1})', total(T), **B); at[name] = r; r += 1; return T
        In = block('MONEY IN', [('Invoices Sent', I['inv']), ('Orders in Hand', I['ord']), ('New Orders', I['new'])], 'Total In'); Ot = block('MONEY OUT', [('Supplier Bills in Hand', O['bill']), ('Goods on Order', O['po']), ('New Purchases', O['new']), ('Salaries', X['pay']), ('Energy, Repairs and Overheads', X['bill']), ('GST on Sales', X['gst'])], 'Total Out'); r += 1; net = [x - y for x, y in zip(In, Ot)]; z0 = opening or 0.0; run = []; c = z0
        for x in net: c += x; run.append(c)
        w.set_row(r, 20); p.text(r, 0, 'Net for the Week', bold=True); [p.f(r, 1 + i, f'{L(1 + i)}{at["Total In"] + 1}-{L(1 + i)}{at["Total Out"] + 1}', x, bold=True) for i, x in enumerate(net)]; p.f(r, W + 1, f'SUM(B{r + 1}:{L(W)}{r + 1})', total(net), bold=True); at['net'] = r; r += 1
        for t, v, g in (('Closing Cash', run, None), ('Lowest Likely', [x - h for x, (_, h) in zip(run, wide)], [-h for _, h in wide]), ('Highest Likely', [x - l for x, (l, _) in zip(run, wide)], [-l for l, _ in wide])):
            w.set_row(r, 20); lk = dict(bold=True, bg_color='#DCEBD9') if not g else dict(font_color=GREY); p.text(r, 0, t, **lk) if g else p.f(r, 0, f'IF($B${open_row + 1}="","Running Total","Closing Cash")', 'Running Total' if opening is None else t, align='left', indent=1, **lk); at[t] = r
            for i, x in enumerate(v): q = L(1 + i); p.f(r, 1 + i, (f'N($B${open_row + 1})+{q}{at["net"] + 1}' if not i else f'{L(i)}{r + 1}+{q}{at["net"] + 1}') if not g else f'{q}{at["Closing Cash"] + 1}{g[i]:+.6f}', x, **lk)
            w.write_blank(r, W + 1, None, p.F(**lk)); r += 1
        [p.f(open_row, 1 + i, f'{L(i)}{at["Closing Cash"] + 1}', run[i - 1], font_color=GREY) for i in range(1, W)]; w.write_blank(open_row, W + 1, None, p.F())
        p.signs(at['net'], 1, at['net'], W + 1)
        for k in ('Closing Cash', 'Lowest Likely'): p.when(at[k], 1, at[k], W, f'AND($B${open_row + 1}<>"",B{at[k] + 1}<0)', bg_color=BAD, font_color='#9C0006')          # red only when a bank balance was typed
        ch = b.chart('line', 'Cash over 13 Weeks, INR Lakh', (900, 270)); [ch.add_series(dict(name=['13 Weeks', at[t], 0], categories=['13 Weeks', 3, 1, 3, W], values=['13 Weeks', at[t], 1, at[t], W], line={'color': c_, 'width': wd, **({'dash_type': 'dash'} if wd < 2 else {})})) for t, c_, wd in (('Closing Cash', PURPLE, 2.75), ('Lowest Likely', '#ED7D31', 1.5), ('Highest Likely', '#70AD47', 1.5))]; ch.set_x_axis({'num_format': 'dd-mmm', 'text_axis': True, 'num_font': {'name': 'Calibri', 'size': 9}, 'label_position': 'low'}); w.insert_chart(r + 1, 0, ch, {'x_offset': 4}); w.freeze_panes(5, 1); w.set_selection(open_row, 1, open_row, 1)
        cu, bills = n.customers(when); q = Page(b, 'Customers', 'PLANT MIS - OWED BY CUSTOMERS', [30, 12, 12, 13, 13, 13, 12, 11, 13, 15]); q.th(3, 0, ['Customer', 'Total Owed', 'Not Due', '1 - 30 Days\nLate', '31 - 60 Days\nLate', 'Over 60 Days\nLate', 'Late, %', 'Terms,\nDays', 'Usually Late\nby, Days', 'Expected in\n4 Weeks'], 32); r = 4; lim = n.asof + dt.timedelta(28); four = {k: total(x[5] for x in bills if x[0] == k and x[6] <= lim) for _, k, *_ in cu}
        for _, t, v, terms, late in cu: z = r + 1; q.w.set_row(r, 19); q.text(r, 0, t); q.f(r, 1, f'SUM(C{z}:F{z})', total(v), bold=True); [q.n(r, 2 + i, x, 1) for i, x in enumerate(v)]; q.f(r, 6, f'IF(B{z}=0,0,SUM(D{z}:F{z})/B{z})', total(v[1:]) / total(v) if total(v) else 0, nf='0%'); q.n(r, 7, terms, 0); q.n(r, 8, late, 0); q.n(r, 9, four[t], 1); r += 1
        q.w.set_row(r, 19); q.text(r, 0, 'Total', **B); tt = [total(v[i] for _, _, v, _, _ in cu) for i in range(4)]; ow = total(tt); [q.f(r, c, f'SUM({L(c)}5:{L(c)}{r})', x, **B) for c, x in zip((1, 2, 3, 4, 5, 9), [ow] + tt + [total(four.values())])]; q.f(r, 6, f'SUM(D{r + 1}:F{r + 1})/B{r + 1}', total(tt[1:]) / ow if ow else 0, nf='0%', **B); [q.w.write_blank(r, c, None, q.F(**B)) for c in (7, 8)]; q.bars(4, 1, r - 1, 1)
        for c, x in ((3, AMBER), (4, BAD), (5, '#F4B183')): q.when(4, c, r - 1, c, f'{L(c)}5>0', bg_color=x)
        q.heat(4, 8, r - 1, 8); q.w.freeze_panes(4, 1); s.check('Owed by customers against MIS', ow, n.v('jar', n.asof, n.asof)); s.check('Late money against MIS', total(tt[1:]), n.v('jod', n.asof, n.asof))
        q = Page(b, 'Open Invoices', 'PLANT MIS - OPEN INVOICES', [30, 14, 13, 13, 11, 13, 14], high=True); q.th(3, 0, ['Customer', 'Invoice', 'Date', 'Due', 'Days Late', 'INR Lakh', 'Expected']); r = 4
        for t, i, a, d_, l, x, e in bills: q.text(r, 0, t); q.text(r, 1, i); q.date(r, 2, a); q.date(r, 3, d_); q.n(r, 4, l, 0); q.n(r, 5, x, 2); q.date(r, 6, e); r += 1
        if bills: q.when(4, 4, r - 1, 4, '$E5>30', bg_color=BAD, bold=True); q.when(4, 4, r - 1, 4, '$E5>0', bg_color=AMBER); q.bars(4, 5, r - 1, 5); q.w.autofilter(3, 0, r - 1, 6)
        q.w.freeze_panes(4, 0); q.w.repeat_rows(3); su = n.suppliers(when); q = Page(b, 'Supplier Bills', 'PLANT MIS - SUPPLIER BILLS TO PAY', [30, 14, 30, 13, 13, 11, 13, 14], high=True); q.th(3, 0, ['Supplier', 'Order', 'Material', 'Bill Date', 'Due', 'Days Late', 'INR Lakh', 'Expected']); r = 4
        for t, i, m, a, d_, l, x, e in su: q.text(r, 0, t); q.text(r, 1, i); q.text(r, 2, m); q.date(r, 3, a); q.date(r, 4, d_); q.n(r, 5, l, 0); q.n(r, 6, x, 2); q.date(r, 7, e); r += 1
        if su: q.when(4, 5, r - 1, 5, '$F5>0', bg_color=AMBER); q.bars(4, 6, r - 1, 6); q.w.autofilter(3, 0, r - 1, 7)
        q.w.freeze_panes(4, 0); q.w.repeat_rows(3); s.check('Supplier bills against MIS', total(x[6] for x in su), n.v('due', n.asof, n.asof))
        T = n.tests; q = Page(b, 'Accuracy', 'PLANT MIS - PAST CASH FORECASTS, 13 WEEKS', [14, 13, 13, 11, 13, 13, 11]); q.w.write(3, 0, '', q.F(bg_color=BLACK, border_color=BLACK)); q.bar(3, 1, 3, 'FROM CUSTOMERS'); q.bar(3, 4, 6, 'TO SUPPLIERS'); q.th(4, 0, ['Made On', 'Forecast', 'Actual', 'Miss', 'Forecast', 'Actual', 'Miss']); r = 5
        for d_, i, ai, o, ao in T: q.date(r, 0, d_); q.n(r, 1, total(i), 0); q.n(r, 2, total(ai), 0); q.f(r, 3, f'B{r + 1}/C{r + 1}-1', total(i) / total(ai) - 1, nf='+0%;-0%;0%'); q.n(r, 4, total(o), 0); q.n(r, 5, total(ao), 0); q.f(r, 6, f'E{r + 1}/F{r + 1}-1', total(o) / total(ao) - 1, nf='+0%;-0%;0%'); r += 1
        for c in (3, 6): q.when(5, c, r - 1, c, f'ABS({L(c)}6)<=0.05', bg_color=GOOD); q.when(5, c, r - 1, c, f'ABS({L(c)}6)<=0.1', bg_color=AMBER); q.when(5, c, r - 1, c, f'ABS({L(c)}6)>0.1', bg_color=BAD)
        s.cover = cover

    # ------------------------------------------------------------ 5. what if
    INPUTS = [('VOLUME, LAKH TABLETS A YEAR', [(f'{t}', '%') for _, t in PRODUCT]), ('SELLING PRICE, INR PER 1000', [(f'{t}', '%') for _, t in PRODUCT]), ('COST, INR LAKH A YEAR', [('API', '%'), ('Other Raw Material', '%'), ('Packing Material', '%'), ('Batch Yield, %', 'points'), ('Batches Rejected, %', '%'), ('Energy', '%'), ('Salaries', '%'), ('Repairs', '%')]), ('CASH, DAYS', [('Customers Pay after', 'days'), ('Stock Held for', 'days'), ('Suppliers Paid after', 'days')])]
    CASES = [('API price up 10%', {10: 10}), ('Cheaper but more', {**{i: 5 for i in range(5)}, **{i: -3 for i in range(5, 10)}}), ('Fewer rejects, faster cash', {13: .5, 14: -50, 18: -5})]
    @staticmethod
    def case(z, x):
        """One case: x is the list of 21 changes. Returns the result lines."""
        v = [1 + i / 100 for i in x[:5]]; pr = [1 + i / 100 for i in x[5:10]]; q = total(a * b for a, b in zip(z['qty'], v)); qr = q / total(z['qty']); rev = total(a * b * c for a, b, c in zip(z['rev'], v, pr)); base = total(total(m) for m in z['mat'].values()); m = total(total(a * b for a, b in zip(z['mat'][k], v)) * (1 + x[10 + i] / 100) for i, k in enumerate(('API', 'OTHER', 'PACKAGING'))) * z['yield_'] / (z['yield_'] + x[13]) + z['bad'] * x[14] / 100
        en = z['energy'] * (1 + z['moves'] * (qr - 1)) * (1 + x[15] / 100); pe = z['people'] * (1 + x[16] / 100); re_ = z['repairs'] * (1 + x[17] / 100); eb = rev - m - en - pe - re_ - z['other']; hrs = total(a * b * c for a, b, c in zip(z['qty'], v, z['hours'])); ow = z['owed'] * rev / total(z['rev']) + x[18] * rev * z['gst'] / 365; st = z['stock'] * m / base + x[19] * m / 365; du = z['due'] * m / base + x[20] * m / 365
        return [rev, m, en, pe, re_, z['other'], eb, z['dep'], eb - z['dep'], (eb - z['dep']) / rev, ow, st, du, ow + st - du, hrs / z['room'] if z['room'] else 0]
    def what_if(s, b):
        n = s.n; z = s.z = n.base(); flat = [i for _, g in s.INPUTS for i in g]; p = Page(b, 'Cases', 'PLANT MIS - WHAT IF', [33, 9, 14, 17, 17, 17, 2, 13, 13, 13]); w = p.w; p.on_black(1, f'Last 12 closed months, to {z["months"][-1]:%b-%Y}', align='left'); rows = []; r = 4
        for t, g in s.INPUTS: r += 1; rows += [r + i for i in range(len(g))]; r += len(g)
        cells = [(3, c) for c in (3, 4, 5)] + [(x, c) for c in (3, 4, 5) for x in rows]; old = s.typed('What_If', 'Cases', cells); names = [str(x or f'Case {i + 1}') for i, x in enumerate(old[:3])] if old else [c[0] for c in s.CASES]; val = [[float(v) if isinstance(v, (int, float)) else 0.0 for v in old[3 + i * len(rows):3 + (i + 1) * len(rows)]] for i in range(3)] if old else [[float(c[1].get(j, 0)) for j in range(len(rows))] for c in s.CASES]
        w.set_row(3, 32); p.th(3, 0, ['', 'Change in', 'Today'], 32); [w.write_string(3, 3 + i, t, p.F(bg_color=YELLOW, bold=True, align='center', text_wrap=True)) for i, t in enumerate(names)]; r = 4; j = 0; today = [('Base', 1, i) for i in range(5)] + [('Rate', 0, i) for i in range(5)]
        base = [*z['qty'], *[a / q * 1000 for a, q in zip(z['rev'], z['qty'])], *[total(z['mat'][k]) for k in ('API', 'OTHER', 'PACKAGING')], z['yield_'], z['rejects'], z['energy'], z['people'], z['repairs'], z['owed'] / (total(z['rev']) * z['gst']) * 365, z['stock'] / total(total(m) for m in z['mat'].values()) * 365, z['due'] / total(total(m) for m in z['mat'].values()) * 365]
        ref = [f'Base!$B${4 + i}' for i in range(5)] + [f'Base!$C${4 + i}/Base!$B${4 + i}*1000' for i in range(5)] + [f'SUM(Base!${c}$4:${c}$8)' for c in 'DEF'] + [f'Base!$B${q}' for q in (11, 12, 13, 15, 16)] + ['Base!$B$20/(SUM(Base!$C$4:$C$8)*Base!$B$23)*365', 'Base!$B$21/SUM(Base!$D$4:$F$8)*365', 'Base!$B$22/SUM(Base!$D$4:$F$8)*365']
        for t, g in s.INPUTS:
            p.bar(r, 0, 5, t); r += 1
            for name, u in g: w.set_row(r, 17); p.text(r, 0, name); p.text(r, 1, u, align='center', indent=0, font_color=GREY); p.f(r, 2, ref[j], base[j], 2 if name.endswith('%') else 0, font_color=GREY); [p.yellow(r, 3 + i, val[i][j], 1, num_format='+#,##0.0;-#,##0.0;0') for i in range(3)]; r += 1; j += 1
        p.when(rows[0], 3, rows[-1], 5, f'AND(ISNUMBER(D{rows[0] + 1}),D{rows[0] + 1}<>0)', bold=True, bg_color='#FFD966'); w.data_validation(rows[0], 3, rows[-1], 5, dict(validate='decimal', criteria='between', minimum=-100, maximum=300, error_title='Number', error_message='Type a number, such as 5 or -3', ignore_blank=True)); R = {i: rows[i] + 1 for i in range(len(rows))}
        r += 1; p.th(r, 0, ['Result, INR Lakh a Year', '', 'Today'], 30); [p.f(r, 3 + i, f'{L(3 + i)}4', t, bold=True, bg_color=HEAD, font_color=INK, align='center', text_wrap=True) for i, t in enumerate(names)]; [p.f(r, 7 + i, f'"Change, "&{L(3 + i)}4', 'Change, ' + t, bold=True, bg_color=HEAD, font_color=INK, align='center', text_wrap=True) for i, t in enumerate(names)]; w.set_row(r, 44); head = r; r += 1; o = r + 1
        lab = ['Revenue', 'Material', 'Energy', 'Salaries', 'Repairs', 'Quality, Laboratory and Overhead', 'EBITDA', 'Depreciation', 'EBIT', 'EBIT %', 'Owed by Customers', 'Stock', 'Owed to Suppliers', 'Cash Tied Up', 'Load on the Packing Lines']; res = [s.case(z, [0.0] * 21)] + [s.case(z, v) for v in val]
        def forms(c):
            X = (lambda i: f'{c}{R[i]}') if c != 'C' else (lambda i: '0'); g = lambda i: f'(1+{c}{R[i]}:{c}{R[i + 4]}/100)' if c != 'C' else '1'; q = f'SUMPRODUCT(Base!$B$4:$B$8*{g(0)})'; mat = '+'.join(f'SUMPRODUCT(Base!${k}$4:${k}$8*{g(0)})*(1+{X(10 + i)}/100)' for i, k in enumerate('DEF')); M_ = 'SUM(Base!$D$4:$F$8)'; at = lambda i: f'{c}{o + i}'
            return [f'SUMPRODUCT(Base!$C$4:$C$8*{g(0)}*{g(5)})', f'({mat})*Base!$B$11/(Base!$B$11+{X(13)})+Base!$B$14*{X(14)}/100', f'Base!$B$13*(1+Base!$B$18*({q}/SUM(Base!$B$4:$B$8)-1))*(1+{X(15)}/100)', f'Base!$B$15*(1+{X(16)}/100)', f'Base!$B$16*(1+{X(17)}/100)', 'Base!$B$17', f'{at(0)}-SUM({at(1)}:{at(5)})', 'Base!$B$19', f'{at(6)}-{at(7)}', f'{at(8)}/{at(0)}',
                    f'Base!$B$20*{at(0)}/SUM(Base!$C$4:$C$8)+{X(18)}*{at(0)}*Base!$B$23/365', f'Base!$B$21*{at(1)}/{M_}+{X(19)}*{at(1)}/365', f'Base!$B$22*{at(1)}/{M_}+{X(20)}*{at(1)}/365', f'{at(10)}+{at(11)}-{at(12)}', f'IF(Base!$B$24=0,0,SUMPRODUCT(Base!$B$4:$B$8*{g(0)}*Base!$G$4:$G$8)/Base!$B$24)']
        F_ = [forms(c) for c in 'CDEF']
        for i, t in enumerate(lab):
            key = t in ('EBITDA', 'EBIT', 'Cash Tied Up'); pc = i in (9, 14); g = dict(bold=True, bg_color='#DCEBD9') if key else {}; w.set_row(r, 18); p.text(r, 0, t, **g); p.text(r, 1, '', **g); [p.f(r, 2 + c, F_[c][i], res[c][i], 0, nf='0.0%' if pc else None, **g) for c in range(4)]; [p.f(r, 7 + c, f'{L(3 + c)}{r + 1}-$C{r + 1}', res[c + 1][i] - res[0][i], nf='+0.0%;-0.0%;"-"' if pc else signed(0), **g) for c in range(3)]
            if i in (0, 6, 8, 9): p.signs(r, 7, r, 9)
            elif i in (1, 2, 3, 4, 5, 10, 11, 13): p.signs(r, 7, r, 9, False)
            if i == 14: p.when(r, 2, r, 5, f'C{r + 1}>{n.set["packing_load_limit_pct"] / 100}', bg_color=BAD, font_color='#9C0006', bold=True)
            r += 1
        e = o + 7; ch = b.chart('column', 'EBIT a Year, INR Lakh', (300, 300), None, False); ch.add_series(dict(categories=['Cases', head, 2, head, 5], values=['Cases', e, 2, e, 5], gap=70, fill={'color': PURPLE}, border={'none': True}, points=[{'fill': {'color': '#A6A6A6'}}, None, None, None], data_labels={'value': True, 'num_format': '#,##0', 'font': {'name': 'Calibri', 'size': 9, 'bold': True}})); w.insert_chart(4, 7, ch, {'x_offset': 2, 'y_offset': 2}); w.freeze_panes(4, 1); w.set_selection(rows[0], 3, rows[0], 3)
        # what one step is worth
        q = Page(b, 'What a Step Is Worth', 'PLANT MIS - WHAT A STEP IS WORTH', [34, 24, 17, 17]); q.th(3, 0, ['Lever', 'Step', 'EBIT a Year', 'Cash, Once'], 22); one = lambda i, d: (lambda a, c: (c[8] - a[8], a[13] - c[13]))(res[0], s.case(z, [float(d) if j in (i if isinstance(i, range) else [i]) else 0.0 for j in range(21)])); rv, mt = 'SUM(Base!$C$4:$C$8)', 'SUM(Base!$D$4:$F$8)'; ma = 'SUM(Base!${0}$4:${0}$8)'
        lev = [('Selling Price', '1% higher', range(5, 10), 1, f'{rv}*0.01', False), ('Volume', '1% more', range(0, 5), 1, f'({rv}-{mt}-Base!$B$13*Base!$B$18)*0.01', False), ('API Price', '1% lower', 10, -1, ma.format('D') + '*0.01', False), ('Other Raw Material Price', '1% lower', 11, -1, ma.format('E') + '*0.01', False), ('Packing Material Price', '1% lower', 12, -1, ma.format('F') + '*0.01', False), ('Batch Yield', '1 point higher', 13, 1, f'{mt}*(1-Base!$B$11/(Base!$B$11+1))', False), ('Rejected Batches', '10% fewer', 14, -10, 'Base!$B$14*0.1', False), ('Energy Price', '1% lower', 15, -1, 'Base!$B$13*0.01', False), ('Salaries', '1% lower', 16, -1, 'Base!$B$15*0.01', False), ('Repairs', '1% lower', 17, -1, 'Base!$B$16*0.01', False), ('Customers Pay', '1 day sooner', 18, -1, f'{rv}*Base!$B$23/365', True), ('Stock Held', '1 day less', 19, -1, f'{mt}/365', True), ('Suppliers Paid', '1 day later', 20, 1, f'{mt}/365', True)]
        lev = [(t, st, fo, c, one(i, d)[1 if c else 0]) for t, st, i, d, fo, c in lev]; lev.sort(key=lambda x: (x[3], -x[4])); r = 4
        for t, st, fo, c, v in lev: q.w.set_row(r, 20); q.text(r, 0, t, bold=True); q.text(r, 1, st); q.f(r, 3 if c else 2, fo, v, 1); q.w.write_blank(r, 2 if c else 3, None, q.F()); r += 1
        q.bars(4, 2, r - 1, 2); q.bars(4, 3, r - 1, 3, '#9DC3E6'); q.w.freeze_panes(4, 0)
        d = b.wb.add_worksheet('Base'); d.hide(); d.hide_gridlines(2); d.set_column(0, 0, 44); d.set_column(1, 6, 15); H = b.F(bold=True, bg_color=HEAD, font_color=INK, text_wrap=True, align='center'); g = b.F(num_format='#,##0.00##', align='right'); d.write(0, 0, f'{z["months"][0]:%b-%Y} to {z["months"][-1]:%b-%Y}, INR Lakh', b.F(border=0, bold=True)); d.write_row(2, 0, ['Product', 'Sold, Lakh Tab', 'Net Sales', 'API', 'Other Raw Material', 'Packing Material', 'Packing Hours per Lakh Tab'], H)
        for i, (_, t) in enumerate(PRODUCT): d.write(3 + i, 0, t, b.F()); d.write_row(3 + i, 1, [z['qty'][i], z['rev'][i], z['mat']['API'][i], z['mat']['OTHER'][i], z['mat']['PACKAGING'][i], z['hours'][i]], g)
        for i, (t, v) in enumerate([('Batch Yield, %', z['yield_']), ('Batches Rejected, %', z['rejects']), ('Energy', z['energy']), ('Material in Rejected Batches', z['bad']), ('Salaries', z['people']), ('Repairs', z['repairs']), ('Quality, Laboratory and Overhead', z['other']), ('Share of Energy that Moves with Volume', z['moves']), ('Depreciation', z['dep']), ('Owed by Customers, Average', z['owed']), ('Stock, Average', z['stock']), ('Owed to Suppliers, Average', z['due']), ('GST Factor on Invoices', z['gst']), ('Hours Open on the Packing Lines', z['room'])]): d.write(10 + i, 0, t, b.F()); d.write_number(10 + i, 1, v, g)
        s.check('What if: today against P&L', res[0][8], total(n.L('Lei', m) for m in z['months']), .05)

    # ------------------------------------------------------------ 6. decisions
    ROWS = 25
    def decisions(s, b):
        n = s.n; me = n.measures(); K = len(me); cells = [(4 + i, c) for i in range(s.ROWS) for c in range(1, 8)]; old = s.typed('Decision_Log', 'Decisions', cells)
        if old: T = [old[i * 7:i * 7 + 7] for i in range(s.ROWS)]
        else:
            pick = {'Buy': 'Batches Rejected, %', 'Stop': 'Batches Rejected, %', 'Same': 'Breakdown Hours a Day'}; T = [[a, o, 'Proposed', pick.get(a.split()[0]), None, round(lo / LAKH, 1) if lo else None, None] for a, o, lo, hi in n.proposals()]; T += [[None] * 7 for _ in range(s.ROWS - len(T))]
        p = Page(b, 'Decisions', 'PLANT MIS - DECISION LOG', [5, 52, 21, 11, 32, 12, 12, 12, 11, 11, 11, 12, 11]); w = p.w; p.th(3, 0, ['No', 'Decision', 'Owner', 'Status', 'Measured by', 'Started', 'Expected,\nLakh a Year', 'Review On', 'Before', 'After', 'Change', 'Worth so far,\nINR Lakh', 'Reached'], 34); days = min(n.f.n, 1100); off = n.f.n - days; top, bot = 3, 2 + days; A = f'Data!$A${top}:$A${bot}'; last = serial(n.asof); H = f'Data!$B$1:${L(2 * K)}$1'; full = f'Data!$B${top}:${L(2 * K)}${bot}'
        for i, t in enumerate(T):
            r = 4 + i; z = r + 1; w.set_row(r, 30 if t[0] and len(str(t[0])) > 55 else 20); w.write_number(r, 0, i + 1, p.F(align='center', font_color=GREY)); p.yellow(r, 1, t[0], align='left', indent=1, text_wrap=True, num_format='@'); p.yellow(r, 2, t[1], align='left', indent=1, num_format='@', text_wrap=True); p.yellow(r, 3, t[2], align='center', num_format='@'); p.yellow(r, 4, t[3], align='left', indent=1, num_format='@'); p.yellow(r, 5, day(t[4]) if isinstance(t[4], (dt.date, dt.datetime)) else t[4], align='center', num_format='dd-mmm-yy'); p.yellow(r, 6, t[5], 1); p.yellow(r, 7, day(t[6]) if isinstance(t[6], (dt.date, dt.datetime)) else t[6], align='center', num_format='dd-mmm-yy')
            col = f'MATCH($E{z},{H},0)'; pick = lambda q, k: f'SUMIFS(INDEX({full},0,{col}+{k}),{A},">="&{q[0]},{A},"<="&{q[1]})'; bf, af = (f'$F{z}-90', f'$F{z}-1'), (f'$F{z}', f'{last}'); g = lambda q: f'IF(OR($E{z}="",$F{z}="",$F{z}>{last}),"",IFERROR({pick(q, 0)}/{pick(q, 1)}*INDEX(Data!$B$2:${L(2 * K)}$2,{col}),""))'
            x = s.decided(me, t[3], t[4]); p.f(r, 8, g(bf), x[0], 2); p.f(r, 9, g(af), x[1], 2); p.f(r, 10, f'IF(OR(I{z}="",J{z}=""),"",J{z}-I{z})', x[2], nf=signed(2)); lak = f'INDEX(Data!$B$2:${L(2 * K)}$2,{col}+1)'; p.f(r, 11, f'IF(K{z}="","",IF({lak}=0,"",K{z}*{lak}*({last}-$F{z}+1)))', x[3], nf=signed(1), bold=True); p.f(r, 12, f'IF(OR(L{z}="",N($G{z})=0),"",L{z}/($G{z}*({last}-$F{z}+1)/365))', x[3] / (t[5] * ((n.asof - day(t[4])).days + 1) / 365) if x[3] not in ('', None) and isinstance(t[5], (int, float)) and t[5] else '', nf='0%')
        e = 3 + s.ROWS; w.data_validation(4, 3, e, 3, dict(validate='list', source=['Proposed', 'Approved', 'Running', 'Done', 'Dropped'])); w.data_validation(4, 4, e, 4, dict(validate='list', source=f'=Data!${L(2 * K + 2)}$2:${L(2 * K + 2)}${K + 1}')); [w.data_validation(4, c, e, c, dict(validate='date', criteria='>=', value=dt.date(2024, 7, 1), error_message='Type a date, such as 15-Jan-2027', ignore_blank=True)) for c in (5, 7)]
        for t, c in (('Proposed', '#DDEBF7'), ('Approved', '#BDD7EE'), ('Running', AMBER), ('Done', GOOD), ('Dropped', '#D9D9D9')): p.when(4, 3, e, 3, f'$D5="{t}"', bg_color=c)
        p.when(4, 7, e, 7, f'AND($H5<>"",$H5<={last},$D5<>"Done",$D5<>"Dropped")', bg_color=BAD, bold=True); p.signs(4, 11, e, 11); p.when(4, 12, e, 12, 'AND(ISNUMBER($M5),$M5>=0.9)', bg_color=GOOD); p.when(4, 12, e, 12, 'AND(ISNUMBER($M5),$M5>=0.5)', bg_color=AMBER); p.when(4, 12, e, 12, 'ISNUMBER($M5)', bg_color=BAD); w.freeze_panes(4, 2); w.set_selection(4, 1, 4, 1); w.repeat_rows(3)
        d = b.wb.add_worksheet('Data'); d.hide(); d.set_column(0, 0, 11); d.set_column(1, 2 * K, 13); d.set_column(2 * K + 2, 2 * K + 2, 34); d.freeze_panes(2, 1); h = b.F(bold=True, bg_color=HEAD, font_color=INK, text_wrap=True); d.set_row(0, 44); d.write(0, 0, 'Date', h); d.write(1, 0, 'Factor', h); d.write(0, 2 * K + 2, 'Measures', h); g = b.F(num_format='#,##0.00##'); q = b.F(num_format='dd-mmm-yy')
        for j, (t, a, bt, k, side, x) in enumerate(me): d.write(0, 1 + 2 * j, t, h); d.write(0, 2 + 2 * j, 'divided by', h); d.write_number(1, 1 + 2 * j, k, g); d.write_number(1, 2 + 2 * j, (x or 0) * side, g); d.write(1 + j, 2 * K + 2, t, b.F()); [(d.write_number(2 + i - off, 1 + 2 * j, a[i], g), d.write_number(2 + i - off, 2 + 2 * j, bt[i], g)) for i in range(off, n.f.n)]
        for i in range(off, n.f.n): d.write_datetime(2 + i - off, 0, excel(n.f.days[i]), q)
    def decided(s, me, name, start):
        """Before: the 90 days up to the start. After: from the start to the last data day."""
        x = next((m for m in me if m[0] == name), None); st = day(start) if isinstance(start, (dt.date, dt.datetime)) else None
        if not x or not st or st > s.n.asof: return ('', '', '', '')
        i = (st - D.FIRST).days; f = lambda a, b: total(x[1][max(a, 0):b]) / total(x[2][max(a, 0):b]) * x[3] if total(x[2][max(a, 0):b]) else ''; a, b = f(i - 90, i), f(i, s.n.f.n)
        if '' in (a, b): return (a, b, '', '')
        return (a, b, b - a, (b - a) * x[5] * x[4] * ((s.n.asof - st).days + 1) if x[5] else '')

    # ------------------------------------------------------------ run
    TITLE = {'Action_List': ('Action List', 'action_list'), 'Profit_Analysis': ('Profit Analysis', 'profit'), 'Money_Lost': ('Money Lost', 'money_lost'), 'Cash_Forecast': ('Cash Forecast', 'cash'), 'What_If': ('What If', 'what_if'), 'Decision_Log': ('Decision Log', 'decisions')}
    def run(s):
        t0 = time.time(); s.dir.mkdir(exist_ok=True); s.checks = []; made, wait, bad, cells = [], [], [], 0
        try:
            s.n = D.Numbers(s.home, s.fixed); new = s.n.lock(); todo = [f for f in s.FILES if s.n.has_sales or f not in ('Cash_Forecast', 'What_If')]; (s.dir / 'archive').mkdir(exist_ok=True)
            for f in todo:
                if (s.dir / f'~${f}.xlsx').exists() and time.time() - (s.dir / f'~${f}.xlsx').stat().st_mtime < 86400: wait.append(f); continue
                p = s.dir / f'building_{f}.xlsx'; title, how = s.TITLE[f]
                try:
                    b = Book(p, title); getattr(s, how)(b); b.wb.close(); cells += b.count
                    with zipfile.ZipFile(p) as z:
                        if z.testzip() or p.stat().st_size < 6000: raise RuntimeError('the new file is not whole')
                    if f in s.old: shutil.copyfile(s.dir / f'{f}.xlsx', s.dir / 'archive' / f'{f}_before.xlsx')          # the last version with a person's typing in it
                    os.replace(p, s.dir / f'{f}.xlsx'); made.append(f)
                except Exception as e: bad.append(f'{f}: {type(e).__name__}: {e}'[:200]); p.unlink(missing_ok=True)
        except Exception as e: bad.append(f'{type(e).__name__}: {e}'[:300])
        finally:
            if getattr(s, 'n', None): s.n.close()
        off = [c[0] for c in s.checks if not c[3]]; res = 'FAILED' if bad else 'CHECK FAILED' if off else 'WAITING' if wait else 'OK'
        (s.dir / 'plan_status.json').write_text(json.dumps(dict(at=f'{s.now():%Y-%m-%d %H:%M:%S}', result=res, message='; '.join(bad + off + [f'{f}.xlsx is open in Excel' for f in wait])[:400], data_until=s.n.asof.isoformat() if getattr(s, 'n', None) else None, files=made, checks=[dict(check=c[0], file=round(c[1], 4), second_way=round(c[2], 4), passed=c[3]) for c in s.checks]), indent=1), encoding='utf-8')
        s.ok = not bad; return f'{len(made)} files, {sum(c[3] for c in s.checks)} of {len(s.checks)} checks passed, {cells:,} formulas, {time.time() - t0:.1f} s' + (f'. Open in Excel, left alone: {", ".join(wait)}' if wait else '') + (f'. FAILED: {"; ".join(bad + off)}' if bad or off else '')
    def status(s): p = s.dir / 'plan_status.json'; return p.read_text() if p.exists() else 'not made yet'
def main(a=None):
    p = argparse.ArgumentParser(); p.add_argument('--home', default=str(M.HOME)); p.add_argument('--now'); p.add_argument('cmd', choices=['run', 'status']); a = p.parse_args(a); m = Plan(a.home, dt.datetime.fromisoformat(a.now) if a.now else None)
    if a.cmd == 'status': print(m.status()); return 0
    x = m.run(); print('Planning:', x); return 0 if m.ok else 1
if __name__ == '__main__': sys.exit(main())
