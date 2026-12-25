"""The Excel file of a review pack. Every figure is a formula over the sheet Master; the period dates stand on Summary."""
import math
import finance as F, mis as M
from mis import L, PRODUCT, CUSTOMER, FIXED, excel, number, xlsxwriter
NAVY, BLUE, PALE, SOFT, EDGE = '#1F3864', '#2F5597', '#D9E2F3', '#F3F6FB', '#BFC9D9'; RAG = {2: ('#C6E0B4', '#1E5631'), 1: ('#FFE699', '#7F6000'), 0: ('#F8CBAD', '#9C0006')}

TREND = {'Production': ['packed'], 'Quality': ['rejp'], 'Engineering': ['oep', 'oek'], 'Supply Chain': ['otp'], 'Sales': ['rev'], 'Finance': ['Leb', 'Ctr'], 'People & Energy': ['kpt']}

class Book:
    def __init__(s, e, p, path):
        s.e, s.p = e, p; e.wb = s.wb = xlsxwriter.Workbook(str(path)); s.wb.set_properties(dict(title=f'{p["title"]} {p["label"]}', subject='Synthetic data, plant PH01')); e.f = {}; e.formulas = 0; e.used = set(); wk = p['kind'] == 'weekly'
        s.bname = 'Contribution Bridge' if wk else 'EBITDA Bridge'; names = ['Summary'] + [n for n, _ in p['sections']] + [s.bname, 'Action Taken', 'Action Plan', 'Master']; s.w = {n: s.wb.add_worksheet(n) for n in names}
        s.per = [('Actual', p['r'])] + ([] if p['kind'] == 'yearly' else [('Previous', p['prev'])]) + [('Last Year', p['ly'])] + ([] if p['kind'] == 'yearly' else [('MTD' if wk else 'YTD', p['ytd']), ('MTD LY' if wk else 'YTD LY', p['ytdly'])]); s.tr = p['trend']
        ids = [x[0] for _, ls in p['sections'] for x in ls]; ids += [t for _, ls in p['sections'] for _, _, t in ls if t and t != 'set'] + [x + q for q, _ in PRODUCT for x in ('t', 'r', 'bq', 'BQ', 'BR', 'pl')] + [q for q, _ in PRODUCT] + ['c' + k for k, _ in CUSTOMER] + ['BC' + k for k in F.ORDER] + [('L' + k if k in FIXED else k) for k in F.ORDER] + ['Lmt', 'Bmt', 'me', 'days']
        e.need = e.needs(ids); e.dc = {k: i + 2 for i, k in enumerate(e.need)}
        for n, ls in p['sections']: s.section(s.w[n], n, ls)
        s.summary(); s.bridge(); s.actions(); e.w = s.w; e.master(s.w['Master']); s.w['Summary'].activate(); s.wb.close()
    F = lambda s, **k: s.e.F(**{'border_color': EDGE, **k})
    def at(s, j): c = L(1 + j); return f'Summary!${c}$4', f'Summary!${c}$5'                         # where the from and to dates of period j stand
    def head(s, w, title, last, widths):
        w.hide_gridlines(2); w.set_zoom(90); [w.set_column(i, i, x) for i, x in enumerate(widths)]; b = dict(border=0, bg_color=NAVY, font_color='#FFFFFF', bold=True); w.set_row(0, 30); w.set_row(1, 20)
        for c in range(last + 1): w.write_blank(0, c, None, s.F(**b)); w.write_blank(1, c, None, s.F(**{**b, 'bg_color': BLUE}))
        w.write(0, 0, title, s.F(**b, font_size=16, indent=1)); w.write(1, 0, s.p['label'], s.F(**{**b, 'bg_color': BLUE}, indent=1)); w.set_landscape(); w.set_paper(9); w.fit_to_pages(1, 0); w.set_margins(.3, .3, .4, .5); w.set_footer('&L&8Plant PH01. Synthetic data&R&8Page &P')
    def th(s, w, r, c, t, **k): w.write(r, c, t, s.F(bold=True, bg_color=PALE, font_color=NAVY, align='center', text_wrap=True, **k))
    def fig(s, w, r, c, k, j, rng, **g):
        """Figure k of period j."""
        lo, hi = s.at(j); v = s.e.val(k, rng); s.e.formulas += 1; w.write_formula(r, c, f'=IF({hi}="","",IFERROR({s.e.total(k, lo, hi)},""))', s.F(num_format=number(s.e.dec(k)), align='right', **g), v); return v
    def calc(s, w, r, c, f, v, nf, **g): s.e.formulas += 1; w.write_formula(r, c, f'=IFERROR({f},"")', s.F(num_format=nf, align='right', **g), v)
    def target(s, w, r, c, x, t):
        k = x['k']
        if t is None: w.write_blank(r, c, None, s.F()); return ''
        if t == 'set': w.write_number(r, c, x['target'], s.F(num_format=number(s.e.dec(k)) if x['target'] else '0', align='right', font_color='#0000FF')); return x['target']
        return s.fig(w, r, c, t, 0, s.p['r'])
    def rag(s, w, r, c, good, tcol):
        """Colour of the actual figure, live in Excel."""
        if not good: return
        A, T = f'${L(c)}{r + 1}', f'${L(tcol)}{r + 1}'; m = s.e.set['amber_within_pct'] / 100; ok = f'{A}{">=" if good > 0 else "<="}{T}'; near = f'AND({T}<>0,({A}-{T})/ABS({T})*{good}>=-{m})'
        for i, q in ((2, ok), (1, near), (0, 'TRUE')): w.conditional_format(r, c, r, c, dict(type='formula', criteria=f'=AND(ISNUMBER({A}),ISNUMBER({T}),{q})', format=s.wb.add_format(dict(bg_color=RAG[i][0], font_color=RAG[i][1], bold=True)), stop_if_true=True))
    def block(s, w, r, heads, rows, widthfirst=1):
        """A small table: rows of (name, target id or None, figure id, more is better)."""
        [s.th(w, r, c, t) for c, t in zip([1, 3, 4, 5, 6, 7, 8] + ([9, 10] if len(s.per) > 3 else []), heads)]; s.th(w, r, 0, 'S.No'); s.th(w, r, 2, 'UOM'); r += 1; r0 = r
        for i, (name, t, k, good) in enumerate(rows, 1):
            g = {}; w.write(r, 0, i, s.F(align='center')); w.write(r, 1, name, s.F(indent=1)); w.write(r, 2, s.e.unit(k), s.F(align='center', font_color='#595959')); tv = s.fig(w, r, 3, t, 0, s.p['r']) if t else (w.write_blank(r, 3, None, s.F()), '')[1]; a = s.fig(w, r, 4, k, 0, s.p['r'], bold=True); s.var(w, r, a, tv); [s.fig(w, r, 6 + j, k, j, rng) for j, (_, rng) in enumerate(s.per) if j]; s.rag(w, r, 4, good, 3); r += 1
        w.write(r, 0, '', s.F(bg_color=PALE)); w.write(r, 1, 'Total', s.F(bold=True, bg_color=PALE, indent=1)); w.write(r, 2, '', s.F(bg_color=PALE)); cols = [3, 4] + [6 + j for j in range(1, len(s.per))]; tot = {}
        for c in cols:
            ks = [(x[1] if c == 3 else x[2]) for x in rows]; rng = s.p['r'] if c < 6 else s.per[c - 6][1]; v = [s.e.val(k, rng) if k else '' for k in ks]; tot[c] = '' if '' in v else math.fsum(v); C = L(c); s.calc(w, r, c, f'IF(COUNT({C}{r0 + 1}:{C}{r})<{len(rows)},"",SUM({C}{r0 + 1}:{C}{r}))', tot[c], number(2), bold=True, bg_color=PALE)
        s.var(w, r, tot[4], tot[3], bold=True, bg_color=PALE); return r + 2
    def var(s, w, r, a, t, **g): no = '' in (a, t); s.calc(w, r, 5, f'IF(D{r + 1}="","",E{r + 1}-D{r + 1})', '' if no else a - t, number(2), **g); s.calc(w, r, 6, f'IF(D{r + 1}="","",E{r + 1}/D{r + 1}-1)', '' if no or not t else a / t - 1, '+0.0%;-0.0%;0.0%', **g)
    def section(s, w, n, ls):
        cols = ['Target', 'Actual', 'Variance', 'Variance %'] + [x[0] for x in s.per[1:]]; c1 = 3 + len(cols); last = c1 + len(s.tr); s.head(w, n.upper(), last, [6, 34, 11] + [11.5] * len(cols) + [1.5] + [10] * len(s.tr)); r = 3; w.set_row(2, 6); w.set_row(r, 30)
        for c, t in enumerate(['S.No', 'Particulars', 'UOM'] + cols): s.th(w, r, c, t)
        for i, q in enumerate(s.tr): s.th(w, r, c1 + 1 + i, s.e.short(s.p['kind'], q))
        r += 1
        for i, (k, good, t) in enumerate(ls, 1):
            x = s.p['rows'][k]; w.set_row(r, 17); w.write(r, 0, i, s.F(align='center')); w.write(r, 1, x['name'], s.F(indent=1)); w.write(r, 2, x['unit'], s.F(align='center', font_color='#595959')); tv = s.target(w, r, 3, x, t); a = s.fig(w, r, 4, k, 0, s.p['r'], bold=True); s.var(w, r, a, tv); [s.fig(w, r, 6 + j, k, j, rng) for j, (_, rng) in enumerate(s.per) if j]; [s.fig(w, r, c1 + 1 + j, k, len(s.per) + j, q, bg_color=SOFT) for j, q in enumerate(s.tr)]; s.rag(w, r, 4, good, 3); r += 1
        r += 1; h = lambda a, b: [a, b, 'Actual', 'Variance', 'Variance %'] + [x[0] for x in s.per[1:]]
        if n == 'Production': r = s.block(w, r, h('Product', 'Plan'), [(m, 'pl' + q, q, 1) for q, m in PRODUCT])
        if n == 'Sales': r = s.block(w, r, h('Product', 'Budget'), [(m, 'BR' + q, 'r' + q, 1) for q, m in PRODUCT]); r = s.block(w, r, h('Customer', 'Budget'), [(m, None, 'c' + q, 0) for q, m in CUSTOMER])
        if n == 'Finance': wk = s.p['kind'] == 'weekly'; r = s.block(w, r, h('Cost Head', 'Budget'), [(F.HEADS[q], 'BC' + q, 'L' + q if q in FIXED else q, -1) for q in F.ORDER if not (wk and q in FIXED)])
        w.freeze_panes(4, 3); s.chart(w, n, ls, c1 + 1, r)
    def chart(s, w, n, ls, c1, r):
        ks = TREND[n]; ks = [k for k in ks if k in s.p['rows']][:2]; pct = s.e.unit(ks[0]) == '%'; at = {k: 4 + i for i, (k, _, _) in enumerate(ls)}; ch = s.wb.add_chart({'type': 'line' if pct else 'column'})
        for k, col in zip(ks, (BLUE, '#A9B4C6')): ch.add_series(dict(name=s.p['rows'][k]['name'], categories=[n, 3, c1, 3, c1 + len(s.tr) - 1], values=[n, at[k], c1, at[k], c1 + len(s.tr) - 1], gap=70, **({'line': {'color': col, 'width': 2.25}, 'marker': {'type': 'circle', 'size': 5, 'fill': {'color': col}, 'border': {'color': col}}} if pct else {'fill': {'color': col}})))
        ch.set_title({'name': ' and '.join(s.p['rows'][k]['name'] for k in ks) + f', {s.e.unit(ks[0])}', 'name_font': {'size': 12, 'color': NAVY}, 'overlay': False}); ch.set_legend({'position': 'top', 'font': {'size': 9}} if len(ks) > 1 else {'none': True}); ch.set_y_axis({'major_gridlines': {'visible': True, 'line': {'color': '#E5E5E5'}}, 'line': {'none': True}, 'num_format': '#,##0', 'num_font': {'size': 9}, **({} if pct or min([0] + [v for q in s.tr for v in [s.e.val(ks[0], q)] if v != '']) < 0 else {'min': 0})}); ch.set_x_axis({'text_axis': True, 'num_font': {'size': 9}, 'label_position': 'low'}); ch.set_chartarea({'border': {'color': EDGE}}); ch.set_size({'width': 760, 'height': 270})
        w.insert_chart(r if n not in ('Production', 'Sales', 'Finance') else 5 + len(ls), 1 if n not in ('Production', 'Sales', 'Finance') else c1, ch, {'x_offset': 2, 'y_offset': 6})
    def summary(s):
        w = s.w['Summary']; p = s.p; s.head(w, 'PLANT PH01 - ' + p['title'].upper(), 11, [30] + [12] * 8 + [2, 12, 12]); n = 1 + len(s.per) + len(s.tr)
        for j, rng in enumerate([x[1] for x in s.per] + s.tr):                                    # from and to of every period, hidden
            for r, d in ((3, rng[0]), (4, rng[1])): (w.write_datetime(r, 1 + j, excel(d), s.F(num_format='dd-mmm-yy')) if rng[0] >= M.FIRST else w.write_string(r, 1 + j, ''))
        w.set_row(3, None, None, {'hidden': True}); w.set_row(4, None, None, {'hidden': True}); w.set_row(2, 6); r = 5; w.set_row(r, 30); [s.th(w, r, c, t) for c, t in enumerate(['Key Figure', 'UOM', 'Target', 'Actual', 'Variance', 'Variance %'] + [x[0] for x in s.per[1:3]])]; r += 1; good = {x[0]: (x[1], x[2]) for _, ls in p['sections'] for x in ls}
        for x in p['score']:
            k = x['k']; g, t = good[k]; w.set_row(r, 19); w.write(r, 0, x['name'], s.F(indent=1, bold=True)); w.write(r, 1, x['unit'], s.F(align='center', font_color='#595959')); tv = s.target(w, r, 2, x, t); a = s.fig(w, r, 3, k, 0, p['r'], bold=True); no = '' in (a, tv); s.calc(w, r, 4, f'IF(C{r + 1}="","",D{r + 1}-C{r + 1})', '' if no else a - tv, number(2)); s.calc(w, r, 5, f'IF(C{r + 1}="","",D{r + 1}/C{r + 1}-1)', '' if no or not tv else a / tv - 1, '+0.0%;-0.0%;0.0%'); [s.fig(w, r, 5 + j, k, j, s.per[j][1]) for j in range(1, len(s.per[:3]))]; s.rag(w, r, 3, g, 2); r += 1
        s.th(w, 5, 10, 'Key Figures'); s.th(w, 5, 11, 'Number')
        for i, (t, v) in enumerate(zip(('On target', 'Close', 'Missed'), p['count'])): w.write(6 + i, 10, t, s.F(bg_color=RAG[2 - i][0], font_color=RAG[2 - i][1], bold=True, align='center')); w.write(6 + i, 11, v, s.F(align='center', bold=True))
        r += 1; w.write(r, 0, 'Prepared by', s.F(bold=True, bg_color=SOFT)); w.merge_range(r, 1, r, 2, '', s.F()); w.write(r, 3, 'Checked by', s.F(bold=True, bg_color=SOFT)); w.merge_range(r, 4, r, 5, '', s.F()); w.write(r, 6, 'Approved by', s.F(bold=True, bg_color=SOFT)); w.merge_range(r, 7, r, 8, '', s.F()); w.set_row(r, 26); w.freeze_panes(6, 1)
    def bridge(s):
        w = s.w[s.bname]; b = s.p['bridge']; s.head(w, s.bname.upper(), 11, [30, 14, 14, 2, 10, 10, 10, 10, 10, 10, 10, 10])
        if not b: return
        e = s.e; now, ly = s.at(0), s.at(2); T = lambda k, q=now: e.total(k, *q); wk = s.p['kind'] == 'weekly'; bud = b['base'] == 'Budget'; Q = lambda p: T('BQ' + p) if bud else T('t' + p, ly); R = lambda p: T('BR' + p) if bud else T('r' + p, ly); act = lambda h, q=now: T('L' + h if h in FIXED else h, q); P = [p for p, _ in PRODUCT]; r = 3; w.set_row(2, 6)
        [s.th(w, r, c, t) for c, t in enumerate(['Particulars', 'INR Lakh', 'Running Total'])]; r += 1; r0 = r; vol = '+'.join(f'({T("t" + p)}-{Q(p)})*{R(p)}/{Q(p)}' for p in P); heads = [n for n, _ in b['steps'][3:]]; H = {v: k for k, v in F.HEADS.items()}
        f = [T('Bct' if wk else 'Beb') if bud else T('Ctr' if wk else 'Leb', ly), vol, f'{T("rev")}-({"+".join(R(p) for p in P)})-B{r0 + 2}', f'{T("Bmt") if bud else T("Lmt", ly)}-{T("Lmt")}'] + [f'{T("BC" + H[n]) if bud else act(H[n], ly)}-{act(H[n])}' for n in heads]; vals = [b['start']] + [v for _, v in b['steps']]; run = 0
        for i, (n, g, v) in enumerate(zip([f'{b["what"][0].upper()}{b["what"][1:]} - {b["base"]}'] + [n for n, _ in b['steps']], f, vals)):
            k = dict(bold=True, bg_color=PALE) if i == 0 else {}; w.write(r, 0, n, s.F(indent=1, **k)); s.calc(w, r, 1, g, v, number(2), **k); run += v; s.calc(w, r, 2, f'B{r + 1}' if i == 0 else f'C{r}+B{r + 1}', run, number(2), **k)
            if i: [w.conditional_format(r, 1, r, 1, dict(type='cell', criteria=c, value=0, format=s.wb.add_format(dict(bg_color=RAG[q][0], font_color=RAG[q][1])))) for c, q in (('>', 2), ('<', 0))]
            r += 1
        k = dict(bold=True, bg_color=PALE); w.write(r, 0, f'{b["what"][0].upper()}{b["what"][1:]} - Actual', s.F(indent=1, **k)); s.calc(w, r, 1, T('Ctr' if wk else 'Leb'), b['end'], number(2), **k); s.calc(w, r, 2, f'B{r + 1}', b['end'], number(2), **k); w.freeze_panes(4, 1)
        ch = s.wb.add_chart({'type': 'bar'}); ch.add_series(dict(name='INR Lakh', categories=[s.bname, r0 + 1, 0, r - 1, 0], values=[s.bname, r0 + 1, 1, r - 1, 1], fill={'color': '#70AD47'}, invert_if_negative=True, invert_if_negative_color='#C55A11', gap=50, data_labels={'value': True, 'num_format': '#,##0.0;-#,##0.0', 'font': {'size': 9}})); ch.set_legend({'none': True}); ch.set_title({'name': 'Change by Cause, INR Lakh', 'name_font': {'size': 12, 'color': NAVY}, 'overlay': False}); ch.set_y_axis({'reverse': True, 'label_position': 'low', 'num_font': {'size': 9}}); ch.set_x_axis({'visible': False, 'major_gridlines': {'visible': False}}); ch.set_size({'width': 640, 'height': 380}); ch.set_chartarea({'border': {'color': EDGE}}); w.insert_chart(3, 4, ch)
    def actions(s):
        t = lambda k, v: s.e.text(k, v); wrap = dict(text_wrap=True, valign='top'); w = s.w['Action Taken']; s.head(w, 'ACTION TAKEN ON PREVIOUS REVIEW', 8, [6, 30, 14, 15, 15, 13, 40, 24, 30]); w.set_row(2, 6); [s.th(w, 3, c, x) for c, x in enumerate(['S.No', 'Point', 'Target', 'Previous', 'Now', 'Status', 'Action', 'Responsible', 'Remarks'])]
        for i, x in enumerate(s.p['done'], 1):
            r = 3 + i; w.set_row(r, 32); q = RAG[{'Closed': 2, 'Improving': 1, 'Open': 0}[x['status_now']]]
            for c, v in enumerate([i, x['name'], t(x['k'], x['target']), t(x['k'], x['actual']), t(x['k'], x['now']), x['status_now'], x['action'], x['owner'], x['remark']]): w.write(r, c, v, s.F(**wrap, align='center' if c in (0, 2, 3, 4, 5) else 'left', **(dict(bg_color=q[0], font_color=q[1], bold=True) if c == 5 else {})))
        w = s.w['Action Plan']; s.head(w, 'ACTION PLAN', 9, [0, 6, 28, 14, 14, 44, 40, 24, 13, 13, 30]); w.set_column(0, 0, None, None, {'hidden': True}); w.write(0, 1, 'ACTION PLAN', s.F(border=0, bg_color=NAVY, font_color='#FFFFFF', bold=True, font_size=16)); w.write(1, 1, s.p['label'], s.F(border=0, bg_color=BLUE, font_color='#FFFFFF', bold=True)); [w.write_blank(q, 10, None, s.F(border=0, bg_color=c)) for q, c in ((0, NAVY), (1, BLUE))]; w.set_row(2, 6); [s.th(w, 3, c, x) for c, x in enumerate(['Key', 'S.No', 'Point', 'Target', 'Actual', 'Cause', 'Action', 'Responsible', 'Due Date', 'Status', 'Remarks'])]
        for i, x in enumerate(s.p['plan'], 1):
            r = 3 + i; w.set_row(r, 34)
            for c, v in enumerate([x['k'], i, x['name'], t(x['k'], x['target']), t(x['k'], x['actual']), x['cause'], x['action'], x['owner']]): w.write(r, c, v, s.F(**wrap, align='center' if c in (1, 3, 4) else 'left'))
            w.write_datetime(r, 8, excel(x['due']), s.F(**wrap, align='center', num_format='dd-mmm-yy')); w.write(r, 9, 'Open', s.F(**wrap, align='center', bg_color='#FFF2CC')); w.write_blank(r, 10, None, s.F(**wrap, bg_color='#FFF2CC'))
        if s.p['plan']: w.data_validation(4, 9, 3 + len(s.p['plan']), 9, dict(validate='list', source=['Open', 'In progress', 'Closed']))
        w.freeze_panes(4, 3)
def build(e, p, path): Book(e, p, path)
