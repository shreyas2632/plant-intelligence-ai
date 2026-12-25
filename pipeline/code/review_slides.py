"""The PowerPoint file of a review pack, and the charts that the Word report uses too. Look: settings/review_template.pptx."""
import math
from pathlib import Path
import deck, finance as F
from deck import *
from pptx.util import Emu
RAGC = {2: ('C6E0B4', '1E5631'), 1: ('FFE699', '7F6000'), 0: ('F8CBAD', '9C0006')}
def rgb(x): return RGBColor.from_string(x)
def template(path):
    """Three layouts: cover, contents of a section, title only."""
    deck.template(path); p = Presentation(str(path)); p.slide_layouts[0].name = 'Content'; t = p.slide_layouts[0].placeholders[0]; t.top, t.height, t.width = I(.62), I(.95), I(12.13); p.core_properties.title = 'Management Review'; p.save(str(path))

def charts(e, p):
    """Name -> chart: title, categories, series, colours, number format, kind (col, bar, line, fall)."""
    r = p['r']; v = lambda k, q=r: e.val(k, q); P = PRODUCT; nz = lambda x: None if x == '' else round(x, 2); tr = p['trend']; lab = [e.short(p['kind'], q) for q in tr]; out = {}
    out['production'] = ('Production Plan and Tablets Packed by Product, Lakh Tab', [n for _, n in P], [('Packed', [nz(v(k)) for k, _ in P]), ('Plan', [nz(v('pl' + k)) for k, _ in P])], [BLUE, GREY], '#,##0.0' if p['kind'] == 'weekly' else '#,##0', 'bar')
    out['quality'] = ('Deviations Raised by Severity, Nos', lab, [(n, [nz(v(k, q)) for q in tr]) for n, k in (('Critical', 'd1'), ('Major', 'd2'), ('Minor', 'd3'))], [RED, BLUE, GREY], '0;;', 'stack')
    out['engineering'] = ('Overall Equipment Effectiveness, %', lab, [('Compression', [nz(v('oep', q)) for q in tr]), ('Packing', [nz(v('oek', q)) for q in tr])], [BLUE, AMBER], '0', 'line')
    out['supply'] = ('On-Time Delivery of Suppliers, %', lab, [('On time', [nz(v('otp', q)) for q in tr])], [BLUE], '0', 'col')
    b = v('BRT') != ''; L_ = p['ly']; out['sales'] = (f'Net Sales and {"Budget" if b else "Last Year"} by Product, INR Lakh', [n for _, n in P], [('Net Sales', [nz(v('r' + k)) for k, _ in P]), ('Budget' if b else 'Last Year', [nz(v('BR' + k) if b else v('r' + k, L_)) for k, _ in P])], [BLUE, GREY], '#,##0.0' if p['kind'] in ('weekly', 'monthly') else '#,##0', 'bar')
    k = 'Ctr' if p['kind'] == 'weekly' else 'Leb'; out['finance'] = (f'Net Sales and {"Contribution" if k == "Ctr" else "EBITDA"}, INR Lakh', lab, [('Net Sales', [nz(v('rev', q)) for q in tr]), ('Contribution' if k == 'Ctr' else 'EBITDA', [nz(v(k, q)) for q in tr])], [GREY, BLUE], '#,##0', 'col')
    out['people'] = ('Power per 1000 Tablets, kWh', lab, [('kWh per 1000 tablets', [nz(v('kpt', q)) for q in tr])], [BLUE], '0.00', 'line')
    if p['bridge']: z = p['bridge']; out['bridge'] = (f'{z["what"][0].upper()}{z["what"][1:]}: {z["base"]} to Actual, INR Lakh', [z['base']] + [n for n, _ in z['steps']] + ['Actual'], z, None, '#,##0.0' if abs(z['end']) < 500 else '#,##0', 'fall')
    return out

class Review(deck.Deck):
    def __init__(s, home):
        t = Path(home) / 'settings' / 'review_template.pptx'
        if not t.exists(): template(t)
        s.p = Presentation(str(t)); s.layout = s.p.slide_layouts[0]; s.names = []; s.yearly = False
    def page(s, sec, title, notes=''):
        x = s.slide(title, notes or title); n = len(s.names)
        if sec in s.names:
            i = s.names.index(sec)
            for j in range(n): c = s.card(.6 + j * .22, .3, .13, .13, DARK if j == i else GREY, name=f'Section mark {j + 1}')
            s.text(.6 + n * .22 + .08, .24, 6, .25, (f'{i + 1}. {sec}', 11, T.ACCENT_6, True), MSO_ANCHOR.MIDDLE, 'Section')
        return x
    def table(s, x, y, w, widths, rows, size=12, h=.36, head=1, align=None, fills=None, name='Table', hh=None):
        """rows: lists of text; the first is the heading. fills: {(row, column): status}."""
        if 'Previous' in rows[0] and 'Last Year' in rows[0] and s.yearly:                             # for a year both are the same period
            j = rows[0].index('Previous'); cut = lambda q: q[:j] + q[j + 1:]; rows = [cut(list(q)) for q in rows]; widths = cut(list(widths)); align = cut(list(align)) if align else None; fills = {(r, c - (c > j)): v for (r, c), v in (fills or {}).items()}
        g = s.s.shapes.add_table(len(rows), len(rows[0]), I(x), I(y), I(w), I(h * len(rows))); g.name = name; t = g.table; t.horz_banding = False; t.first_row = True; g._element.graphic.graphicData.tbl.tblPr.find(qn('a:tableStyleId')).text = '{5940675A-B579-460E-94D1-54222C63F5DA}'; k = w / sum(widths)
        for c, q in enumerate(widths): t.columns[c].width = I(q * k)
        for r, row in enumerate(rows):
            t.rows[r].height = I((hh or h) if r < head else h)
            for c, v in enumerate(row):
                z = t.cell(r, c); z.margin_left = z.margin_right = I(.07); z.margin_top = z.margin_bottom = I(.03); z.vertical_anchor = MSO_ANCHOR.MIDDLE; z.fill.solid(); top = r < head; q = z.text_frame.paragraphs[0]; z.text_frame.word_wrap = True; q.alignment = PP_ALIGN.CENTER if top and c else (align[c] if align else PP_ALIGN.LEFT); u = q.add_run(); u.text = str(v); u.font.size = Pt(size); st = (fills or {}).get((r, c))
                if top: z.fill.fore_color.theme_color = BLUE; u.font.color.theme_color = WHITE; u.font.bold = True
                elif st is not None: z.fill.fore_color.rgb = rgb(RAGC[st][0]); u.font.color.rgb = rgb(RAGC[st][1]); u.font.bold = True
                else: z.fill.fore_color.theme_color = WHITE if r % 2 else SOFT; u.font.color.theme_color = INK; u.font.bold = c == 0
        return t
    def plot(s, c, x, y, w, h, title=True, size=11):
        """One native chart from the shared description."""
        name, cats, ser, colours, fmt, kind = c; size = min(size, 10) if len(cats) > 10 and kind != 'fall' else size; d = CategoryChartData(number_format=fmt); d.categories = cats
        if title: s.text(x + .1, y, w - .2, .3, (name, 13, T.ACCENT_6, True), name='Chart title'); y += .32; h -= .32
        if kind == 'fall':
            z = ser; run = z['start']; base, up, down, tot = [0], [None], [None], [z['start']]
            for _, q in z['steps']: lo, hi = sorted((run, run + q)); base.append(round(lo, 2)); up.append(round(q, 2) if q >= 0 else None); down.append(round(-q, 2) if q < 0 else None); tot.append(None); run += q
            base.append(0); up.append(None); down.append(None); tot.append(z['end'])
            if min(base + [run]) < 0: return s.plot((name, cats[1:-1], [('Change', [round(q, 2) for _, q in z['steps']])], [BLUE], fmt, 'bar'), x, y, w, h, False, size)
            ser = [('Base', base), ('Total', [None if q is None else round(q, 2) for q in tot]), ('Better', up), ('Worse', down), ('Label', [round(max(base + [z['start'], z['end']]) * .12, 2)] * len(cats))]; colours = [None, DARK, GREEN, RED, None]; tags = [f'{z["start"]:,.1f}'] + [f'{q:+,.1f}' for _, q in z['steps']] + [f'{z["end"]:,.1f}']
        for n, v in ser: d.add_series(n, v)
        ty = {'bar': XL_CHART_TYPE.BAR_CLUSTERED, 'line': XL_CHART_TYPE.LINE_MARKERS, 'stack': XL_CHART_TYPE.COLUMN_STACKED, 'fall': XL_CHART_TYPE.BAR_STACKED}.get(kind, XL_CHART_TYPE.COLUMN_CLUSTERED); g = s.s.shapes.add_chart(ty, I(x), I(y), I(w), I(h), d); g.name = name; c = g.chart; c.has_title = False; c.font.size = Pt(size); c.font.color.theme_color = INK
        g._element.nvGraphicFramePr.cNvPr.set('descr', name + '. ' + '; '.join(f'{n}: ' + ', '.join(f'{a} {b:,.1f}' for a, b in zip(cats, v) if b is not None) for n, v in ser if n not in ('Base', 'Label')))
        c.has_legend = len(ser) > 1 and kind != 'fall'
        if c.has_legend: c.legend.position = XL_LEGEND_POSITION.TOP; c.legend.include_in_layout = False
        v, k = c.value_axis, c.category_axis; v.visible = False; v.has_major_gridlines = False; k.major_tick_mark = XL_TICK_MARK.NONE; k.tick_label_position = XL_TICK_LABEL_POSITION.LOW; k.format.line.color.theme_color = GREY; k.has_major_gridlines = False; allv = [q for n, w_ in ser for q in w_ if q is not None]
        if kind == 'line': lo, hi = min(allv), max(allv); v.minimum_scale = max(0, lo - (hi - lo) * .6 - .01); v.maximum_scale = hi + (hi - lo) * .5 + .01
        elif min(allv) >= 0: v.minimum_scale = 0
        if kind in ('bar', 'fall'): k.reverse_order = True
        o = c.plots[0]
        if kind != 'line': o.gap_width = 55; o.overlap = 100 if kind in ('stack', 'fall') else -5
        for q, colour in zip(o.series, colours):
            if kind == 'line': q.format.line.color.theme_color = colour; q.format.line.width = Pt(2.25); q.smooth = False; q.marker.format.fill.solid(); q.marker.format.fill.fore_color.theme_color = colour; q.marker.format.line.color.theme_color = colour; q.marker.size = 6
            elif colour is None:
                q.format.fill.background(); q.format.line.fill.background()
                if q.name == 'Label':
                    for i, tag in enumerate(tags): b = q.points[i].data_label; f = b.text_frame; f.text = tag; f.paragraphs[0].runs[0].font.size = Pt(size); b.position = XL_LABEL_POSITION.INSIDE_BASE
                continue
            else: q.format.fill.solid(); q.format.fill.fore_color.theme_color = colour; q.invert_if_negative = False
            if kind == 'fall': continue
            lb = q.data_labels; lb.show_value = True; lb.number_format = fmt; lb.number_format_is_linked = False; lb.font.size = Pt(size)
            if kind == 'line': lb.position = XL_LABEL_POSITION.ABOVE if q is o.series[0] or q.name in ('Packing', 'kWh per 1000 tablets') else XL_LABEL_POSITION.BELOW
            elif kind == 'stack':
                lb.position = XL_LABEL_POSITION.CENTER; lb.font.color.theme_color = INK if colour in (GREY,) else WHITE
            else: lb.position = XL_LABEL_POSITION.OUTSIDE_END
        return g

def words(e, x):
    """What a table cell shows for a figure."""
    return [e.text(x['k'], x['target'], False) if x['target'] != '' else '-', e.text(x['k'], x['actual'], False), e.text(x['k'], x['prev'], False), e.text(x['k'], x['ly'], False)]
def headline(e, p, sec):
    """A conclusion for each section, from the figures only."""
    R = p['rows']; t = lambda k: e.text(k, R[k]['actual']); g = lambda k: R.get(k, {}).get('status')
    pc = lambda k: abs(R[k]['actual'] / R[k]['target'] - 1) * 100
    if sec == 'Production': return f'Output {"met" if g("packed") == 2 else "missed"} the plan' + ('' if g('packed') == 2 else f' by {pc("packed"):.1f}%') + f'; yield was {t("yld")}'
    if sec == 'Quality': n = R['rej']['actual']; return (f'{n:.0f} batch{"" if n == 1 else "es"} rejected' if n else 'No batch was rejected') + f'; {R["dop"]["actual"]:.0f} deviations are open'
    if sec == 'Engineering': return f'OEE was {t("oep")} in compression, {t("oek")} in packing' + ('' if R['pmc']['actual'] == '' else f'; PM on time {t("pmc")}')
    if sec == 'Supply Chain': return ('No supplier delivery arrived' if R['otp']['actual'] == '' else f'{t("otp")} of supplier deliveries came on time') + f'; stock is {t("Win")}'
    if sec == 'Sales': return f'Sales were {t("rev")}' + (f', {pc("rev"):.1f}% {"above" if g("rev") == 2 else "below"} budget' if g('rev') is not None else f', {abs(R["rev"]["actual"] / R["rev"]["ly"] - 1) * 100:.1f}% {"above" if R["rev"]["actual"] >= R["rev"]["ly"] else "below"} last year' if R['rev']['ly'] else '')
    if sec == 'Finance': k = 'Ctr' if p['kind'] == 'weekly' else 'Leb'; b = p['bridge']; return f'{"Contribution" if k == "Ctr" else "EBITDA"} was {t(k)}' + (f', {abs(b["end"] - b["start"]):,.1f} lakh {"above" if b["end"] >= b["start"] else "below"} {b["base"].lower()}' if b else '')
    return f'Absence was {t("abp")}; power use was {t("kpt")} per 1000 tablets'

def build(e, p, path):
    k = Review(e.home); C = charts(e, p); R = p['rows']; wk = p['kind'] == 'weekly'; secs = ['Executive Summary', 'Hits and Misses', 'Performance', 'Risk and Compliance', 'Action Plan']; k.names = secs; k.yearly = p['kind'] == 'yearly'; ctr, lft = PP_ALIGN.CENTER, PP_ALIGN.LEFT; prev, ly = 'Previous', 'Last Year'; index = []
    def note(title, area, sec=None): index.append((area, len(k.p.slides) + 1)); return title
    # cover
    x = k.slide(p['title'], f'{p["label"]}. Synthetic data.'); x.background.fill.solid(); x.background.fill.fore_color.theme_color = DARK; t = x.shapes.title; t.left, t.top, t.width, t.height = I(.9), I(2.6), I(11), I(.95); t.text_frame.paragraphs[0].runs[0].font.color.theme_color = WHITE; t.text_frame.paragraphs[0].runs[0].font.size = Pt(44)
    k.text(.9, 1.95, 11, .5, ('Plant PH01, Tablet Manufacturing', 20, GREY, False), name='Plant'); k.text(.9, 3.65, 11, 1, [(p['label'], 26, WHITE, True), (f'Prepared on {p["made"]:%d %B %Y}', 16, GREY, False)], name='Period')
    x._element.set('showMasterSp', '0'); k.text(.9, 6.75, 6, .3, ('Synthetic data', 12, GREY, False), name='Data status')
    # index is filled at the end
    ix = k.page('', 'Index'); ixs = k.s
    # 1 executive summary
    s1 = p['score']; k.page(secs[0], note(f'{p["count"][0]} of {sum(p["count"])} key figures are on target, {p["count"][2]} missed', 'Executive Summary: Key Figures')); rows = [['Key Figure', 'Unit', 'Target', 'Actual', prev, ly]] + [[z['name'], z['unit']] + words(e, z) for z in s1]
    k.table(.6, 1.6, 12.13, [3.6, 1.3, 1.5, 1.5, 1.5, 1.5], rows, 12, min(.36, 5.2 / len(rows)), align=[lft] + [ctr] * 5, fills={(i, 3): z['status'] for i, z in enumerate(s1, 1) if z['status'] is not None}, name='Key figures')
    if p['done']:
        n = sum(z['status_now'] == 'Closed' for z in p['done']); k.page(secs[0], note(f'{n} of {len(p["done"])} points from the previous review are closed', 'Executive Summary: Action Taken Report')); st = {'Closed': 2, 'Improving': 1, 'Open': 0}
        k.table(.6, 1.6, 12.13, [.5, 2.3, 1.2, 1.2, 2.3, 1.2, 3.1, 2.0], [['#', 'Point from previous review', 'Target', prev, 'Now', 'Status', 'Action', 'Responsible']] + [[i, z['name'], e.text(z['k'], z['target'], False), e.text(z['k'], z['actual'], False), e.text(z['k'], z['now'], False) + ('' if z['t'] == 'set' or R[z['k']]['target'] == '' else f' (target {e.text(z["k"], R[z["k"]]["target"], False)})'), z['status_now'], z['action'] + (f'. {z["remark"]}' if z['remark'] else ''), z['owner']] for i, z in enumerate(p['done'], 1)], 13, .72, align=[ctr, lft, ctr, ctr, ctr, ctr, lft, lft], fills={(i, 5): st[z['status_now']] for i, z in enumerate(p['done'], 1)}, name='Action taken', hh=.45)
    b = p['bridge']; ks = [z for z in ['Lrv', 'Lmt', 'Lgm', 'Lgp', 'Lox', 'Vex', 'Ctr', 'Leb', 'Lep', 'Lei', 'tot'] if z in R]; y = '' if p['kind'] == 'yearly' else ('MTD' if wk else 'YTD'); k.page(secs[0], note(headline(e, p, 'Finance'), 'Executive Summary: Financial Results')); hd = ['INR Lakh', 'Budget', 'Actual', 'Variance', prev, ly] + ([y, y + ' LY'] if y else [])
    rows = [hd] + [[R[z]['name'] + (' (%)' if R[z]['unit'] == '%' and '%' not in R[z]['name'] else '')] + [words(e, R[z])[0], words(e, R[z])[1], (f'{R[z]["actual"] - R[z]["target"]:+.1f} pts' if R[z]['unit'] == '%' else f'{R[z]["actual"] - R[z]["target"]:+,.2f}') if '' not in (R[z]['actual'], R[z]['target']) else '-'] + words(e, R[z])[2:] + ([e.text(z, e.val(z, p['ytd']), False), e.text(z, e.val(z, p['ytdly']), False)] if y else []) for z in ks]
    k.table(.6, 1.7, 12.13, [3.2] + [1.3] * (len(hd) - 1), rows, 14, .44, align=[lft] + [ctr] * (len(hd) - 1), fills={(i, 2): R[z]['status'] for i, z in enumerate(ks, 1) if R[z]['status'] is not None}, name='Financial results')
    if b:
        w = min(b['steps'], key=lambda q: q[1]); g = max(b['steps'], key=lambda q: q[1]); k.page(secs[0], note(f'{w[0]} was the largest drag on {b["what"]}' if w[1] < 0 else f'Every cost and price step helped {b["what"]}', f'Executive Summary: {b["what"][0].upper()}{b["what"][1:]} Bridge')); k.plot(C['bridge'], .5, 1.6, 8.3, 5.1); big = b['steps']
        k.table(9.0, 1.95, 3.73, [2.4, 1.3], [['Change', 'INR Lakh']] + [[n, f'{q:+,.1f}'] for n, q in big] + [['Total change', f'{b["end"] - b["start"]:+,.1f}']], 13, .4, align=[lft, ctr], fills={(i, 1): 2 if q >= 0 else 0 for i, (_, q) in enumerate(big, 1)}, name='Changes')
    # 2 hits and misses
    hi, mi = p['hits'][:5], p['misses'][:5]; k.page(secs[1], note(f'Most urgent point: {mi[0]["name"]}' if mi else 'All judged figures are on target', 'Hits and Misses')); n = max(len(hi), len(mi)); f = lambda z: f'{z["name"]}: {e.text(z["k"], z["actual"])} (target {e.text(z["k"], z["target"])})'
    k.table(.6, 1.6, 12.13, [3.6, 4.7, 3.8], [['Hits', 'Misses', 'Action']] + [[f(hi[i]) if i < len(hi) else '', f'{f(mi[i])}. {mi[i]["cause"]}' if i < len(mi) else '', mi[i]['action'] if i < len(mi) else ''] for i in range(n)], 13, .92, align=[lft] * 3, name='Hits and misses', hh=.42)
    for r in range(1, n + 1): k.s.shapes[-1].table.cell(r, 0).text_frame.paragraphs[0].runs[0].font.bold = False
    # 3 performance
    for sec, ls in p['sections']:
        key = {'Production': 'production', 'Quality': 'quality', 'Engineering': 'engineering', 'Supply Chain': 'supply', 'Sales': 'sales', 'Finance': 'finance', 'People & Energy': 'people'}[sec]; k.page(secs[2], note(headline(e, p, sec) if sec != 'Finance' else f'Gross margin was {e.text("Lgp", R["Lgp"]["actual"])} of sales', f'Performance: {sec}')); k.plot(C[key], .5, 1.6, 6.3, 5.1)
        zs = [R[z[0]] for z in ls][:11]; h = min(.42, 5.0 / (len(zs) + 1)); k.table(7.0, 1.65, 5.73, [2.75, 1.05, 1.05, 1.05, 1.05], [[f'{sec}', 'Target', 'Actual', prev, ly]] + [[z['name'] + ('' if z['unit'] in ('Nos', 'INR Lakh') or z['unit'] in z['name'] else f', {z["unit"]}')] + words(e, z) for z in zs], 11, h, align=[lft] + [ctr] * 4, fills={(i, 2): z['status'] for i, z in enumerate(zs, 1) if z['status'] is not None}, name=f'{sec} figures')
    # 4 risk and compliance
    rk = risks(e, p); k.page(secs[3], note(f'{sum(z[3] == 0 for z in rk)} of {len(rk)} compliance indicators are outside the limit', 'Risk and Compliance')); k.table(.6, 1.6, 12.13, [3.4, 1.2, 1.2, 6.3], [['Indicator', 'Limit', 'Now', 'Main reason']] + [[a, l, n, c] for a, l, n, _, c in rk], 13, .57, align=[lft, ctr, ctr, lft], fills={(i, 2): z[3] for i, z in enumerate(rk, 1)}, name='Risk and compliance', hh=.42)
    # 5 action plan
    pl = p['plan']; k.page(secs[4], note(f'{len(pl)} actions to agree in this meeting' if pl else 'No action is needed', 'Action Plan')); k.table(.6, 1.6, 12.13, [.45, 2.3, 4.4, 4.0, 2.1, 1.2], [['#', 'Point', 'Action', 'Cause', 'Responsible', 'Due']] + [[i, z['name'], z['action'], z['cause'], z['owner'], f'{z["due"]:%d %b %y}'] for i, z in enumerate(pl, 1)], 12, min(.62, 4.9 / max(1, len(pl))), align=[ctr, lft, lft, lft, lft, ctr], name='Action plan', hh=.4)
    k.s = ixs; k.table(.6, 1.6, 12.13, [.8, 9.5, 1.2], [['#', 'Area', 'Page']] + [[i, a, n] for i, (a, n) in enumerate(index, 1)], 14, min(.4, 5.1 / (len(index) + 1)), align=[ctr, lft, ctr], name='Index')
    k.p.core_properties.title = f'{p["title"]}, {p["label"]}'; k.p.core_properties.subject = 'Synthetic data'; k.p.save(str(path)); return len(k.p.slides)
def risks(e, p):
    """Compliance indicators with limit, value, status, reason."""
    out = []
    for k in ('d1', 'dop', 'cop', 'rejp', 'evp', 'pmc', 'otp', 'ovd'):
        z = p['rows'].get(k)
        if z and z['actual'] != '': out.append((z['name'], e.text(k, z['target'], False), e.text(k, z['actual'], False), z['status'], e.why(k, p['r'])['cause'] if z['status'] != 2 else 'Within the limit'))
    return out
