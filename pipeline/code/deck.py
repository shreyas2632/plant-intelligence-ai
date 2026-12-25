#!/usr/bin/env python3
"""The slides of the daily summary. summary.py gives the facts; this file only draws them. All charts are real PowerPoint charts.

Look: settings/summary_template.pptx (colours, fonts, title place). Change it in PowerPoint (View > Slide Master) and every new deck follows.
  python3 code/deck.py template     make that file new, in the first look
"""
import re, sys
from pathlib import Path
HERE = Path(__file__).resolve().parent
try: import pptx
except ImportError: sys.path.insert(0, str(HERE / 'vendor' / 'python_pptx')); import pptx
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION, XL_TICK_LABEL_POSITION, XL_TICK_MARK
from pptx.enum.dml import MSO_THEME_COLOR as T
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.util import Inches as I, Pt
import mis as M
from mis import PRODUCT, month_end
BLUE, GREY, RED, AMBER, GREEN, DARK, INK, SOFT, WHITE = T.ACCENT_1, T.ACCENT_2, T.ACCENT_3, T.ACCENT_4, T.ACCENT_5, T.TEXT_2, T.TEXT_1, T.BACKGROUND_2, T.BACKGROUND_1
THEME = dict(dk1='1B2430', lt1='FFFFFF', dk2='1F3864', lt2='EEF2F9', accent1='2F5597', accent2='A9B4C6', accent3='B3261E', accent4='9A5B00', accent5='2E7D32', accent6='5B6B86', hlink='2F5597', folHlink='5B6B86')
LEVEL = [GREEN, AMBER, RED]; WORD = ['Fine', 'Watch', 'Act today']

def template(path):
    p = Presentation(); p.slide_width, p.slide_height = I(13.333), I(7.5); keep = next(l for l in p.slide_layouts if l.name == 'Title Only')
    for l in [l for l in p.slide_layouts if l is not keep]: p.slide_layouts.remove(l)
    master = p.slide_master; part = next(r.target_part for r in master.part.rels.values() if r.reltype.endswith('/theme')); x = part.blob.decode('utf-8')
    for k, v in THEME.items(): x = re.sub(rf'<a:{k}>.*?</a:{k}>', f'<a:{k}><a:srgbClr val="{v}"/></a:{k}>', x, flags=re.S)
    part._blob = re.sub(r'(<a:theme [^>]*name=")[^"]*', r'\1Plant Daily Summary', x).encode('utf-8')
    for sh in [s for s in list(master.placeholders) + list(keep.placeholders) if s.placeholder_format.type not in (1, 2)]: sh._element.getparent().remove(sh._element)       # date, footer and number boxes; the layout gets its own below
    for sh in list(master.placeholders) + list(keep.placeholders):
        if sh.placeholder_format.type == 1: sh.left, sh.top, sh.width, sh.height = I(.6), I(.45), I(12.13), I(1.05); sh.text_frame.vertical_anchor = MSO_ANCHOR.TOP; b = sh.text_frame._txBody.bodyPr; [b.set(k, '0') for k in ('lIns', 'tIns', 'rIns', 'bIns')]
        else: sh.left, sh.top, sh.width, sh.height = I(.6), I(1.75), I(12.13), I(4.9)
    q = master._element.find(qn('p:txStyles')).find(qn('p:titleStyle')).find(qn('a:lvl1pPr')); q.set('algn', 'l'); d = q.find(qn('a:defRPr')); d.set('sz', '3000'); d.set('b', '1'); f = d.find(qn('a:solidFill')); f.clear(); f.append(parse_xml('<a:schemeClr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" val="tx2"/>'))
    ns = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'; box = lambda i, n, x, w, al, body: parse_xml(f'<p:sp {ns}><p:nvSpPr><p:cNvPr id="{i}" name="{n}"/><p:cNvSpPr txBox="1"/><p:nvPr userDrawn="1"/></p:nvSpPr><p:spPr><a:xfrm><a:off x="{I(x)}" y="{I(6.98)}"/><a:ext cx="{I(w)}" cy="{I(.3)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr"/><a:p><a:pPr algn="{al}"/>{body}</a:p></p:txBody></p:sp>')
    rp = '<a:rPr lang="en-GB" sz="1000"><a:solidFill><a:schemeClr val="accent6"/></a:solidFill></a:rPr>'; tree = keep._element.cSld.spTree
    tree.append(box(20, 'Footer', .6, 8, 'l', f'<a:r>{rp}<a:t>Plant PH01. Synthetic data.</a:t></a:r>')); tree.append(box(21, 'Slide number', 11.73, 1, 'r', f'<a:fld id="{{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}}" type="slidenum">{rp}<a:t>1</a:t></a:fld>'))
    p.core_properties.title = 'Plant Daily Summary'; p.core_properties.author = 'Plant pipeline'; p.save(str(path))

class Deck:
    def __init__(s, home):
        t = Path(home) / 'settings' / 'summary_template.pptx'
        if not t.exists(): t.parent.mkdir(exist_ok=True); template(t)
        s.p = Presentation(str(t)); s.layout = s.p.slide_layouts[0]
    def slide(s, title, notes): x = s.s = s.p.slides.add_slide(s.layout); x.shapes.title.text = title; x.notes_slide.notes_text_frame.text = notes; return x
    def text(s, x, y, w, h, lines, anchor=MSO_ANCHOR.TOP, name='Text'):
        """lines: (text, size, colour, bold) or a list of them; one paragraph each."""
        b = s.s.shapes.add_textbox(I(x), I(y), I(w), I(h)); b.name = name; s.fill_text(b.text_frame, lines, anchor); return b
    def fill_text(s, f, lines, anchor=MSO_ANCHOR.TOP, align=PP_ALIGN.LEFT, gap=4):
        f.word_wrap = True; f.vertical_anchor = anchor; f.margin_left = f.margin_right = f.margin_top = f.margin_bottom = 0
        for i, (t, size, colour, bold) in enumerate(lines if isinstance(lines, list) else [lines]):
            q = f.paragraphs[0] if i == 0 else f.add_paragraph(); q.alignment = align; q.space_before = Pt(gap if i else 0); r = q.add_run(); r.text = t; r.font.size = Pt(size); r.font.bold = bold; r.font.color.theme_color = colour
    def flat(s, c): c._element.remove(c._element.find(qn('p:style')))                                      # no shadow, no effects
    def card(s, x, y, w, h, colour=SOFT, name='Card'): c = s.s.shapes.add_shape(MSO_SHAPE.RECTANGLE, I(x), I(y), I(w), I(h)); c.name = name; c.fill.solid(); c.fill.fore_color.theme_color = colour; c.line.fill.background(); s.flat(c); return c
    def badge(s, x, y, t, colour, d=.46): c = s.s.shapes.add_shape(MSO_SHAPE.OVAL, I(x), I(y), I(d), I(d)); c.name = f'Number {t}'; c.fill.solid(); c.fill.fore_color.theme_color = colour; c.line.fill.background(); s.flat(c); s.fill_text(c.text_frame, (str(t), 16, WHITE, True), MSO_ANCHOR.MIDDLE, PP_ALIGN.CENTER); c.text_frame.word_wrap = False
    def tile(s, x, y, w, h, label, value, unit, bad): s.card(x, y, w, h, name=f'Tile {label}'); s.text(x + .22, y + .18, w - .4, h - .3, [(label, 13, T.ACCENT_6, False), (value, 28, LEVEL[bad] if bad else DARK, True), (unit, 12, T.ACCENT_6, False)], name=label)
    def side(s, facts, y=1.75, h=1.5):
        """Facts next to a chart."""
        for x in facts[:3]: s.card(8.75, y, 3.98, h, name=f'Card {x["area"]}'); s.text(8.97, y + .16, 3.56, h - .25, [(f'{x["area"]}: {WORD[x["bad"]]}', 13, LEVEL[x['bad']], True), (x['text'], 14, INK, False)], name=x['area']); y += h + .2
    def chart(s, title, cats, series, colours, fmt, bar=False, y=1.75, h=4.95, marks=None):
        s.text(.6, y, 7.8, .35, (title, 14, T.ACCENT_6, True), name='Chart title'); d = CategoryChartData(number_format=fmt); d.categories = cats
        for n, v in series: d.add_series(n, v)
        g = s.s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED if bar else XL_CHART_TYPE.COLUMN_CLUSTERED, I(.5), I(y + .4), I(7.95), I(h - .4), d); g.name = title; g._element.nvGraphicFramePr.cNvPr.set('descr', f'{title}. ' + '; '.join(f'{n}: ' + ', '.join(f'{c} {v:,.1f}' for c, v in zip(cats, q) if v is not None) for n, q in series)); c = g.chart; c.has_title = False; c.font.size = Pt(12); c.font.color.theme_color = INK; c.has_legend = len(series) > 1
        if c.has_legend: c.legend.position = XL_LEGEND_POSITION.TOP; c.legend.include_in_layout = False
        v, k = c.value_axis, c.category_axis; v.visible = False; v.has_major_gridlines = False; v.minimum_scale = 0; k.major_tick_mark = XL_TICK_MARK.NONE; k.tick_label_position = XL_TICK_LABEL_POSITION.LOW; k.format.line.color.theme_color = GREY; k.has_major_gridlines = False
        if bar: k.reverse_order = True
        o = c.plots[0]; o.gap_width = 60; o.overlap = -5; o.has_data_labels = True; o.data_labels.number_format = fmt; o.data_labels.number_format_is_linked = False; o.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END; o.data_labels.font.size = Pt(12)
        for q, colour in zip(o.series, colours): q.format.fill.solid(); q.format.fill.fore_color.theme_color = colour; q.invert_if_negative = False
        for i, colour in (marks or {}).items(): z = o.series[0].points[i].format.fill; z.solid(); z.fore_color.theme_color = colour

def build(s, facts, words, path):
    """s: the Summary, with s.m holding every daily figure."""
    k, m, d = Deck(s.home), s.m, s.day; a = d.replace(day=1); part = d.day / month_end(d).day; f = {x['id']: x for x in facts}; v = lambda i, x=d, y=d: m.value(i, x, y) or 0; mtd = lambda i: v(i, a, d); one = lambda n: f'{n:,.1f}'
    from summary import urgent; top = sorted(facts, key=urgent); say = lambda *ids: [f[i] for i in ids if i in f]; notes = lambda *ids: '\n'.join(x['text'] for x in say(*ids)) or 'No remarks.'; when = f'{d:%d %b %Y}'
    # 1 the day on one slide
    k.slide(words['headline'], '\n'.join(words['story']) + f'\n\nFigures: Python. Words: {words["by"]}.'); k.text(.6, 1.5, 12, .35, (f'Daily summary, {when}', 16, T.ACCENT_6, False), name='Date'); y = 2.15
    for i, x in enumerate(top[:3], 1): k.card(.6, y, 7.1, 1.42, name=f'Card {i}'); k.badge(.82, y + .2, i, LEVEL[x['bad']]); k.text(1.5, y + .18, 6, 1.12, [(x['do'] or f'{x["area"]}: {WORD[x["bad"]].lower()}', 16, DARK, True), (x['text'] if len(x['text']) < 150 else x['text'].split('. ')[0] + '.', 14, INK, False)], name=f'Point {i}'); y += 1.6
    rev, bud = mtd('rev'), sum(v(f'Br{p}', a, d) for p, _ in PRODUCT); tiles = [('Tablets packed', one(v('packed')), 'lakh on the day', 0), ('Plan achieved', one(mtd('ach')) + '%', 'this month', f['output']['bad']), ('Sales', one(rev), f'lakh, {rev / bud / part * 100:.0f}% of budget to date' if bud else 'lakh this month', f['sales']['bad']), ('Batches rejected', f'{mtd("rej"):,.0f}', 'this month', f['quality']['bad']), ('Breakdowns', one(v('brh') + v('but')), 'hours on the day', f['breakdown']['bad']), ('Supplier dues', one(v('due')), f'lakh, {one(v("ovd"))} overdue', f['payables']['bad'])]
    for i, t in enumerate(tiles): k.tile(8.0 + (i % 2) * 2.47, 2.15 + (i // 2) * 1.6, 2.27, 1.42, *t)
    # 2 production
    days = [d - M.dt.timedelta(13 - i) for i in range(14)]; ach = mtd('ach'); k.slide(f'Output is {"on" if ach >= 95 else "behind"} plan: {one(ach)}% achieved this month' if mtd('plan') else f'{one(v("packed"))} lakh tablets were packed', notes('output', 'quality', 'breakdown'))
    k.chart('Tablets packed per day, lakh', [f'{x:%d %b}' for x in days], [('Tablets packed, lakh', [round(v('packed', x, x), 2) for x in days])], [GREY], '0.0;;', marks={13: BLUE}); k.side(say('output', 'quality', 'breakdown'))
    # 3 sales
    gap = rev - bud * part
    if bud: k.slide(f'Sales are {one(abs(gap))} lakh {"ahead of" if gap >= 0 else "behind"} budget to date', notes('sales')); k.chart('Sales this month against budget to date, INR lakh', [n for _, n in PRODUCT], [('Sales', [round(mtd(f'r{p}'), 2) for p, _ in PRODUCT]), ('Budget to date', [round(v(f'Br{p}', a, d) * part, 2) for p, _ in PRODUCT])], [BLUE, GREY], '#,##0.0', bar=True); left = month_end(d).day - d.day; w = [('Run rate', one(rev / d.day), 'lakh a day so far', f['sales']['bad']), ('Needed', one(max(0, bud - rev) / left) if left else '0', f'lakh a day for {left} days', 0)]; [k.tile(8.75 + i * 2.09, 1.75, 1.89, 1.42, *t) for i, t in enumerate(w)]; k.card(8.75, 3.37, 3.98, 2.35, name='Card Sales'); k.text(8.97, 3.53, 3.56, 2.1, [(f'Sales: {WORD[f["sales"]["bad"]]}', 13, LEVEL[f['sales']['bad']], True), (f['sales']['text'], 14, INK, False)], name='Sales')
    else: k.slide(f'Sales stand at {one(rev)} lakh this month', notes('sales')); k.chart('Sales this month, INR lakh', [n for _, n in PRODUCT], [('Sales', [round(mtd(f'r{p}'), 2) for p, _ in PRODUCT])], [BLUE], '#,##0.0', bar=True); k.side(say('sales'), h=2.0)
    # 4 cost and dues
    import finance as F
    act = [round(mtd(q), 2) for q in F.PLANT]; plan = [round(v(f'Y{q}', a, d) * part, 2) for q in F.PLANT]; names = [F.HEADS[q] for q in F.PLANT]; gap = sum(act) - sum(plan)
    if all(plan): k.slide(f'Variable cost is {one(abs(gap))} lakh {"over" if gap > 0 else "under"} budget to date', notes('cost', 'payables')); k.chart('Cost this month against budget to date, INR lakh', names, [('Cost', act), ('Budget to date', plan)], [BLUE, GREY], '#,##0.0', bar=True)
    else: k.slide(f'Variable cost stands at {one(sum(act))} lakh this month', notes('payables')); k.chart('Cost this month, INR lakh', names, [('Cost', act)], [BLUE], '#,##0.0', bar=True)
    k.side(say('cost', 'payables'), h=1.75)
    # 5 what may go wrong, only with forecasts of the same day
    q = sorted(s.today.get('machines', []), key=lambda x: -x['risk_7d'])[:6]
    if q: hot = [x for x in q if x['risk_7d'] >= 40 and x['risk_7d'] >= x['usual_7d'] * 1.2]; k.slide((f'{hot[0]["machine"]} is the machine to look at first' if len(hot) == 1 else f'{len(hot)} machines are well above their usual breakdown risk') if hot else 'No machine is well above its usual breakdown risk', notes('machine', 'batch', 'stock')); k.chart('Chance of a wear breakdown in the next 7 days, %', [x['machine'] for x in q], [('Now', [round(x['risk_7d'], 1) for x in q]), ('Usual', [round(x['usual_7d'], 1) for x in q])], [BLUE, GREY], '0', bar=True); k.side(say('machine', 'batch', 'stock') or [dict(area='Forecast', text='No batch or material needs attention.', bad=0)])
    # 6 actions
    todo = [x for x in top if x['do']][:6]; n = len(todo); k.slide(' and '.join(f'{q} action{"" if q == 1 else "s"} {w}' for q, w in ((sum(x['bad'] == 2 for x in todo), 'today'), (sum(x['bad'] < 2 for x in todo), 'this week')) if q) if n else 'No action is needed today', '\n'.join(x['do'] for x in todo) or 'Nothing urgent.')
    if n:
        g = k.s.shapes.add_table(n + 1, 4, I(.6), I(1.6), I(12.13), I(.45 + n * .76)); g.name = 'Actions'; t = g.table; t.horz_banding = False; g._element.graphic.graphicData.tbl.tblPr.find(qn('a:tableStyleId')).text = '{2D5ABB26-0587-4C30-8999-92F81FD0307C}'
        for c, w in enumerate((.6, 4.6, 5.53, 1.4)): t.columns[c].width = I(w)
        for r, row in enumerate([('#', 'What to do', 'Why', 'When')] + [(str(i), x['do'], x['text'].split('. ')[0].rstrip('.') + '.', 'Today' if x['bad'] == 2 else 'This week') for i, x in enumerate(todo, 1)]):
            t.rows[r].height = I(.45 if r == 0 else .76)
            for c, text in enumerate(row): z = t.cell(r, c); z.fill.solid(); z.fill.fore_color.theme_color = DARK if r == 0 else SOFT if r % 2 == 0 else WHITE; z.vertical_anchor = MSO_ANCHOR.MIDDLE; z.margin_left = z.margin_right = I(.12); q = z.text_frame.paragraphs[0].add_run(); q.text = text; q.font.size = Pt(14); q.font.bold = r == 0 or c in (1, 3); q.font.color.theme_color = WHITE if r == 0 else LEVEL[todo[r - 1]['bad']] if c == 3 else DARK if c == 1 else INK
    else: k.text(.6, 1.8, 11, .6, ('Every figure is within its normal range.', 18, INK, False))
    k.p.core_properties.subject = f'Synthetic data, {when}'; k.p.save(str(path)); return len(k.p.slides)
if __name__ == '__main__':
    if sys.argv[1:] == ['template']: template(HERE.parent / 'settings' / 'summary_template.pptx'); print('settings/summary_template.pptx is new')
    else: print(__doc__)
