"""The Word report of a review pack, laid out like a pharmaceutical management review report. Same figures and charts as the Excel and the slides."""
import re, sys, datetime as dt
from pathlib import Path
HERE = Path(__file__).resolve().parent
import review_slides as S, finance as F, mis as M
from pptx import Presentation
try: import docx
except ImportError: sys.path.insert(0, str(HERE / 'vendor' / 'python_docx')); import docx
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ROW_HEIGHT_RULE, WD_CELL_VERTICAL_ALIGNMENT as VA
from docx.enum.text import WD_ALIGN_PARAGRAPH as AL
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls
from docx.shared import Cm, Pt, RGBColor, Emu
from mis import PRODUCT, CUSTOMER, FIRST
NAVY, BLUE, PALE, SOFT, INK, GREY = '1F3864', '2F5597', 'D9E2F3', 'F3F6FB', '1B2430', '5B6B86'; W = 17.0
DEF = dict(packed='Tablets packed into finished packs', ach='Tablets packed divided by the production plan', yld='Good tablets divided by the theoretical tablets of decided batches', rj5='Rejected tablets divided by all tablets of compression', rj6='Rejected tablets divided by all tablets of coating', rj7='Rejected tablets divided by all tablets of packing', rejp='Rejected batches divided by all batches decided by QA', rft='Batches released without rework divided by batches decided', tat='Days from the end of packing to the QA decision', d1='Deviations raised with severity critical', dop='Deviations not closed at the end of the period', cop='CAPA not completed at the end of the period', evp='Room readings outside the limit divided by all room readings', oep='Availability x performance x quality of the tablet presses', oek='Availability x performance x quality of the packing lines', mttr='Breakdown hours divided by the number of breakdowns', mtbf='Running hours divided by the number of breakdowns', pmc='Preventive jobs done on time divided by jobs due', otp='Deliveries on or before the promised date divided by all deliveries', ppv='Purchase value over the value at standard price', Wid='Total inventory divided by material cost per day', ovd='Supplier invoices past their payment terms', Leb='Gross margin less operating expenses, before depreciation', Ctr='Gross margin less power, fuel and repairs', Lgp='Net sales less material cost, divided by net sales', abp='Man-days absent divided by man-days planned', kpt='Electricity used for every 1000 tablets packed', rev='Value of goods dispatched at selling price', tot='Material, operating and depreciation cost')
ABBR = [('API', 'Active Pharmaceutical Ingredient'), ('AV', 'Acceptance Value'), ('CAPA', 'Corrective and Preventive Action'), ('EBIT', 'Earnings before Interest and Tax'), ('EBITDA', 'Earnings before Interest, Tax, Depreciation and Amortisation'), ('FY', 'Financial Year, April to March'), ('GRN', 'Goods Receipt Note'), ('INR', 'Indian Rupee'), ('kWh', 'Kilowatt-hour'), ('Lakh', '100,000'), ('MTBF', 'Mean Time between Failures'), ('MTTR', 'Mean Time to Repair'), ('OEE', 'Overall Equipment Effectiveness'), ('OOS', 'Out of Specification'), ('PM', 'Preventive Maintenance'), ('PO', 'Purchase Order'), ('QA', 'Quality Assurance'), ('QC', 'Quality Control'), ('UOM', 'Unit of Measure')]
TOPICS = [('Customer complaints and returns', 'Head - Quality'), ('Product recalls and field alerts', 'Head - Quality'), ('Internal audits and self-inspection', 'Head - Quality'), ('Regulatory and customer inspections', 'Head - Quality'), ('Change control', 'Head - Quality'), ('Stability programme', 'Head - Quality'), ('Supplier audits and approval', 'Head - Quality'), ('Training compliance', 'Head - HR & Utilities')]; ALSO = [('Safety incidents and near misses', 'Head - HR & Utilities'), ('Environment, waste and effluent', 'Head - HR & Utilities')]      # asked for only when the plant has no such files
CARE = [('Yin', -1), ('Ylt', -1), ('Yfr', -1), ('Ynm', 0), ('Yuc', 0), ('Yod', -1), ('Ypl', -1), ('Yrs', 1), ('Ygt', -1), ('Ygp', -1), ('Ywp', 1), ('Yex', -1), ('Ywh', -1), ('Yrp', 1), ('Yso', -1), ('Ycl', -1)]

class Report:
    def __init__(s, e, p):
        s.e, s.p = e, p; s.d = docx.Document(); s.no = [0, 0]; s.toc = []; s.nt = s.nf = 0; s.nc = 0; s.id = 100; s.pr = S.Review(e.home); s.C = S.charts(e, p); s.code = f'MRM-PH01-{p["kind"][0].upper()}-{e.slug(p["kind"], p["r"]).replace("_", "-")}'; s.styles(); s.frame(s.d.sections[0])
    # ------------------------------------------------------------ style
    def styles(s):
        d = s.d; q = d.styles['Normal']; q.font.name = 'Calibri'; q.font.size = Pt(11); q.font.color.rgb = RGBColor.from_string(INK); q.element.rPr.rFonts.set(qn('w:eastAsia'), 'Calibri'); q.paragraph_format.space_after = Pt(6); q.paragraph_format.line_spacing = 1.08
        num = d.part.numbering_part.element; ab = parse_xml(f'<w:abstractNum {nsdecls("w")} w:abstractNumId="90"><w:multiLevelType w:val="multilevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Heading1"/><w:lvlText w:val="%1"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="567" w:hanging="567"/></w:pPr></w:lvl><w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Heading2"/><w:lvlText w:val="%1.%2"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="567" w:hanging="567"/></w:pPr></w:lvl></w:abstractNum>'); num.insert(0, ab); num.append(parse_xml(f'<w:num {nsdecls("w")} w:numId="90"><w:abstractNumId w:val="90"/></w:num>'))
        for i, (n, size, col, a, b) in enumerate((('Heading 1', 16, NAVY, 18, 6), ('Heading 2', 13, BLUE, 12, 4))):
            h = d.styles[n]; h.font.name = 'Calibri'; h.font.size = Pt(size); h.font.bold = True; h.font.color.rgb = RGBColor.from_string(col); f = h.element.rPr.rFonts; [f.attrib.pop(k, None) for k in list(f.attrib) if 'Theme' in k]; f.set(qn('w:ascii'), 'Calibri'); f.set(qn('w:hAnsi'), 'Calibri'); h.paragraph_format.space_before = Pt(a); h.paragraph_format.space_after = Pt(b); h.paragraph_format.keep_with_next = True; z = h.element.get_or_add_pPr().get_or_add_numPr(); z.get_or_add_ilvl().val = i; z.get_or_add_numId().val = 90
        for n in ('Title', 'Caption', 'List Bullet'): h = d.styles[n]; h.font.name = 'Calibri'; h.font.color.rgb = RGBColor.from_string({'Title': NAVY, 'Caption': GREY}.get(n, INK))
        c = d.styles['Caption']; c.font.size = Pt(9.5); c.font.bold = True; c.paragraph_format.space_before = Pt(8); c.paragraph_format.space_after = Pt(3); d.styles['List Bullet'].paragraph_format.space_after = Pt(3); d.settings.element.find(qn('w:zoom')).set(qn('w:percent'), '100')
        for r in d.part.rels.values():
            if r.reltype.endswith('/theme'): r.target_part._blob = re.sub(rb'(<a:latin typeface=")[^"]*', rb'\1Calibri', r.target_part.blob)
        k = d.core_properties; k.title = f'{s.p["title"]} Report, {s.p["label"]}'; k.subject = 'Synthetic data, plant PH01'; k.author = 'Plant pipeline'; k.comments = ''
    def frame(s, x):
        x.page_width, x.page_height = Cm(21), Cm(29.7); x.left_margin = x.right_margin = Cm(2); x.top_margin, x.bottom_margin = Cm(2.9), Cm(2); x.header_distance = x.footer_distance = Cm(.9); s.band(x, W)
    def band(s, x, w):
        x.header.is_linked_to_previous = x.footer.is_linked_to_previous = False; h = x.header; [q._element.getparent().remove(q._element) for q in list(h.tables)]; t = h.add_table(2, 3, Cm(w)); s.grid(t, [w * .3, w * .42, w * .28], BLUE); v = [['Plant PH01\nTablet Manufacturing', f'{s.p["title"]} Report', f'Document No.\n{s.code}'], [f'Version: 1.0 (Draft)', f'Period: {s.p["label"]}', None]]
        for r in range(2):
            for c in range(3):
                z = t.cell(r, c); q = z.paragraphs[0]; q.alignment = AL.CENTER; q.paragraph_format.space_after = Pt(0); z.vertical_alignment = VA.CENTER
                if v[r][c]: u = q.add_run(v[r][c]); u.font.size = Pt(12 if (r, c) == (0, 1) else 9); u.bold = r == 0; u.font.color.rgb = RGBColor.from_string(NAVY)
                else: s.run(q, 'Page ', 9); s.field(q, 'PAGE', '1', 9); s.run(q, ' of ', 9); s.field(q, 'NUMPAGES', '1', 9)
        q = h.paragraphs[0]; h._element.append(q._element) if q._element is not h._element[-1] else None; q.paragraph_format.space_after = Pt(0); f = x.footer.paragraphs[0]; [f._element.remove(z) for z in list(f._element) if z.tag != qn('w:pPr')]; f.alignment = AL.CENTER; s.run(f, 'Synthetic data. Learning project, not a controlled GMP record.', 9, GREY)
    def run(s, q, t, size=None, col=None, bold=None):
        u = q.add_run(t); u.bold = bold
        if size: u.font.size = Pt(size)
        if col: u.font.color.rgb = RGBColor.from_string(col)
        return u
    def field(s, q, code, shown, size=None):
        for t in ('begin', None, 'separate', 'x', 'end'):
            u = s.run(q, '', size)
            if t is None: z = OxmlElement('w:instrText'); z.set(qn('xml:space'), 'preserve'); z.text = f' {code} '; u._r.append(z)
            elif t == 'x': u.text = shown
            else: z = OxmlElement('w:fldChar'); z.set(qn('w:fldCharType'), t); u._r.append(z)
    # ------------------------------------------------------------ blocks
    def put(s, parent, before, new):
        """Add an element where the file format wants it."""
        for z in parent:
            if z.tag in [qn('w:' + b) for b in before]: z.addprevious(new); return
        parent.append(new)
    def h(s, text, level=1):
        s.no[0] += level == 1; s.no[1] = 0 if level == 1 else s.no[1] + 1; n = f'{s.no[0]}' if level == 1 else f'{s.no[0]}.{s.no[1]}'; q = s.d.add_heading(text, level); s.id += 1; b = f'_Toc{s.id:08d}'; st = OxmlElement('w:bookmarkStart'); st.set(qn('w:id'), str(s.id)); st.set(qn('w:name'), b); en = OxmlElement('w:bookmarkEnd'); en.set(qn('w:id'), str(s.id)); q._p.insert(1, st); q._p.append(en); s.toc.append((level, n, text, b)); return q
    def para(s, t, **k): last = s.d.paragraphs[-1].style.name if s.d.paragraphs else ''; q = s.d.add_paragraph(); q.paragraph_format.keep_with_next = last.startswith('Heading') or None; s.run(q, t, **k); return q
    def bullet(s, head, t): q = s.d.add_paragraph(style='List Bullet'); s.run(q, head, bold=True); s.run(q, t)
    def caption(s, kind, text): s.nt += kind == 'Table'; s.nf += kind == 'Figure'; q = s.d.add_paragraph(style='Caption'); s.run(q, f'{kind} '); s.field(q, f'SEQ {kind} \\* ARABIC', str(s.nt if kind == 'Table' else s.nf)); s.run(q, f': {text}'); q.paragraph_format.keep_with_next = True
    def grid(s, t, widths, col='A6B1C2'):
        t.alignment = WD_TABLE_ALIGNMENT.CENTER; t.autofit = False; pr = t._tbl.tblPr; s.put(pr, ('shd', 'tblLayout', 'tblCellMar', 'tblLook'), parse_xml(f'<w:tblBorders {nsdecls("w")}>' + ''.join(f'<w:{b} w:val="single" w:sz="4" w:space="0" w:color="{col}"/>' for b in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV')) + '</w:tblBorders>'))
        for g, w in zip(t._tbl.tblGrid.findall(qn('w:gridCol')), widths): g.set(qn('w:w'), str(int(w * 567)))
        for r in t.rows:
            for c, w in zip(r.cells, widths): c.width = Cm(w)
    def shade(s, c, col): p = c._tc.get_or_add_tcPr(); [p.remove(z) for z in p.findall(qn('w:shd'))]; s.put(p, ('noWrap', 'tcMar', 'textDirection', 'tcFitText', 'vAlign', 'hideMark'), parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{col}"/>'))
    def table(s, cap, head, rows, widths, align=None, fills=None, size=9.5, height=None, total=None):
        """head: heading texts or None. fills: {(row, column): status}. An empty list gives one line that says so."""
        if head and 'Previous' in head and 'Last Year' in head and s.p['kind'] == 'yearly':            # for a year both are the same period
            j = head.index('Previous'); cut = lambda q: q[:j] + q[j + 1:]; head = cut(head); rows = [cut(list(q)) for q in rows]; widths = cut(list(widths)); align = cut(align) if align else None; fills = {(r, c - (c > j)): v for (r, c), v in (fills or {}).items()}
        if cap: s.caption('Table', cap)
        if not rows: rows = [['None in this period'] + [''] * (len(widths) - 1)]
        k = (total or W) / sum(widths); widths = [w * k for w in widths]; t = s.d.add_table(len(rows) + bool(head), len(widths)); s.grid(t, widths); rows = ([head] if head else []) + rows
        for r, row in enumerate(rows):
            tr = t.rows[r]; pr = tr._tr.get_or_add_trPr(); pr.append(OxmlElement('w:cantSplit'))
            if head and r == 0: pr.append(OxmlElement('w:tblHeader'))
            if height and (r or not head): tr.height = Cm(height); tr.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
            for c, v in enumerate(row):
                z = tr.cells[c]; z.vertical_alignment = VA.CENTER; q = z.paragraphs[0]; q.paragraph_format.space_after = Pt(1); q.paragraph_format.space_before = Pt(1); q.paragraph_format.line_spacing = 1.0; top = head and r == 0; st = (fills or {}).get((r - bool(head), c)); q.alignment = AL.CENTER if (top and c) or (align and align[c] == 'c') else AL.LEFT
                if len(rows) < 24 and r < len(rows) - 1: q.paragraph_format.keep_with_next = True
                u = s.run(q, str(v), size, 'FFFFFF' if top else S.RAGC[st][1] if st is not None else INK, bool(top or st is not None or (not head and c % 2 == 0)))
                if top: s.shade(z, BLUE)
                elif st is not None: s.shade(z, S.RAGC[st][0])
                elif not head and c % 2 == 0: s.shade(z, PALE)
                elif head and r % 2 == 0: s.shade(z, SOFT)
        if rows[-1][0] == 'None in this period' and len(widths) > 1: z = t.rows[-1].cells[0].merge(t.rows[-1].cells[-1]); [q._p.getparent().remove(q._p) for q in z.paragraphs[1:]]
        q = s.d.add_paragraph(); q.paragraph_format.space_after = Pt(4); q.paragraph_format.line_spacing = .6; return t
    def chart(s, key, w=16.5, h=7.6):
        """The same native chart as on the slides, copied into this document with its data."""
        c = s.C.get(key)
        if not c: return
        s.pr.slide('x', 'x'); g = s.pr.plot(c, 0, 0, w / 2.54, h / 2.54, False, 9); cp = g.chart.part; x = cp.blob.decode('utf-8'); T = {**S.THEME, 'tx1': S.THEME['dk1'], 'bg1': 'FFFFFF', 'tx2': S.THEME['dk2'], 'bg2': S.THEME['lt2']}; x = re.sub(r'<a:schemeClr val="(\w+)"\s*/>', lambda m: f'<a:srgbClr val="{T[m[1]]}"/>', x); x = re.sub(r'<a:schemeClr val="(\w+)"\s*></a:schemeClr>', lambda m: f'<a:srgbClr val="{T[m[1]]}"/>', x); x = re.sub(r'(<c:(?:axId|crossAx) val=")-', r'\1', x); s.nc += 1; pk = s.d.part.package
        part = Part(PackURI(f'/word/charts/chart{s.nc}.xml'), 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml', b'', pk); xl = Part(PackURI(f'/word/embeddings/chart_data{s.nc}.xlsx'), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', cp.chart_workbook.xlsx_part.blob, pk); rid = part.relate_to(xl, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/package'); x = re.sub(r'(<c:externalData [^>]*r:id=")[^"]*', rf'\g<1>{rid}', x); part._blob = x.encode('utf-8'); r = s.d.part.relate_to(part, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart'); s.id += 1; alt = g._element.nvGraphicFramePr.cNvPr.get('descr').replace('&', '&amp;').replace('"', "'").replace('<', '')
        q = s.d.add_paragraph(); q.alignment = AL.CENTER; q.paragraph_format.keep_with_next = True; q.paragraph_format.space_after = Pt(0); q.add_run()._r.append(parse_xml(f'<w:drawing {nsdecls("w")} xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{Cm(w)}" cy="{Cm(h)}"/><wp:docPr id="{s.id}" name="Chart {s.nc}" descr="{alt}"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="{r}"/></a:graphicData></a:graphic></wp:inline></w:drawing>')); s.caption('Figure', c[0]); s.d.paragraphs[-1].paragraph_format.keep_with_next = False; s.d.paragraphs[-1].alignment = AL.CENTER
    def figures(s, sec):
        """The figures table of a section, one sentence for each judged figure that is off target, and its cause."""
        R = s.p['rows']; zs = [R[k] for n, ls in s.p['sections'] if n == sec for k, _, _ in ls]; s.table(f'{sec} figures', ['Particulars', 'UOM', 'Target', 'Actual', 'Previous', 'Last Year'], [[z['name'], z['unit']] + S.words(s.e, z) for z in zs], [5.6, 2.2, 2.3, 2.3, 2.3, 2.3], 'lccccc', {(i, 3): z['status'] for i, z in enumerate(zs) if z['status'] is not None}); bad = [z for z in zs if z['status'] in (0, 1)]
        if bad: s.para('Figures below target:'); s.d.paragraphs[-1].paragraph_format.keep_with_next = True
        elif any(z['status'] == 2 for z in zs): s.para('All judged figures of this section are on target.')
        for z in bad: c = s.e.why(z["k"], s.p["r"])["cause"]; s.bullet(s.e.commentary(z), '' if c.startswith('It was') else f' {c}.')
    def fill_toc(s, at):
        """The contents list, ready to read; Word adds page numbers with Update Field."""
        n = len(s.toc); first = True
        for i, (lv, no, text, b) in enumerate(s.toc):
            q = at.insert_paragraph_before(); q.paragraph_format.left_indent = Cm(0 if lv == 1 else .8); q.paragraph_format.space_after = Pt(1.5); q.paragraph_format.space_before = Pt(4 if lv == 1 else 0)
            if first: s.begin(q); first = False
            l = OxmlElement('w:hyperlink'); l.set(qn('w:anchor'), b); l.set(qn('w:history'), '1'); q._p.append(l); u = s.run(q, f'{no}    {text}', 11 if lv == 1 else 10.5, NAVY if lv == 1 else INK, lv == 1); l.append(u._r)
            if i == n - 1: u = q.add_run(); z = OxmlElement('w:fldChar'); z.set(qn('w:fldCharType'), 'end'); u._r.append(z)
    def begin(s, q):
        for t in ('begin', None, 'separate'):
            u = q.add_run()
            if t: z = OxmlElement('w:fldChar'); z.set(qn('w:fldCharType'), t)
            else: z = OxmlElement('w:instrText'); z.set(qn('xml:space'), 'preserve'); z.text = ' TOC \\o "1-2" \\h \\z \\u '
            u._r.append(z)

def build(e, p, path):
    s = Report(e, p); d = s.d; R = p['rows']; wk = p['kind'] == 'weekly'; t = lambda k: e.text(k, R[k]['actual']); own = list(e.set['owners'].values()); a, b = p['r']; A, B = a.isoformat(), (b + dt.timedelta(1)).isoformat(); P = dict(PRODUCT); D = lambda v: f'{F.day(v):%d %b %Y}' if v else '-'; clean = lambda v: str(v or '-').replace(' (fictional)', ''); key = 'Ctr' if wk else 'Leb'; prev = e.label(p['kind'], p['prev']) if p['prev'][0] >= FIRST else 'not available'
    # title page
    q = d.add_paragraph(); q.paragraph_format.space_before = Pt(70); q.alignment = AL.CENTER; s.run(q, 'Plant PH01, Tablet Manufacturing', 14, GREY); q = d.add_paragraph(); q.alignment = AL.CENTER; s.run(q, f'{p["title"]} Report', 28, NAVY, True); q = d.add_paragraph(); q.alignment = AL.CENTER; q.paragraph_format.space_after = Pt(40); s.run(q, p['label'], 18, BLUE, True)
    s.table(None, None, [['Document No.', s.code, 'Version', '1.0 (Draft)'], ['Period', f'{a:%d %b %Y} to {b:%d %b %Y}', 'Prepared on', f'{p["made"]:%d %b %Y}'], ['Review type', p['title'], 'Meeting date', ''], ['Data source', 'Plant master database', 'Data status', 'Synthetic']], [3.2, 6.2, 3, 4.6], size=10.5, height=.85)
    q = s.para('Approval', size=13, col=NAVY, bold=True); s.table(None, ['Role', 'Name', 'Designation', 'Signature', 'Date'], [[x, '', '', '', ''] for x in ('Prepared by', 'Reviewed by (Quality)', 'Reviewed by (Finance)', 'Approved by (Plant Head)')], [4.2, 3.6, 3.6, 3.4, 2.2], size=10, height=1.05)
    q = s.para('Revision History', size=13, col=NAVY, bold=True); s.table(None, ['Version', 'Date', 'Change', 'Author'], [['1.0 (Draft)', f'{p["made"]:%d %b %Y}', 'First issue for review', 'Plant pipeline']], [2.5, 3, 8, 3.5], size=10)
    q = d.add_paragraph(); q.paragraph_format.page_break_before = True; s.run(q, 'Contents', 16, NAVY, True); end = d.add_paragraph()
    # 1
    s.h('Purpose and Scope').paragraph_format.page_break_before = True; s.para(f'This report gives management the performance of plant PH01 for {p["label"]}, shows what became of the previous actions, and names the decisions that the meeting must take.'); against = f' and with the year before ({prev})' if p['kind'] == 'yearly' else f', with the period before ({prev}) and with the same period of last year'; s.para(f'It covers production, quality, engineering, supply chain, sales, finance, people and energy. Results are compared with target{against}. Amounts are in INR lakh; one lakh is 100,000.')
    q = d.add_paragraph(); s.run(q, 'Colours: ', bold=True); [(s.run(q, f' {n} ', bold=True, col=S.RAGC[i][1])._r.get_or_add_rPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{S.RAGC[i][0]}"/>')), s.run(q, '  ')) for i, n in ((2, 'on target'), (1, f'within {e.set["amber_within_pct"]}% of target'), (0, 'missed'))]
    s.h('Meeting Details'); s.h('Participants', 2); s.table('Participants', ['No.', 'Function', 'Name', 'Present (Yes / No)', 'Signature'], [[i, x, '', '', ''] for i, x in enumerate(['Plant Head (Chair)'] + own, 1)], [1, 5.2, 4.6, 3, 3.2], 'clllc', height=.8)
    s.h('Agenda', 2); s.table('Agenda', ['No.', 'Topic', 'Presented by'], [[i, x, y] for i, (x, y) in enumerate([('Actions from the previous review', 'Plant Head'), ('Production', own[0]), ('Quality', own[1]), ('Engineering', own[2]), ('Supply chain', own[3]), ('Sales', own[4]), ('Finance', own[5]), ('People and energy', own[6]), ('Risk and compliance', own[1]), ('Decisions and action plan', 'Plant Head')], 1)], [1, 9.5, 6.5], 'cll')
    # 3
    s.h('Executive Summary'); g, am, rd = p['count']; s.para(f'{g} of {g + am + rd} judged figures are on target, {am} are close and {rd} are missed. ' + ' '.join(S.headline(e, p, x) + '.' for x in ('Production', 'Quality', 'Sales', 'Finance')))
    s.table('Key figures', ['Key Figure', 'UOM', 'Target', 'Actual', 'Previous', 'Last Year'], [[z['name'], z['unit']] + S.words(e, z) for z in p['score']], [5.6, 2.2, 2.3, 2.3, 2.3, 2.3], 'lccccc', {(i, 3): z['status'] for i, z in enumerate(p['score']) if z['status'] is not None})
    s.h('Hits', 2); [s.bullet(z['name'], f': {e.text(z["k"], z["actual"])} against a target of {e.text(z["k"], z["target"])}.') for z in p['hits']] or s.para('No judged figure is on target.')
    s.h('Misses', 2); [s.bullet(z['name'], f': {e.text(z["k"], z["actual"])} against a target of {e.text(z["k"], z["target"])}. {z["cause"]}.') for z in p['misses']] or s.para('No judged figure missed its target.')
    # 4
    s.h('Actions from the Previous Review'); st = {'Closed': 2, 'Improving': 1, 'Open': 0}; s.para(f'The points below missed their target in the period before ({prev}). The status is worked out from the figures: closed means the target is now met, improving means the gap to target is smaller.')
    s.table('Status of previous points', ['No.', 'Point', 'Target', 'Previous', 'Now', 'Status', 'Responsible'], [[i, z['name'], e.text(z['k'], z['target'], False), e.text(z['k'], z['actual'], False), e.text(z['k'], z['now'], False), z['status_now'], z['owner']] for i, z in enumerate(p['done'], 1)], [1, 4.6, 2, 2, 2, 2.1, 3.9], 'clccccl', {(i, 5): st[z['status_now']] for i, z in enumerate(p['done'])}, height=.7)
    # 5 to 11
    s.h('Production'); s.para(S.headline(e, p, 'Production') + '.'); s.chart('production'); s.figures('Production'); s.h('Plan and Output by Product', 2); v = lambda k, r=p['r']: e.val(k, r); two = lambda x: '-' if x == '' else f'{x:,.2f}'; pc = lambda x, y: '-' if '' in (x, y) or not y else f'{x / y * 100:.1f}%'
    s.table('Plan and output by product, lakh tablets', ['Product', 'Plan', 'Packed', 'Achieved', 'Previous', 'Last Year'], [[n, two(v('pl' + k)), two(v(k)), pc(v(k), v('pl' + k)), two(v(k, p['prev'])), two(v(k, p['ly']))] for k, n in PRODUCT], [5, 2.4, 2.4, 2.4, 2.4, 2.4], 'lccccc', {(i, 2): e.judge(1, v(k), v('pl' + k))[0] for i, (k, _) in enumerate(PRODUCT) if v('pl' + k)})
    s.h('Quality'); s.para(S.headline(e, p, 'Quality') + '.'); s.chart('quality'); s.figures('Quality'); lim = 25
    s.h('Rejected Batches', 2); q = e.q("SELECT b.batch_id, o.product_id, b.qa_decision_at, (SELECT MIN(description) FROM deviations d WHERE d.batch_id=b.batch_id AND severity=(SELECT MIN(severity) FROM deviations x WHERE x.batch_id=b.batch_id)), (SELECT GROUP_CONCAT(DISTINCT root_cause_category) FROM deviations d WHERE d.batch_id=b.batch_id) FROM batches b JOIN production_orders o USING(production_order_id) WHERE batch_status='REJECTED' AND qa_decision_at>=? AND qa_decision_at<? ORDER BY 3", A, B); s.table('Rejected batches', ['Batch', 'Product', 'Decided on', 'Finding', 'Root Cause'], [[x[0], P.get(x[1], x[1]), D(x[2]), x[3] or 'No deviation linked', (x[4] or '-').replace(',', ', ').capitalize()] for x in q[:lim]], [2.2, 4, 2.6, 5, 3.2])
    s.h('Critical Deviations', 2); q = e.q("SELECT deviation_id, raised_at, batch_id, description, root_cause_category, CASE WHEN closed_at IS NULL OR closed_at>=?2 THEN 'Open' ELSE 'Closed' END FROM deviations WHERE severity='CRITICAL' AND raised_at>=?1 AND raised_at<?2 ORDER BY 2", A, B); s.table('Critical deviations', ['Deviation', 'Raised on', 'Batch', 'Description', 'Root Cause', 'Status'], [[x[0], D(x[1]), x[2] or '-', x[3], (x[4] or '-').capitalize(), x[5]] for x in q[:lim]], [2.3, 2.4, 2.1, 5, 3.2, 1.9], fills={(i, 5): 2 if x[5] == 'Closed' else 0 for i, x in enumerate(q[:lim])})
    s.h('CAPA past the Due Date', 2); q = e.q("SELECT capa_id, action_description, owner_department, due_date, CAST(julianday(?2,'-1 day')-julianday(due_date) AS INT) FROM capas WHERE ?1<>'' AND opened_date<?2 AND date(due_date)<date(?2,'-1 day') AND (completed_date IS NULL OR completed_date>=?2) ORDER BY due_date", A, B); s.table('Open CAPA past the due date at the end of the period', ['CAPA', 'Action', 'Department', 'Due Date', 'Days Late'], [[x[0], x[1], x[2], D(x[3]), x[4]] for x in q[:lim]], [2.2, 7.2, 3.4, 2.4, 1.8], 'lllcc')
    s.h('Engineering'); s.para(S.headline(e, p, 'Engineering') + '.'); s.chart('engineering'); s.figures('Engineering'); s.h('Longest Stops', 2); q = e.q("SELECT equipment_id, MAX(equipment_name), downtime_reason, COUNT(*), SUM(duration_minutes)/60.0 h FROM equipment_downtime JOIN equipment USING(equipment_id) WHERE downtime_category='BREAKDOWN' AND started_at>=? AND started_at<? GROUP BY 1,3 ORDER BY h DESC LIMIT 6", A, B); s.table('Breakdowns with the most hours', ['Machine', 'Name', 'Reason', 'Stops', 'Hours'], [[x[0], x[1], x[2].replace('_', ' ').capitalize(), x[3], f'{x[4]:,.1f}'] for x in q], [2, 5, 6, 1.8, 2.2], 'lllcc')
    s.h('Supply Chain'); s.para(S.headline(e, p, 'Supply Chain') + '.'); s.chart('supply'); s.figures('Supply Chain'); s.h('Supplier Performance', 2); q = e.q("SELECT supplier_name, COUNT(*), SUM(days_late<=0), AVG(CASE WHEN days_late>0 THEN days_late END), SUM(received_qty*unit_price_inr)/1e5 v FROM purchase_orders JOIN suppliers USING(supplier_id) WHERE received_date>=? AND received_date<? GROUP BY 1 ORDER BY v DESC LIMIT 10", A, B); s.table('Suppliers by value received', ['Supplier', 'Deliveries', 'On Time', 'On Time %', 'Average Days Late', 'Value, INR Lakh'], [[clean(x[0]), x[1], x[2], f'{x[2] / x[1] * 100:.0f}%', '-' if x[3] is None else f'{x[3]:.0f}', f'{x[4]:,.2f}'] for x in q], [5, 2.2, 2, 2.2, 2.8, 2.8], 'lccccc')
    s.h('Sales'); s.para(S.headline(e, p, 'Sales') + '.'); s.chart('sales'); s.figures('Sales'); s.h('Sales by Product', 2); s.table('Net sales by product, INR lakh', ['Product', 'Budget', 'Actual', 'Variance', 'Previous', 'Last Year'], [[n, two(v('BR' + k)), two(v('r' + k)), '-' if v('BR' + k) == '' else f'{v("r" + k) - v("BR" + k):+,.2f}', two(v('r' + k, p['prev'])), two(v('r' + k, p['ly']))] for k, n in PRODUCT], [5, 2.4, 2.4, 2.4, 2.4, 2.4], 'lccccc', {(i, 2): e.judge(1, v('r' + k), v('BR' + k))[0] for i, (k, _) in enumerate(PRODUCT) if v('BR' + k) != ''})
    s.h('Sales by Customer', 2); tot = v('rev'); s.table('Net sales by customer, INR lakh', ['Customer', 'Actual', 'Share', 'Previous', 'Last Year'], [[clean(n), two(v('c' + k)), pc(v('c' + k), tot), two(v('c' + k, p['prev'])), two(v('c' + k, p['ly']))] for k, n in CUSTOMER], [6.5, 2.6, 2.6, 2.6, 2.7], 'lcccc')
    s.h('Finance'); s.para(S.headline(e, p, 'Finance') + '.'); s.chart('finance'); s.figures('Finance'); br = p['bridge']
    if br: n = br['what'][0].upper() + br['what'][1:]; s.h(f'{n} Bridge', 2); s.chart('bridge', h=9); s.table(f'{n}, from {br["base"].lower()} to actual', ['Step', 'INR Lakh'], [[br['base'], two(br['start'])]] + [[x, f'{y:+,.2f}'] for x, y in br['steps']] + [['Actual', two(br['end'])]], [11, 6], 'lc', {(i, 1): 2 if y >= 0 else 0 for i, (_, y) in enumerate(br['steps'], 1)})
    hs = [k for k in F.ORDER if not (wk and k in F.FIXED)]; act = lambda k, r=p['r']: v('L' + k if k in F.FIXED else k, r); s.h('Cost against Budget', 2); s.para('The result ends at ' + ('contribution before fixed cost, because fixed cost is known by month only.' if wk else 'EBIT. Interest, tax and marketing cost are not in it.')); s.table('Cost by head, INR lakh', ['Cost Head', 'Budget', 'Actual', 'Variance', 'Previous', 'Last Year'], [[F.HEADS[k], two(v('BC' + k)), two(act(k)), '-' if '' in (act(k), v('BC' + k)) else f'{act(k) - v("BC" + k):+,.2f}', two(act(k, p['prev'])), two(act(k, p['ly']))] for k in hs], [5, 2.4, 2.4, 2.4, 2.4, 2.4], 'lccccc', {(i, 2): e.judge(-1, act(k), v('BC' + k))[0] for i, k in enumerate(hs) if '' not in (act(k), v('BC' + k))})
    s.h('People and Energy'); s.para(S.headline(e, p, 'People & Energy') + '.'); s.chart('people'); s.figures('People & Energy')
    care = any(e.v.get('Yg2', []))
    if care:
        T_ = lambda k, r: '-' if e.val(k, r) == '' else f'{e.val(k, r):,.{M.ITEM[k][5]}f}'; mark = lambda k, side: None if not side or '' in (e.val(k, p['r']), e.val(k, p['ly'])) or e.val(k, p['r']) == e.val(k, p['ly']) else 2 if (e.val(k, p['r']) - e.val(k, p['ly'])) * side > 0 else 1
        s.h('Safety and Environment'); s.table('Safety and environment', ['Figure', 'UOM', 'Actual', 'Previous', 'Last Year'], [[M.ITEM[k][1], M.ITEM[k][2]] + [T_(k, p[q]) for q in ('r', 'prev', 'ly')] for k, _ in CARE], [6.6, 2.6, 2.6, 2.6, 2.6], 'lcccc', {(i, 2): mark(k, z) for i, (k, z) in enumerate(CARE) if mark(k, z) is not None})
    # 12, 13
    rk = S.risks(e, p); s.h('Risk and Compliance'); s.para(f'{sum(z[3] == 0 for z in rk)} of {len(rk)} compliance indicators are outside their limit.'); s.table('Compliance indicators', ['Indicator', 'Limit', 'Actual', 'Main Reason'], [[x, l, n, c] for x, l, n, _, c in rk], [5, 2, 2.2, 7.8], 'lccl', {(i, 2): z[3] for i, z in enumerate(rk)}, height=.7)
    s.h('Topics Reported by the Departments'); s.para('The plant database holds no records on these topics. The responsible function reports them in the meeting.'); s.table('Topics to be reported', ['No.', 'Topic', 'Responsible', 'Status Reported'], [[i, x, y, ''] for i, (x, y) in enumerate(TOPICS + ([] if care else ALSO), 1)], [1, 6, 4.2, 5.8], 'clll', height=.85)
    # 14, 15
    s.h('Conclusions and Decisions'); mi = p['misses']; s.para((f'Output {"met" if R["packed"]["status"] == 2 else "did not meet"} the plan and {R[key]["name"]} was {t(key)}. ') + (f'The points that need a decision are {", ".join(z["name"] for z in mi[:3])}.' if mi else 'No point needs a decision.')); s.table('Decisions of the meeting', ['No.', 'Point for Decision', 'Proposal', 'Decision'], [[i, z['name'], z['action'], ''] for i, z in enumerate(mi, 1)], [1, 4, 6, 6], 'clll', height=1.0)
    s.h('Action Plan'); s.table('Action plan', ['No.', 'Point', 'Cause', 'Action', 'Responsible', 'Due Date'], [[i, z['name'], z['cause'], z['action'], z['owner'], f'{z["due"]:%d %b %Y}'] for i, z in enumerate(p['plan'], 1)], [.9, 2.8, 4.5, 4.3, 2.7, 2], 'cllllc', height=.8); q = f'{p["made"]:%Y}'
    s.h('Annexures').paragraph_format.page_break_before = True; s.h('Definitions and Targets', 2); s.para('Plan and budget figures come from the plant database. The other targets are assumed for this synthetic plant and are kept in the review settings.'); zs = [R[k] for _, ls in p['sections'] for k, _, _ in ls if k in DEF and k in R]; s.table('Definitions and targets', ['Figure', 'Definition', 'UOM', 'Target'], [[z['name'], DEF[z['k']], z['unit'], e.text(z['k'], z['target'], False) if z['target'] != '' else '-'] for z in zs], [4.4, 8.2, 2.1, 2.3], 'llcc'); s.h('Abbreviations', 2); s.table('Abbreviations', ['Term', 'Meaning'], [list(x) for x in ABBR], [3, 14])
    x = d.add_section(WD_SECTION.NEW_PAGE); x.orientation = WD_ORIENT.LANDSCAPE; x.page_width, x.page_height = Cm(29.7), Cm(21); s.band(x, 25.7); tr = p['trend']; s.h('Trend of Key Figures', 2); s.table('Trend of key figures', ['Key Figure', 'UOM'] + [e.short(p['kind'], r) for r in tr], [[z['name'], z['unit']] + [e.text(z['k'], v(z['k'], r), False).rstrip('%') for r in tr] for z in p['score']], [5.2, 2] + [18.5 / len(tr)] * len(tr), 'lc' + 'c' * len(tr), size=9 if len(tr) > 8 else 9.5, total=25.7)
    s.fill_toc(end); end._p.getparent().remove(end._p); d.save(str(path))
