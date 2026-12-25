"""The Excel files of an audit set. Registers hold plain records; every total, difference and count is a live formula."""
import datetime as dt, re
from mis import L, day, excel, serial, xlsxwriter
NAVY, BLUE, PALE, SOFT, EDGE, GREEN, RED, YELLOW = '#1F3864', '#2F5597', '#D9E2F3', '#F3F6FB', '#BFC8D6', '#C6E0B4', '#F8CBAD', '#FFF2CC'
FMT = {'d': 'dd-mmm-yy', 's': 'dd-mmm-yy hh:mm', 'mon': 'mmm-yy', 'n': '#,##0;-#,##0;0', 'q': '#,##0.00#;-#,##0.00#;0', 'm': '#,##0.00;-#,##0.00;0.00', 'p': '0.00', 'r': '0.000000', 'x': '#,##0.00;-#,##0.00;0.00'}
CENTRE = {'d', 's', 'mon'}
def stamp(v):
    if v in (None, ''): return ''
    v = str(v); return dt.datetime.fromisoformat(v[:19]) if len(v) > 10 else dt.datetime.fromisoformat(v)
def num(v): return '' if v in (None, '') else float(v)
def solve(g, r):
    """Rows with the value of each formula worked out here, so the file is right before Excel opens it and can be proved against the formulas."""
    if 'solved' in g: return g['solved']
    out = []; names = [c[0] for c in g['cols']]; end = serial(r[1]); date = {c[0] for c in g['cols'] if c[1] in ('d', 's', 'mon')}
    code = {c[0]: compile(re.sub(r'\{([^}]+)\}', lambda m: f'V[{m[1]!r}]', c[3]).replace('IF(', 'IF_(').replace('AND(', 'AND_(').replace('=0,', '==0,'), c[0], 'eval') for c in g['cols'] if c[3]}
    env = dict(IF_=lambda a, b, c: b if a else c, AND_=lambda *a: all(a), max=max, round=lambda x, n: round(x + (1e-9 if x >= 0 else -1e-9), n), __builtins__={})
    for q in g['rows']:
        it = iter(q); V = {'END': end}; row = []
        for name, kind, _, form in g['cols']:
            if kind == 'i': v = ''
            elif form:
                need = re.findall(r'\{([^}]+)\}', form)
                if kind == 'x' or any(V[n] in ('', None) for n in need): v = ''
                else:
                    try: v = eval(code[name], env, {'V': V})
                    except ZeroDivisionError: v = ''
            else: v = next(it); v = stamp(v) if kind in CENTRE else num(v) if kind in ('n', 'q', 'm', 'p', 'r') else '' if v is None else str(v)
            V[name] = (v - dt.datetime(1899, 12, 30)).total_seconds() / 86400 if isinstance(v, dt.datetime) else v; row.append(v)
        out.append(row)
    g['solved'] = out; return out

class Book:
    def __init__(s, e, r, path, title): s.e, s.r = e, r; s.wb = xlsxwriter.Workbook(str(path), {'constant_memory': False, 'default_date_format': 'dd-mmm-yy'}); s.f = {}; s.title = title; s.when = e.words(r); s.wb.set_properties({'title': title, 'subject': 'Synthetic data', 'author': 'Plant pipeline'}); s.wb.set_calc_mode('auto')
    def F(s, **k):
        k = {'font_name': 'Calibri', 'font_size': 10, 'valign': 'vcenter', 'border': 1, 'border_color': EDGE, **k}; k.setdefault('indent', 1) if not k.keys() & {'num_format', 'align', 'underline'} and k['border'] else None; h = tuple(sorted(k.items()))
        if h not in s.f: s.f[h] = s.wb.add_format(k)
        return s.f[h]
    def sheet(s, name, title, cols, tab=BLUE):
        w = s.wb.add_worksheet(name[:31]); w.hide_gridlines(2); w.set_tab_color(tab); [w.set_column(i, i, c) for i, c in enumerate(cols)]; last = len(cols) - 1
        for r, (t, z, bg) in enumerate(((title.upper(), 13, NAVY), (f'Plant PH01   |   {s.when}', 10, BLUE))):
            w.set_row(r, 22 if r == 0 else 17); [w.write_blank(r, c, None, s.F(bg_color=bg, border=0)) for c in range(last + 1)]; w.write(r, 0, t, s.F(bold=True, font_size=z, font_color='white', bg_color=bg, border=0))
        w.set_landscape(); w.set_paper(9); w.fit_to_pages(1, 0); w.set_margins(.4, .4, .5, .6); w.set_footer('&L&8Plant PH01. Synthetic data&C&8&A&R&8Page &P'); w.ignore_errors({'number_stored_as_text': 'A1:Z60000', 'formula_differs': 'A1:Z60000'}); return w
    def heads(s, w, r, names): w.set_row(r, 30); [w.write(r, c, n, s.F(bold=True, align='center', text_wrap=True, bg_color=PALE, font_color=NAVY)) for c, n in enumerate(names)]
    def register(s, g):
        """Total, heading, records. The total sits above the heading and follows the filter."""
        w = s.sheet(g['sheet'], g['doc'], [c[2] for c in g['cols']]); names = [c[0] for c in g['cols']]; s.heads(w, 4, names); rows = solve(g, s.r); a, z = 6, max(6, 5 + len(rows)); at = {n: L(i) for i, n in enumerate(names)}; tot = [c for c in ([g['total']] if g['total'] else []) + list(g['sums'])]; end = f'DATE({s.r[1].year},{s.r[1].month},{s.r[1].day})'
        w.set_row(3, 19); [w.write_blank(3, c, None, s.F(bg_color=SOFT, bold=True)) for c in range(len(names))]; w.write_formula(3, 0, f'="Records: "&SUBTOTAL(3,A{a}:A{z})', s.F(bg_color=SOFT, bold=True), f'Records: {len(rows)}')
        for n in tot: i = names.index(n); C = L(i); w.write_formula(3, i, f'SUBTOTAL(9,{C}{a}:{C}{z})', s.F(bg_color=SOFT, bold=True, num_format=FMT[g['cols'][i][1]], align='right'), sum(v[i] for v in rows if v[i] != ''))
        form = {}
        for i, (n, k, _, f) in enumerate(g['cols']):
            if f: need = list(dict.fromkeys(x for x in re.findall(r'\{([^}]+)\}', f) if x != 'END')); form[i] = (re.sub(r'\{([^}]+)\}', lambda m: end if m[1] == 'END' else at[m[1]] + '#', f).replace('round(', 'ROUND(').replace('max(', 'MAX('), [at[x] + '#' for x in need], '/' in f)
        fm = [s.F(num_format=FMT.get(k, '@' if k == 't' else 'General'), align='center' if k in CENTRE else 'left' if k == 't' else 'right', **({'indent': 1} if k == 't' else {}), **({'bg_color': YELLOW} if k == 'i' else {'font_color': '#000000'} if f else {})) for _, k, _, f in g['cols']]
        if not rows: w.write_blank(5, 0, None, s.F()); w.write(5, 1, 'None', s.F(indent=1))
        for r, row in enumerate(rows, 5):
            for c, v in enumerate(row):
                if c in form:
                    t, need, risky = form[c]; R = str(r + 1); t = t.replace('#', R); chk = '+'.join(f'({x.replace("#", R)}="")' for x in need); w.write_formula(r, c, (f'IF({chk}>0,"",' + (f'IFERROR({t},"")' if risky else t) + ')') if need else t, fm[c], v)
                elif v == '': w.write_blank(r, c, None, fm[c])
                elif isinstance(v, dt.datetime): w.write_datetime(r, c, v, fm[c])
                elif isinstance(v, float): w.write_number(r, c, v, fm[c])
                else: w.write_string(r, c, v, fm[c])
        for i, (n, k, _, f) in enumerate(g['cols']):
            if n in ('Difference', 'Count Difference') and k in ('m', 'x') and rows: w.conditional_format(5, i, z - 1, i, {'type': 'formula', 'criteria': f'=AND(ISNUMBER({L(i)}6),ABS({L(i)}6)>1)', 'format': s.wb.add_format({'bg_color': RED})})
        w.freeze_panes(5, 1); w.repeat_rows(0, 4)
        if rows: w.autofilter(4, 0, z - 1, len(names) - 1)
    def tests(s, tests, old):
        w = s.sheet('Audit Tests', 'Audit tests', [9, 66, 16, 14]); s.heads(w, 3, ['Test', 'What is Tested', 'Records Tested', 'Exceptions']); n = sum(len(t['rows']) for t in tests); z = max(5, 4 + n)
        for r, t in enumerate(tests, 4): k = len(t['rows']); w.set_row(r, 18); w.write(r, 0, t['no'], s.F(bold=True, align='center')); w.write(r, 1, t['name'], s.F()); w.write_number(r, 2, t['tested'], s.F(num_format=FMT['n'])); w.write_formula(r, 3, f'COUNTIF(Exceptions!$A$5:$A${z},A{r + 1})', s.F(num_format=FMT['n'], bold=True), k)
        w.conditional_format(4, 3, 3 + len(tests), 3, {'type': 'cell', 'criteria': '==', 'value': 0, 'format': s.wb.add_format({'bg_color': GREEN})}); w.conditional_format(4, 3, 3 + len(tests), 3, {'type': 'cell', 'criteria': '>', 'value': 0, 'format': s.wb.add_format({'bg_color': '#FFE699'})}); w.freeze_panes(4, 0)
        w = s.sheet('Exceptions', 'Exceptions', [8, 50, 20, 13, 30, 62, 17, 46]); s.heads(w, 3, ['Test', 'What is Tested', 'Record', 'Date', 'Party or Item', 'Detail', 'Amount INR', 'Management Response']); r = 4
        for t in tests:
            for q in t['rows']:
                w.write(r, 0, t['no'], s.F(align='center')); w.write(r, 1, t['name'], s.F()); w.write_string(r, 2, str(q[0]), s.F()); w.write_datetime(r, 3, excel(day(q[1])), s.F(num_format=FMT['d'], align='center')) if q[1] else w.write_blank(r, 3, None, s.F()); w.write(r, 4, str(q[2] or ''), s.F()); w.write_string(r, 5, str(q[3] or ''), s.F())
                w.write_number(r, 6, round(float(q[4]), 2), s.F(num_format=FMT['m'])) if q[4] is not None else w.write_blank(r, 6, None, s.F()); w.write(r, 7, old.get((t['no'], str(q[0])), ''), s.F(bg_color=YELLOW, text_wrap=True)); r += 1
        if r == 4: w.write(4, 2, 'None', s.F()); r = 5
        w.autofilter(3, 0, r - 1, 7); w.freeze_panes(4, 3); w.repeat_rows(0, 3)
    def contents(s, regs, tests, extra=()):
        rows = [*[(n, d, None) for n, d in extra], *[(g['sheet'], g['doc'], g) for g in regs], ('Audit Tests', 'Audit tests and number of exceptions', None), ('Exceptions', 'Exceptions with management response', None)]; w = s.sheet('Contents', s.title, [7, 30, 56, 13, 22, 44], NAVY); s.heads(w, 3, ['No.', 'Sheet', 'Document', 'Records', 'Control Total', 'Source Table'])
        for i, (n, d, g) in enumerate(rows, 1):
            r = 3 + i; w.set_row(r, 18); w.write(r, 0, i, s.F(align='center')); w.write_url(r, 1, f"internal:'{n[:31]}'!A1", s.F(font_color=BLUE, underline=1), n); w.write(r, 2, d, s.F()); q = "'" + n + "'"
            if g:
                k = len(g['rows']); z = max(6, 5 + k); w.write_formula(r, 3, f'COUNTA({q}!A6:A{z})' if k else '0', s.F(num_format=FMT['n']), k)
                if g['total']: c = [x[0] for x in g['cols']].index(g['total']); w.write_formula(r, 4, f'SUM({q}!{L(c)}6:{L(c)}{z})', s.F(num_format=FMT[g['cols'][c][1]]), sum(v[c] for v in solve(g, s.r) if v[c] != ''))
                else: w.write_blank(r, 4, None, s.F())
                w.write(r, 5, g['src'], s.F(font_color='#595959'))
            else: [w.write_blank(r, c, None, s.F()) for c in (3, 4, 5)]
        s.sign(w, 5 + len(rows)); w.freeze_panes(4, 0); return w
    def sign(s, w, r):
        for i, t in enumerate(('Prepared by', 'Checked by', 'Received by Auditor')): w.set_row(r + i, 22); w.merge_range(r + i, 0, r + i, 1, t, s.F(bold=True, bg_color=SOFT)); w.write_blank(r + i, 2, None, s.F())
    def lead(s, lead):
        ms, rows = lead; n = len(ms); w = s.sheet('P&L Lead Schedule', 'Profit and loss lead schedule, INR', [38] + [15] * n + [17, 17, 17, 10]); w.set_row(3, 24)
        s.heads(w, 3, ['Particulars'] + [''] * n + ['Total', 'Last Year', 'Change', 'Change %']); [w.write_datetime(3, 1 + i, excel(m), s.F(bold=True, align='center', bg_color=PALE, font_color=NAVY, num_format='mmm-yy')) for i, m in enumerate(ms)]; at = {k: 5 + i for i, (k, *_) in enumerate(rows)}; val = {k: v for k, _, _, v, _ in rows}
        for i, (k, name, form, v, ly) in enumerate(rows):
            r = 4 + i; b = dict(bold=bool(form), **({'bg_color': SOFT} if form else {})); w.set_row(r, 18); w.write(r, 0, name, s.F(**b)); f = s.F(num_format=FMT['m'], **b); sg = re.findall(r'([+-])(\w+)', form or '')
            for j in range(n): w.write_formula(r, 1 + j, ''.join(f'{a}{L(1 + j)}{at[x]}' for a, x in sg).lstrip('+'), f, v[j]) if form else w.write_number(r, 1 + j, v[j], f)
            t = sum(v); w.write_formula(r, 1 + n, f'SUM(B{r + 1}:{L(n)}{r + 1})', f, t)
            if ly == '': [w.write_blank(r, c, None, f) for c in (n + 2, n + 3, n + 4)]
            else: w.write_formula(r, n + 2, ''.join(f'{a}{L(n + 2)}{at[x]}' for a, x in sg).lstrip('+'), f, ly) if form else w.write_number(r, n + 2, ly, f); w.write_formula(r, n + 3, f'{L(n + 1)}{r + 1}-{L(n + 2)}{r + 1}', f, t - ly); w.write_formula(r, n + 4, f'IFERROR(({L(n + 1)}{r + 1}/{L(n + 2)}{r + 1}-1)*100,"")', s.F(num_format='0.0', **b), (t / ly - 1) * 100 if ly else '')
        w.freeze_panes(4, 1)

def workbook(e, r, f, regs, tests, lead, old, path):
    b = Book(e, r, path, f'{f} audit file' if f != 'Data Records' else 'Data records audit file'); b.when = f'Pipeline records to {e.now():%d %B %Y}' if f == 'Data Records' else b.when; b.contents(regs, tests, [('P&L Lead Schedule', 'Profit and loss by month with last year')] if lead else ())
    if lead: b.lead(lead)
    [b.register(g) for g in regs]; b.tests(tests, old); b.wb.close()
def index(e, r, ctl, tests, ties, hashes, path):
    import audit as A
    b = Book(e, r, path, 'Audit file index'); F = b.F; w = b.sheet('Index', 'Audit file index', [7, 20, 46, 12, 72], NAVY); b.heads(w, 3, ['No.', 'Area', 'File', 'Size KB', 'SHA-256 Fingerprint'])
    for i, (n, f, h, z) in enumerate(hashes, 1): w.set_row(3 + i, 19); w.write(3 + i, 0, i, F(align='center')); w.write(3 + i, 1, f, F(bold=True)); w.write_url(3 + i, 2, f'external:{n}', F(font_color=BLUE, underline=1), n); w.write_number(3 + i, 3, round(z / 1024), F(num_format=FMT['n'])); w.write(3 + i, 4, h, F(font_name='Consolas', font_size=9))
    r0 = 5 + len(hashes); info = [('Period', e.words(r)), ('Prepared on', f'{e.now():%d %B %Y %H:%M}'), ('Data up to', f'{e.asof:%d %B %Y}'), ('Source', 'Plant master database'), ('Load number', str(e.load)), ('Data status', 'Synthetic')]
    for i, (a, v) in enumerate(info): w.merge_range(r0 + i, 0, r0 + i, 1, a, F(bold=True, bg_color=SOFT)); w.write(r0 + i, 2, v, F())
    b.sign(w, r0 + len(info) + 1)
    w = b.sheet('Request List', 'Audit request list', [7, 54, 16, 26, 17, 16, 14, 18, 36]); b.heads(w, 3, ['No.', 'Document', 'File', 'Sheet', 'Responsible', 'Held in System', 'Date Given', 'Received by', 'Auditor Remarks']); k = 4; Y = F(bg_color=YELLOW)
    rows = [('Profit and loss by month with last year', 'Finance', 'P&L Lead Schedule', 'Finance', 'Yes')] + [(g['doc'], g['f'], g['sheet'], g['who'], 'Yes') for g, _, _ in ctl] + [(d, '', '', o, 'No') for d, o in A.ELSE]
    for i, q in enumerate(rows, 1): w.set_row(k, 18); w.write(k, 0, i, F(align='center')); [w.write(k, 1 + c, v, F(**({'align': 'center'} if c == 4 else {}))) for c, v in enumerate(q)]; [w.write_blank(k, c, None, F(bg_color=YELLOW, num_format=FMT['d'])) for c in (6, 7, 8)]; k += 1
    w.conditional_format(4, 5, k - 1, 5, {'type': 'cell', 'criteria': '==', 'value': '"No"', 'format': b.wb.add_format({'bg_color': RED})}); w.conditional_format(4, 5, k - 1, 5, {'type': 'cell', 'criteria': '==', 'value': '"Yes"', 'format': b.wb.add_format({'bg_color': GREEN})}); w.autofilter(3, 0, k - 1, 8); w.freeze_panes(4, 2); w.repeat_rows(0, 3)
    w = b.sheet('Control Totals', 'Control totals', [7, 15, 26, 40, 13, 14, 11, 24, 21, 21, 13]); b.heads(w, 3, ['No.', 'File', 'Sheet', 'Source Table', 'Records in File', 'Records in Database', 'Difference', 'Total of', 'Total in File', 'Total in Database', 'Difference']); red = b.wb.add_format({'bg_color': RED}); grn = b.wb.add_format({'bg_color': GREEN})
    for i, (g, n, t) in enumerate(ctl, 1):
        k = 3 + i; R = k + 1; w.set_row(k, 18); w.write(k, 0, i, F(align='center')); [w.write(k, 1 + c, v, F()) for c, v in enumerate((g['f'], g['sheet'], g['src']))]; w.write_number(k, 4, n, F(num_format=FMT['n'])); w.write_number(k, 5, g['n2'], F(num_format=FMT['n'])); w.write_formula(k, 6, f'E{R}-F{R}', F(num_format=FMT['n'], bold=True), n - g['n2'])
        if t is None: [w.write_blank(k, c, None, F()) for c in (7, 8, 9, 10)]
        else: w.write(k, 7, g['total'], F()); w.write_number(k, 8, round(t, 2), F(num_format=FMT['m'])); w.write_number(k, 9, round(float(g['t2']), 2), F(num_format=FMT['m'])); w.write_formula(k, 10, f'ROUND(I{R}-J{R},0)', F(num_format=FMT['n'], bold=True), float(round(round(t, 2) - round(float(g['t2']), 2))) + 0.0)
    for c in (6, 10): w.conditional_format(4, c, k, c, {'type': 'formula', 'criteria': f'=AND(ISNUMBER({L(c)}5),{L(c)}5=0)', 'format': grn}); w.conditional_format(4, c, k, c, {'type': 'formula', 'criteria': f'=AND(ISNUMBER({L(c)}5),{L(c)}5<>0)', 'format': red})
    w.freeze_panes(4, 3); w.repeat_rows(0, 3)
    w = b.sheet('Tie-Out', 'Tie-out between registers', [7, 34, 21, 38, 21, 14]); b.heads(w, 3, ['No.', 'Register', 'Total', 'Agrees with', 'Total', 'Difference'])
    for i, (a, x, c, y) in enumerate(ties, 1): k = 3 + i; w.set_row(k, 18); w.write(k, 0, i, F(align='center')); w.write(k, 1, a, F()); w.write_number(k, 2, round(x, 2), F(num_format=FMT['m'])); w.write(k, 3, c, F()); w.write_number(k, 4, round(y, 2), F(num_format=FMT['m'])); w.write_formula(k, 5, f'ROUND(C{k + 1}-E{k + 1},0)', F(num_format=FMT['n'], bold=True), float(round(round(x, 2) - round(y, 2))) + 0.0)
    w.conditional_format(4, 5, k, 5, {'type': 'cell', 'criteria': '==', 'value': 0, 'format': grn}); w.conditional_format(4, 5, k, 5, {'type': 'cell', 'criteria': '!=', 'value': 0, 'format': red}); w.freeze_panes(4, 0)
    w = b.sheet('Test Summary', 'Audit test summary', [9, 16, 66, 16, 13, 18]); b.heads(w, 3, ['Test', 'File', 'What is Tested', 'Records Tested', 'Exceptions', 'Amount INR'])
    for k, t in enumerate(tests, 4): w.set_row(k, 18); w.write(k, 0, t['no'], F(bold=True, align='center')); w.write(k, 1, t['f'], F()); w.write(k, 2, t['name'], F()); w.write_number(k, 3, t['tested'], F(num_format=FMT['n'])); w.write_number(k, 4, len(t['rows']), F(num_format=FMT['n'], bold=True)); m = [float(q[4]) for q in t['rows'] if q[4] is not None]; w.write_number(k, 5, round(sum(m), 2), F(num_format=FMT['m'])) if m else w.write_blank(k, 5, None, F())
    w.conditional_format(4, 4, k, 4, {'type': 'cell', 'criteria': '==', 'value': 0, 'format': grn}); w.conditional_format(4, 4, k, 4, {'type': 'cell', 'criteria': '>', 'value': 0, 'format': b.wb.add_format({'bg_color': '#FFE699'})}); w.freeze_panes(4, 0); w.autofilter(3, 0, k, 5); b.wb.close()
