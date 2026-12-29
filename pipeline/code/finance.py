#!/usr/bin/env python3
"""Monthly finance workbook, 7_mis/Finance_MIS.xlsx: dashboard, P&L, budget, cost sheet, product margin and working capital.

  python3 code/finance.py run        make it (done by every scheduled run)
  python3 code/finance.py status     when it was made, and did its checks pass

Every figure is a formula over the sheet Master, which holds the daily figures of 5_master/master.db. Choose a month in the yellow box
on the Dashboard and every sheet follows. The P&L ends at EBIT: interest and tax are not in the plant data.
Year-to-date figures cover months whose month-end cost file is in, so revenue and cost always belong to the same months.
"""
import argparse, datetime as dt, json, math, os, re, shutil, sys, time, zipfile
from pathlib import Path
import mis as M
from mis import L, FIRST, LAKH, PRODUCT, CUSTOMER, KIND, COSTS, FIXED, DONE, per, balance, plus, month_end, back, fy_start, day, excel, serial, number, xlsxwriter
PURPLE, BLACK, HEAD, PALE, KEY, EDGE = '#5B2C83', '#262626', '#E4DAEF', '#F6F2FA', '#EFE8F6', '#C9C1D3'
HEADS = {'lab': 'Employee Cost', 'pow': 'Electricity', 'ful': 'Fuel & Water', 'mnt': 'Repairs & Maintenance', 'qlb': 'Quality & Laboratory', 'ovh': 'Factory Overhead', 'dep': 'Depreciation', 'rm': 'Raw Material', 'pm': 'Packing Material'}
PLANT = ['rm', 'pm', 'pow', 'ful', 'mnt']                          # cost heads that the plant's own records can prove
ORDER = ['rm', 'pm', 'lab', 'pow', 'ful', 'mnt', 'qlb', 'ovh', 'dep']
def moved(kind, sign='', where='1=1'): return per('posted_at', f'{sign}SUM(value_inr)', 'inventory_movements', f"movement_type='{kind}' AND {where}")

# Figures that only finance needs: id, name, UOM, how, divide by, decimals, look.  look: b bold total, k key result, p percent line, n minus is red, o over is red
NEW = [
 ('pur', 'Purchases (GRN)', 'INR Lakh', moved('101 GOODS RECEIPT'), LAKH, 2, ''), ('prt', 'Less: Purchase Returns', 'INR Lakh', moved('122 RETURN TO SUPPLIER', '-'), LAKH, 2, ''), ('smo', 'Opening Stock - Materials', 'INR Lakh', 'open:', LAKH, 2, ''), ('smc', 'Less: Closing Stock - Materials', 'INR Lakh', '={srm}', 1, 2, ''),
 ('con', 'Materials Consumed', 'INR Lakh', '={smo}+{pur}-{prt}-{smc}', 1, 2, 'b'), ('wvl', 'Work in Progress', 'INR Lakh', 'wip:', LAKH, 2, ''), ('ovd', 'Of which Overdue', 'INR Lakh', balance("SELECT date(invoice_date, '+' || CAST(payment_terms_days + 1 AS INT) || ' day') d, invoice_amount_inr v FROM purchase_orders JOIN suppliers USING(supplier_id) WHERE invoice_date IS NOT NULL AND (payment_date IS NULL OR date(payment_date) > date(invoice_date, '+' || CAST(payment_terms_days AS INT) || ' day'))",
     "SELECT date(payment_date), -invoice_amount_inr FROM purchase_orders JOIN suppliers USING(supplier_id) WHERE date(payment_date) > date(invoice_date, '+' || CAST(payment_terms_days AS INT) || ' day')"), LAKH, 2, ''),
 ('chw', 'WIP', 'INR Lakh', 'change:wvl', 1, 2, ''), ('chf', 'Finished Goods', 'INR Lakh', 'change:sfg', 1, 2, ''),
 *[(f'x{p}', n, 'INR Lakh', per('x.dispatch_date', '-SUM(m.value_inr)', 'inventory_movements m JOIN dispatches x USING(dispatch_line_id)', f"m.movement_type='601 DISPATCH' AND x.product_id='{p}'"), LAKH, 2, '') for p, n in PRODUCT],
 ('Lrv', 'Revenue from Operations', 'INR Lakh', '={dom}+{exp}', 1, 2, 'b'), ('Lch', 'Changes in Inventories of FG & WIP', 'INR Lakh', '={chw}+{chf}', 1, 2, ''), ('Lmt', 'Total Material Cost', 'INR Lakh', '={rm}+{pm}+{Lch}', 1, 2, 'b'), ('Lgm', 'Gross Margin', 'INR Lakh', '={Lrv}-{Lmt}', 1, 2, 'kn'), ('Lgp', 'Gross Margin %', '%', '={Lgm}/{Lrv}*100', 1, 1, 'p'),
 *[(f'L{k}', HEADS[k], 'INR Lakh', f'={{k{k}}}{DONE}', 1, 2, '') for k in FIXED], ('Lpf', 'Power & Fuel', 'INR Lakh', '={pow}+{ful}', 1, 2, ''), ('Lrp', 'Repairs & Maintenance', 'INR Lakh', '={mnt}', 1, 2, ''),
 ('Lox', 'Total Operating Expenses', 'INR Lakh', '={Llab}+{Lpf}+{Lrp}+{Lqlb}+{Lovh}', 1, 2, 'b'), ('Leb', 'EBITDA', 'INR Lakh', '={Lgm}-{Lox}', 1, 2, 'kn'), ('Lep', 'EBITDA %', '%', '={Leb}/{Lrv}*100', 1, 1, 'pn'), ('Lei', 'EBIT', 'INR Lakh', '={Leb}-{Ldep}', 1, 2, 'kn'), ('Liq', 'EBIT %', '%', '={Lei}/{Lrv}*100', 1, 1, 'pn'),
 ('Uqt', 'Tablets Packed', 'Lakh Tab', '={packed}', 1, 2, 'b'), *[(f'U{k}', HEADS[k], 'INR', '={%s}/{packed}*1000' % (f'L{k}' if k in FIXED else k), 1, 1, '') for k in ORDER], ('Utt', 'Total Cost per 1000 Tablets', 'INR', '=' + '+'.join('{U%s}' % k for k in ORDER), 1, 1, 'b'),
 ('pst', 'Purchases at Standard Price', 'INR Lakh', '={std}', 1, 2, ''), ('pac', 'Purchases at Actual Price', 'INR Lakh', '={grv}', 1, 2, ''), ('ppl', 'Price Variance', 'INR Lakh', '={grv}-{std}', 1, 2, 'bo'), ('ppp', 'Price Variance %', '%', '=({grv}/{std}-1)*100', 1, 1, 'po'),
 ('Wfg', 'Finished Goods', 'INR Lakh', '={sfg}', 1, 2, ''), ('Win', 'Total Inventory', 'INR Lakh', '={srm}+{wvl}+{sfg}', 1, 2, 'b'), ('Wpy', 'Trade Payables', 'INR Lakh', '={due}', 1, 2, 'b'), ('Wop', 'Overdue %', '%', '={ovd}/{due}*100', 1, 1, 'p'), ('Wnt', 'Inventory less Payables', 'INR Lakh', '={Win}-{due}', 1, 2, 'k'),
 ('Wid', 'Inventory Days', 'Days', '={Win}/{Lmt}*{days}', 1, 0, ''), ('Wpd', 'Payable Days', 'Days', '={due}/({pur}-{prt})*{days}', 1, 0, ''), ('Wbk', 'Invoices Booked', 'INR Lakh', '={inv}', 1, 2, ''), ('Wpm', 'Payments to Vendors', 'INR Lakh', '={paid}', 1, 2, ''),
 ('Wrc', 'Owed by Customers', 'INR Lakh', '={jar}', 1, 2, 'b'), ('Wrl', 'Of which Late', 'INR Lakh', '={jod}', 1, 2, ''), ('Wrp', 'Late %', '%', '={jod}/{jar}*100', 1, 1, 'p'), ('Wrd', 'Days to Collect', 'Days', '={jar}/{jgr}*{days}', 1, 0, ''), ('Wnw', 'Net Working Capital', 'INR Lakh', '={Win}+{jar}-{due}', 1, 2, 'k'), ('Wcc', 'Cash Cycle', 'Days', '={Wid}+{Wrd}-{Wpd}', 1, 0, 'b')]
LINES = {x[0]: x for x in NEW}
NEW += [('yf', 'Cost Budget In', '', 'raw:', 1, 0, ''), ('sf', 'Sales Budget In', '', 'raw:', 1, 0, ''), *[('y' + k, HEADS[k], 'INR Lakh', 'raw:', 1, 2, '') for k in ORDER], *[('Y' + k, HEADS[k], 'INR Lakh', f'={{y{k}}}/({{yf}}>0)', 1, 2, '') for k in ORDER],
 *[('bq' + p, n, 'Lakh Tab', 'raw:', 1, 2, '') for p, n in PRODUCT], *[('br' + p, n, 'INR Lakh', 'raw:', 1, 2, '') for p, n in PRODUCT], *[('Br' + p, n, 'INR Lakh', f'={{br{p}}}/({{sf}}>0)', 1, 2, '') for p, n in PRODUCT],
 *[('Cb' + p, n, 'INR Lakh', f'={{br{p}}}/({{sf}}>0){DONE}', 1, 2, '') for p, n in PRODUCT], *[('Cr' + p, n, 'INR Lakh', f'={{r{p}}}/({{sf}}>0){DONE}', 1, 2, '') for p, n in PRODUCT], *[('Cv' + p, n, 'INR Lakh', f'=({{t{p}}}-{{bq{p}}})*{{br{p}}}/{{bq{p}}}{DONE}', 1, 2, '') for p, n in PRODUCT],
 *[('G' + k, HEADS[k], 'INR Lakh', 'raw:', 1, 2, '') for k in PLANT], *[('J' + k, HEADS[k], 'INR Lakh', f'={{G{k}}}{DONE}', 1, 2, '') for k in PLANT], *[('H' + k, HEADS[k], 'INR Lakh', f'={{k{k}}}{DONE}', 1, 2, '') for k in PLANT], *[('Q' + k, HEADS[k], 'INR Lakh', f'=({{G{k}}}-{{k{k}}}){DONE}', 1, 2, 'd') for k in PLANT],
 *[(q + 'T', 'Total', 'INR Lakh', '=' + '+'.join(f'{{{q}{k}}}' for k in PLANT), 1, 2, 'b' + ('d' if q == 'Q' else '')) for q in 'JHQ']]
LINES = {x[0]: x for x in NEW}
ACROSS = [
 ('P&L', 'PROFIT & LOSS STATEMENT', [('Revenue', ['dom', 'exp', 'Lrv']), ('Material Cost', ['rm', 'pm', 'Lch', 'Lmt']), ('Margin', ['Lgm', 'Lgp']), ('Operating Expenses', ['Llab', 'Lpf', 'Lrp', 'Lqlb', 'Lovh', 'Lox']), ('Operating Profit', ['Leb', 'Lep', 'Ldep', 'Lei', 'Liq'])]),
 ('Cost Sheet', 'COST SHEET', [('Material Consumption', ['smo', 'pur', 'prt', 'smc', 'con']), ('Changes in Inventories, (Increase) / Decrease', ['chw', 'chf']), ('Cost per 1000 Tablets', ['Uqt'] + [f'U{k}' for k in ORDER] + ['Utt']), ('Purchase Price Variance', ['pst', 'pac', 'ppl', 'ppp'])]),
 ('Working Capital', 'WORKING CAPITAL', [('Inventory', [f's{k}' for k, _ in KIND] + ['wvl', 'Wfg', 'Win']), ('Owed by Customers', ['Wrc', 'Wrl', 'Wrp']), ('Payables', ['Wpy', 'ovd', 'Wop', 'Wbk', 'Wpm']), ('Position', ['Wnt', 'Wnw']), ('Cash Cycle', ['Wid', 'Wrd', 'Wpd', 'Wcc'])]),
 ('Reconciliation', 'LEDGER RECONCILIATION', [('Finance Ledger', ['J' + k for k in PLANT + ['T']]), ('Plant Records', ['H' + k for k in PLANT + ['T']]), ('Difference', ['Q' + k for k in PLANT + ['T']])])]
WEEKS = [('1 - 7', 1, 7), ('8 - 14', 8, 14), ('15 - 21', 15, 21), ('22 - End', 22, 31)]

class Finance(M.Mis):
    FILE = 'Finance_MIS.xlsx'
    # ------------------------------------------------------------ read
    def read(s):
        [M.ITEM.pop(k, None) for k in LINES]; super().read(); M.ITEM.update(LINES); s.opening = set(); s.v['days'] = [1.0] * s.n; s.budgets()
        for k, x in LINES.items():
            how = x[3]
            if how.startswith('wip:'): s.v[k] = s.wip(); s.balance.add(k)
            elif how.startswith('open:'):
                o = float(s.q("SELECT SUM(value_inr) FROM inventory_movements WHERE movement_type='561 OPENING STOCK'")[0][0] or 0) / LAKH; c = [math.fsum(s.v[f's{q}'][i] for q, _ in KIND) for i in range(s.n)]; s.v[k] = [round(o, 6)] + [round(v, 6) for v in c[:-1]]; s.opening.add(k)
            elif how.startswith('change:'): c = s.v[how[7:]]; s.v[k] = [round((c[i - 1] if i else 0.0) - c[i], 6) for i in range(s.n)]
            elif how.startswith('raw:'): pass
            elif how[0] != '=': s.v[k] = s.series(how, x[4], k)
        s.closed = [d.replace(day=1) for d, v in zip(s.days, s.v['me']) if v]; s.pick = getattr(s, 'month', None) or s.closed[-1]
    def budgets(s):
        """Budgets stand on the first day of their month, so an open month already has them. The ledger's own cost stands on the last day."""
        has = {x[0] for x in s.q("SELECT name FROM sqlite_master WHERE type='table'")}; new = lambda: [0.0] * s.n; at = lambda m: (m - FIRST).days; el = {e: k for k, _, e in COSTS}
        for k in ['yf', 'sf'] + ['y' + k for k in ORDER] + ['G' + k for k in PLANT] + [x + p for p, _ in PRODUCT for x in ('bq', 'br')]: s.v[k] = new()
        cost = s.q('SELECT month_start, cost_element, budget_inr FROM cost_budget') if 'cost_budget' in has else []; cost = {(day(m), el[e]): float(b) for m, e, b in cost}; s.approved = dict(cost)
        for m, e, b, a in s.q('SELECT month_start, cost_element, budget_inr, actual_inr FROM monthly_costs'):
            m, k, j = day(m), el[e], at(month_end(day(m))); cost[m, k] = float(b)
            if k in PLANT and j < s.n: s.v['G' + k][j] = round(float(a) / LAKH, 6)
        for (m, k), b in cost.items():
            if 0 <= at(m) < s.n: s.v['y' + k][at(m)] = round(b / LAKH, 6); s.v['yf'][at(m)] = 1.0
        for m, p, q, v in s.q('SELECT month_start, product_id, budget_tablets, budget_revenue_inr FROM sales_budget') if 'sales_budget' in has else []:
            if 0 <= at(day(m)) < s.n: i = at(day(m)); s.v['bq' + p][i] = round(float(q) / LAKH, 6); s.v['br' + p][i] = round(float(v) / LAKH, 6); s.v['sf'][i] = 1.0
    def wip(s):
        """Material in batches that were started and not finished yet: in when it is issued, out when the order is finished."""
        x = [0.0] * s.n
        for a, f, v in s.q("SELECT date(issued_at), (SELECT date(actual_finish) FROM production_orders o WHERE o.production_order_id=b.production_order_id), cost_inr FROM material_consumption JOIN batches b USING(batch_id)"):
            i = (day(a) - FIRST).days; j = (max(day(f), day(a)) - FIRST).days if f else s.n
            if i < s.n: x[max(i, 0)] += v
            if j < s.n: x[max(j, 0)] -= v
        t, out = 0.0, []
        for v in x: t += v; out.append(round(t / LAKH, 6))
        return out
    def value(s, k, a, b):
        if k in s.opening: return '' if a is None or b is None or b < FIRST else s.v[k][(max(a, FIRST) - FIRST).days]
        return super().value(k, a, b)
    def total(s, k, lo, hi):
        s.used.add(k) if k in s.v else None
        if k in s.opening: c = L(s.dc[k]); return f'INDEX(Master!${c}$3:${c}${s.n + 2},{lo}-DATE({FIRST.year},{FIRST.month},{FIRST.day})+1)'
        return super().total(k, lo, hi).replace('Data!', 'Master!')
    def needs(s, ids):
        """The daily columns behind a list of figures."""
        out = []
        for k in ids: out += [k] if k in s.v else s.needs(re.findall(r'\{([^}]+)\}', M.ITEM[k][3]))
        return list(dict.fromkeys(out))

    # ------------------------------------------------------------ periods for the chosen month m: python dates
    def spans(s, m):
        e = min(month_end(m), s.asof); done = [c for c in s.closed if c <= m]; y = month_end(done[-1]) if done and done[-1] >= fy_start(m) else None; cut = lambda a, b: (a, b) if a and b and b >= FIRST and a >= FIRST else (None, None)
        return dict(m=(m, e), ly=cut(back(m, 12), back(e, 12)), ytd=cut(fy_start(m), y), yly=cut(back(fy_start(m), 12), back(y, 12) if y else None))
    def ends(s):
        """The same periods as Excel formulas. They sit once, in hidden rows of the Dashboard."""
        D = 'Dashboard!$E$2'; R = lambda q: f'Master!${q}$3:${q}${s.n + 2}'; f = f'DATE({FIRST.year},{FIRST.month},{FIRST.day})'; ed = lambda x: f'IF({x}=EOMONTH({x},0),EOMONTH({x},-12),EDATE({x},-12))'
        E = f'MIN(EOMONTH({D},0),MAX({R("A")}))'; Y = f'SUMPRODUCT(MAX(({R(L(s.dc["me"]))}=1)*({R("A")}<={E})*{R("A")}))'; FY = f'DATE(YEAR({D})-(MONTH({D})<4),4,1)'
        return dict(m=(D, E), ly=(f'IF(EDATE({D},-12)<{f},"",EDATE({D},-12))', f'IF(EDATE({D},-12)<{f},"",{ed(E)})'), ytd=(f'IF({Y}<{FY},"",{FY})', f'IF({Y}<{FY},"",{Y})'), yly=(f'IF(OR({Y}<{FY},EDATE({FY},-12)<{f}),"",EDATE({FY},-12))', f'IF(OR({Y}<{FY},EDATE({FY},-12)<{f}),"",{ed(Y)})'))

    # ------------------------------------------------------------ write
    def F(s, **k):
        key = tuple(sorted(k.items()))
        if key not in s.f: s.f[key] = s.wb.add_format({**dict(font_name='Calibri', font_size=10, valign='vcenter', border=1, border_color=EDGE), **k})
        return s.f[key]
    def put(s, w, r, c, k, name, lo, hi, a, b, f):
        """One figure from Master between two dates."""
        s.formulas += 1; w.write_formula(r, c, f'=IF({hi}="","",IFERROR({s.total(k, lo, hi)},""))', f, s.value(k, a, b))
    def calc(s, w, r, c, form, val, f): s.formulas += 1; w.write_formula(r, c, f'=IFERROR({form},"")', f, val)
    def build(s, path):
        s.wb = wb = xlsxwriter.Workbook(str(path)); wb.set_properties(dict(title='Monthly Finance MIS', subject='Synthetic data, plant PH01')); s.f = {}; s.formulas = 0; s.used = set(); s.rows = {}
        names = ['Dashboard', 'P&L', 'Budget vs Actual', 'Cost Sheet', 'Product Margin', 'Working Capital', 'Reconciliation', 'Master']; s.w = {n: wb.add_worksheet(n) for n in names}
        ids = [k for _, _, sec in ACROSS for _, l in sec for k in l] + [f'{x}{p}' for p, _ in PRODUCT for x in 'trx'] + [f'c{k}' for k, _ in CUSTOMER] + ORDER + [x + k for k in ORDER for x in 'kz'] + [x + p for p, _ in PRODUCT for x in ('Br', 'Cb', 'Cr', 'Cv')] + ['Y' + k for k in ORDER] + ['me', 'days', 'due', 'jar', 'jod', 'krv', 'kpk']; s.need = s.needs(ids); s.dc = {k: i + 2 for i, k in enumerate(s.need)}
        s.S = s.spans(s.pick); s.dashboard(s.w['Dashboard'])
        for n, title, sec in ACROSS: s.across(s.w[n], n, title, sec)
        s.budget(s.w['Budget vs Actual']); s.products(s.w['Product Margin']); s.chart(s.w['Dashboard']); s.master(s.w['Master']); s.w['Dashboard'].activate(); wb.close()
    def head(s, w, title, last, widths):
        w.hide_gridlines(2); w.set_zoom(90); [w.set_column(i, i, x) for i, x in enumerate(widths)]; band = dict(border=0, bg_color=PURPLE, font_color='#FFFFFF', bold=True); w.set_row(0, 30); w.set_row(1, 20)
        for c in range(last + 1): w.write_blank(0, c, None, s.F(**band)); w.write_blank(1, c, None, s.F(border=0, bg_color=BLACK))
        w.write(0, 0, 'PLANT MIS - ' + title, s.F(**band, font_size=17, indent=1)); b2 = dict(border=0, bg_color=BLACK, font_color='#FFFFFF', bold=True); w.write(1, 0, 'INR Lakh', s.F(**b2, indent=1)); w.write(1, 3, 'Month', s.F(**b2, align='right', indent=1))
        if title.startswith('FINANCE'): w.write_datetime(1, 4, excel(s.pick), s.F(bold=True, bg_color='#FFF2CC', align='center', num_format='mmm-yyyy', font_size=11)); n = len(s.months()); w.data_validation(1, 4, 1, 4, dict(validate='list', source=f'=Master!${L(len(s.need) + 3)}$3:${L(len(s.need) + 3)}${n + 2}'))
        else: w.write_formula(1, 4, '=Dashboard!$E$2', s.F(**b2, align='center', num_format='mmm-yyyy'), serial(s.pick))
        w.set_landscape(); w.set_paper(9); w.fit_to_pages(1, 1); w.set_margins(.3, .3, .4, .5); w.set_footer('&L&8Synthetic data&R&8Page &P of &N')
    def bar(s, w, r, c0, c1, text): w.set_row(r, 19); [w.write_blank(r, c, None, s.F(bg_color=BLACK, border_color=BLACK)) for c in range(c0, c1 + 1)]; w.write(r, c0, text, s.F(bg_color=BLACK, border_color=BLACK, font_color='#FFFFFF', bold=True, font_size=11, indent=1))
    def th(s, w, r, c, text, date=None, nf='mmm-yy', **k):
        f = s.F(bold=True, bg_color=HEAD, font_color='#3B1B58', align='center', text_wrap=True, num_format=nf, **k)
        w.write(r, c, text, f) if date is None else w.write_formula(r, c, text, f, '' if date == '' else serial(date))
    def look(s, look, dec, side=False):
        k = dict(num_format=number(dec), align='right')
        if 'k' in look: k.update(bold=True, bg_color='#DCEBD9')
        elif 'b' in look: k.update(bold=True, bg_color=PALE)
        elif 'p' in look: k.update(italic=True, font_color='#595959')
        if side and 'k' not in look: k.update(bg_color=KEY)
        if 'd' in look: k.update(num_format='[>=0.005]#,##0.00;[<=-0.005]-#,##0.00;"-"')
        return k
    def signs(s, w, r, c0, c1, look):
        q = f'{L(c0)}{r + 1}'
        for t, sign in (('n', '<'), ('o', '>')):
            if t in look: w.conditional_format(r, c0, r, c1, dict(type='formula', criteria=f'=AND(ISNUMBER({q}),{q}{sign}0)', format=s.wb.add_format(dict(font_color='#C00000', bold=True))))
        if 'd' in look: w.conditional_format(r, c0, r, c1, dict(type='formula', criteria=f'=AND(ISNUMBER({q}),ABS({q})>=0.005)', format=s.wb.add_format(dict(font_color='#9C0006', bg_color='#F8CBAD', bold=True))))

    def dashboard(s, w):
        """Blocks in the style of the daily management dashboard: target, periods, actual, run rate against the rate that was needed."""
        s.head(w, 'FINANCE DASHBOARD', 18, [27, 11, 10, 10, 11.5, 10, 12.5, 11, 13.5, 12, 13, 2.5, 25, 11, 11, 11, 13, 13.5, 13.5]); P = s.ends(); order = ['m', 'ly', 'ytd', 'yly']; s.at = {}
        for i, k in enumerate(order): c = 1 + i; s.at[k] = (f'Dashboard!${L(c)}$3', f'Dashboard!${L(c)}$4'); a, b = s.S[k]; w.write_formula(2, c, '=' + P[k][0], None, '' if a is None else serial(a)); w.write_formula(3, c, '=' + P[k][1], None, '' if b is None else serial(b))
        m, e = s.S['m']; wk = []
        for i, (t, x, y) in enumerate(WEEKS):
            c = 5 + i; a = m + dt.timedelta(x - 1); b = min(e, m + dt.timedelta(y - 1)); live = a <= e; w.write_formula(2, c, f'=IF($E$2+{x - 1}>$B$4,"",$E$2+{x - 1})', None, serial(a) if live else ''); w.write_formula(3, c, f'=IF({L(c)}3="","",MIN($B$4,$E$2+{y - 1}))', None, serial(b) if live else ''); wk.append((f'${L(c)}$3', f'${L(c)}$4', a if live else None, b if live else None))
        w.set_row(2, None, None, {'hidden': True}); w.set_row(3, None, None, {'hidden': True}); w.set_row(4, 6); [w.set_row(x, 19) for x in range(5, 45)]; days = (e - m).days + 1; full = (month_end(m) - m).days + 1; N = '($B$4-$B$3+1)'; FULL = 'DAY(EOMONTH($B$3,0))'
        def block(r, title, lines, more):
            """In a month that is still open the budget counts for the days gone. Required Rate is what the days left must bring. more: True when above budget is good."""
            s.bar(w, r, 0, 10, title); r += 1
            for c, t in enumerate(['Particulars', 'Budget'] + [x[0] for x in WEEKS] + ['Month Actual', 'Variance', 'Run Rate / Day', 'Budget Rate', 'Required Rate']): s.th(w, r, c, t)
            r += 1; r0 = r
            for name, base, item, wkly in lines:
                w.write(r, 0, name, s.F(indent=1)); f = s.F(num_format=number(2), align='right'); s.put(w, r, 1, *base, f)
                for i, (lo, hi, a, b) in enumerate(wk): s.put(w, r, 2 + i, wkly, '', lo, hi, a, b, f) if wkly else w.write_blank(r, 2 + i, None, f)
                s.put(w, r, 6, item, '', *s.at['m'], m, e, s.F(num_format=number(2), align='right', bold=True)); r += 1
            w.write(r, 0, 'Total', s.F(bold=True, bg_color=PALE, indent=1)); f = s.F(bold=True, bg_color=PALE, num_format=number(2), align='right')
            for c in range(1, 7):
                v = [s.shown.get((x, c), '') for x in range(r0, r)]; v = [x for x in v if x != '']; s.formulas += 1; s.shown[r, c] = math.fsum(v) if len(v) == r - r0 else ''              # no total where a line is missing, or it would look too low
                w.write_formula(r, c, f'=IF(COUNT({L(c)}{r0 + 1}:{L(c)}{r})<{r - r0},"",SUM({L(c)}{r0 + 1}:{L(c)}{r}))', f, s.shown[r, c])
            for x in range(r0, r + 1):
                t, a = s.shown[x, 1], s.shown[x, 6]; g = dict(bold=True, bg_color=PALE) if x == r else {}; f = s.F(num_format=number(2), align='right', **g); s.calc(w, x, 7, f'G{x + 1}-B{x + 1}*{N}/{FULL}', '' if '' in (t, a) else a - t * days / full, f); s.calc(w, x, 8, f'G{x + 1}/{N}', '' if a == '' else a / days, f); s.calc(w, x, 9, f'B{x + 1}/{FULL}', '' if t == '' else t / full, f); s.calc(w, x, 10, f'IF({N}<{FULL},MAX(0,B{x + 1}-G{x + 1})/({FULL}-{N}),"")', '' if '' in (t, a) or days == full else max(0, t - a) / (full - days), f)
            for good, bg in ((True, '#92D050'), (False, '#F4B183')): w.conditional_format(r0, 6, r, 6, dict(type='formula', criteria=f'=AND(ISNUMBER($H{r0 + 1}),$H{r0 + 1}{(">=" if good else "<") if more else ("<=" if good else ">")}0)', format=s.wb.add_format(dict(bg_color=bg))))
            return r + 2
        s.shown = {}; put = s.put
        def noting(w2, r, c, k, name, lo, hi, a, b, f): put(w2, r, c, k, name, lo, hi, a, b, f); s.shown[r, c] = s.value(k, a, b)
        s.put = noting; ly = s.S['ly']
        r = block(5, 'SALES', [(n, (f'Br{p}', '', *s.at['m'], m, e), f'r{p}', f'r{p}') for p, n in PRODUCT], True)
        r = block(r, 'COST', [(HEADS[k], (f'Y{k}', '', *s.at['m'], m, e), f'aa{k}', k if k not in FIXED else None) for k in ORDER], False); s.put = put; s.left = r
        r = 5; s.bar(w, r, 12, 18, 'PROFITABILITY'); r += 1; s.th(w, r, 12, 'Particulars'); heads = [('Month', 'm'), ('Last Year', 'ly'), ('YTD', 'ytd'), ('YTD Last Year', 'yly')]; [s.th(w, r, 13 + i, t) for i, (t, _) in enumerate(heads)]; s.th(w, r, 17, 'Month Change'); s.th(w, r, 18, 'YTD Change'); r += 1
        for k in ('Lrv', 'Lmt', 'Lgm', 'Lgp', 'Lox', 'Leb', 'Lep', 'Lei', 'Liq'):
            x = LINES[k]; pct = x[2] == '%'; g = s.look(x[6].replace('p', '') if pct else x[6], x[5]); w.write(r, 12, x[1], s.F(**{**g, 'align': 'left', 'indent': 1})); v = []
            for i, (_, p) in enumerate(heads): s.put(w, r, 13 + i, k, '', *s.at[p], *s.S[p], s.F(**g)); v.append(s.value(k, *s.S[p]))
            for c, i, j in ((17, 0, 1), (18, 2, 3)):
                A, B = f'{L(13 + i)}{r + 1}', f'{L(13 + j)}{r + 1}'; ok = v[i] != '' and v[j] not in ('', 0); s.calc(w, r, c, f'{A}-{B}' if pct else f'({A}-{B})/ABS({B})', '' if not ok else v[i] - v[j] if pct else (v[i] - v[j]) / abs(v[j]), s.F(**{**g, 'num_format': '+0.0" pts";-0.0" pts";0.0" pts"' if pct else '+0.0%;-0.0%;0.0%'}))
            s.signs(w, r, 13, 16, 'n'); r += 1
        r += 1; s.bar(w, r, 12, 18, 'WORKING CAPITAL'); r += 1; s.th(w, r, 12, 'Particulars'); [s.th(w, r, 13 + i, t) for i, t in enumerate(['Closing', 'Opening', 'Change', 'Last Year', 'Year Start', 'Change in Year'])]; r += 1; y0 = fy_start(m); op = ('Dashboard!$B$3-1', m - dt.timedelta(1)); ys = ('DATE(YEAR(Dashboard!$B$3)-(MONTH(Dashboard!$B$3)<4),4,1)-1', y0 - dt.timedelta(1))
        for k, n in (('srm', 'Raw & Packing Material'), ('wvl', 'Work in Progress'), ('sfg', 'Finished Goods'), ('Win', 'Total Inventory'), ('jar', 'Owed by Customers'), ('jod', 'Late from Customers'), ('due', 'Trade Payables'), ('ovd', 'Payables Overdue'), ('Wnw', 'Net Working Capital')):
            g = s.look('b' if k in ('Win', 'due', 'jar') else 'k' if k == 'Wnw' else '', 2); f = s.F(**g); w.write(r, 12, n, s.F(**{**g, 'align': 'left', 'indent': 1})); a = s.value(k, m, e); l = s.value(k, *ly); s.put(w, r, 13, k, '', *s.at['m'], m, e, f); s.put(w, r, 16, k, '', *s.at['ly'], *ly, f)
            for c, (q, d) in ((14, op), (17, ys)):
                v = s.value(k, d, d) if d >= FIRST else ''; s.formulas += 1; w.write_formula(r, c, f'=IF({q}<DATE({FIRST.year},{FIRST.month},{FIRST.day}),"",IFERROR({s.total(k, q, "(" + q + ")")},""))', f, v); s.calc(w, r, c + 1, f'IF({L(c)}{r + 1}="","",N{r + 1}-{L(c)}{r + 1})', '' if v == '' else a - v, f)
            r += 1
        s.right = r + 1; w.freeze_panes(5, 0); w.set_selection(1, 4, 1, 4)
    def chart(s, w):
        """Revenue against total cost, month by month, from the P&L sheet."""
        R = s.rows; r = max(s.right, 27); ch = s.wb.add_chart({'type': 'column'}); cats = ["P&L", 4, 7, 4, 18]
        for k, col in (('Lrv', '#5B2C83'), ('Leb', '#92D050')): ch.add_series(dict(name=LINES[k][1].replace(' from Operations', ''), categories=cats, values=["P&L", R['P&L', k], 7, R['P&L', k], 18], fill={'color': col}, border={'none': True}, gap=60, overlap=-5))
        ch.set_title({'name': 'Revenue and EBITDA by Month, INR Lakh', 'name_font': {'name': 'Calibri', 'size': 12, 'color': '#3B1B58'}, 'overlay': False}); ch.set_legend({'position': 'top', 'font': {'name': 'Calibri', 'size': 9}}); ch.set_y_axis({'num_format': '#,##0', 'major_gridlines': {'visible': True, 'line': {'color': '#E5E5E5'}}, 'line': {'none': True}, 'num_font': {'size': 9}}); ch.set_x_axis({'num_format': 'mmm-yy', 'text_axis': True, 'num_font': {'size': 9}, 'label_position': 'low'}); ch.set_chartarea({'border': {'color': EDGE}}); ch.set_size({'width': 655, 'height': 250}); ch.show_na_as_empty_cell()
        w.insert_chart(r - 1, 12, ch, {'x_offset': 2, 'y_offset': 4})
    def across(s, w, n, title, sections):
        """Lines down, months across: month, last year, year to date, last year, then April to March."""
        s.head(w, title, 18, [35, 9, 0.8, 11, 11, 11, 11] + [9.8] * 12); w.set_column(2, 2, 0.8); D = '$E$2'; per4 = [('Month', 'm'), ('Month LY', 'ly'), ('YTD', 'ytd'), ('YTD LY', 'yly')]; w.set_row(3, 18); w.set_row(4, 16); H = {}
        for c, t in ((0, 'Particulars'), (1, 'UOM')): w.merge_range(3, c, 4, c, t, s.F(bold=True, bg_color=HEAD, font_color='#3B1B58', align='center'))
        for i, (t, p) in enumerate(per4): a, b = s.S[p]; s.th(w, 3, 3 + i, t); s.th(w, 4, 3 + i, f'={s.at[p][1]}', b or '', font_size=8); H[3 + i] = (*s.at[p], a, b)
        fy = f'DATE(YEAR({D})-(MONTH({D})<4),4,1)'; w.write_row(5, 7, []); w.set_row(2, 5)
        for i in range(12):
            c = 7 + i; d = back(fy_start(s.pick), -i); live = d <= s.pick; b = min(month_end(d), s.asof) if live else None; w.merge_range(3, c, 4, c, '', s.F(bold=True, bg_color=BLACK, font_color='#FFFFFF', align='center', num_format='mmm-yy')); w.write_formula(3, c, f'=EDATE({fy},{i})', s.F(bold=True, bg_color=HEAD, font_color='#3B1B58', align='center', num_format='mmm-yy'), serial(d)); w.write_formula(4, c, f'={L(c)}4', s.F(font_size=8, bg_color=HEAD, num_format='mmm-yy'), serial(d)); q = L(c)
            w.write_formula(5, c, f'=IF({q}$4>{D},"",{q}$4)', None, serial(d) if live else ''); w.write_formula(6, c, f'=IF({q}$4>{D},"",MIN(EOMONTH({q}$4,0),MAX(Master!$A$3:$A${s.n + 2})))', None, serial(b) if live else ''); H[c] = (f'{q}$6', f'{q}$7', d if live else None, b)
        w.set_row(5, None, None, {'hidden': True}); w.set_row(6, None, None, {'hidden': True}); r = 7
        here = {}; x = r
        for _, ids in sections:
            x += 1
            for k in ids: here[k] = x; x += 1
        for t, ids in sections:
            w.set_row(r, 18); [w.write_blank(r, c, None, s.F(bg_color=HEAD)) for c in range(19)]; w.write(r, 0, t, s.F(bg_color=HEAD, bold=True, font_color='#3B1B58', font_size=11, indent=1)); r += 1
            for k in ids:
                i = M.ITEM[k]; name, unit, how, dec, lk = i[1], i[2], i[3], i[5], i[6] if k in LINES else ''; g = s.look(lk, dec); w.set_row(r, 17); w.write(r, 0, name, s.F(**{**g, 'align': 'left', 'indent': 1})); w.write(r, 1, unit, s.F(**{**g, 'align': 'center', 'font_color': '#595959', 'bold': False})); w.write_blank(r, 2, None, s.F(border=0)); s.rows[n, k] = r
                for c, (lo, hi, a, b) in H.items():
                    e = re.sub(r'\{([^}]+)\}', lambda z: f'{L(c)}{here[z[1]] + 1}' if z[1] in here else s.total(z[1], lo, hi), how[1:]) if how[0] == '=' else s.total(k, lo, hi); s.formulas += 1
                    w.write_formula(r, c, f'=IF({hi}="","",IFERROR({e},""))', s.F(**s.look(lk, dec, c < 7), **({} if c > 6 or 'p' in lk else {'bold': True} if 'bold' not in g else {})), s.value(k, a, b))
                s.signs(w, r, 3, 18, lk); r += 1
        w.freeze_panes(7, 3); w.set_selection(7, 3, 7, 3)
    def budget(s, w):
        """Revenue and cost heads against budget, for the month and the year to date. Only months with a month-end file. Revenue variance is split: volume at the budget price, the rest is price."""
        s.head(w, 'BUDGET VS ACTUAL', 11, [30, 11.5, 11.5, 11.5, 11.5, 12.5, 2, 11.5, 11.5, 11.5, 11.5, 12.5]); w.set_row(2, 5); r = 3
        V = {}
        for c0, t in ((1, 'REVENUE - MONTH'), (7, 'REVENUE - YEAR TO DATE')): s.bar(w, r, c0, c0 + 4, t)
        w.write(r, 0, '', s.F(bg_color=BLACK, border_color=BLACK)); r += 1; w.set_row(r, 20); s.th(w, r, 0, 'Product'); [s.th(w, r, c0 + i, t) for c0 in (1, 7) for i, t in enumerate(['Budget', 'Actual', 'Variance', 'Volume', 'Price'])]; r += 1; r0 = r
        for k, n in PRODUCT + [('T', 'Total Revenue')]:
            tot = k == 'T'; g = dict(bold=True, bg_color=PALE) if tot else {}; w.set_row(r, 18); w.write(r, 0, n, s.F(indent=1, **g)); f = s.F(num_format=number(2), align='right', **g)
            for c0, p in ((1, 'm'), (7, 'ytd')):
                for i, x in ((0, 'Cb'), (1, 'Cr'), (3, 'Cv')):
                    C = L(c0 + i)
                    if tot: v = [V[q, c0 + i] for q, _ in PRODUCT]; V[k, c0 + i] = '' if '' in v else math.fsum(v); s.calc(w, r, c0 + i, f'IF(COUNT({C}{r0 + 1}:{C}{r})<{len(PRODUCT)},"",SUM({C}{r0 + 1}:{C}{r}))', V[k, c0 + i], f)
                    else: V[k, c0 + i] = s.value(x + k, *s.S[p]); s.put(w, r, c0 + i, x + k, '', *s.at[p], *s.S[p], f)
                B, A, Q = (V[k, c0 + i] for i in (0, 1, 3)); no = '' in (B, A, Q); s.calc(w, r, c0 + 2, f'{L(c0 + 1)}{r + 1}-{L(c0)}{r + 1}', '' if no else A - B, f); s.calc(w, r, c0 + 4, f'{L(c0 + 2)}{r + 1}-{L(c0 + 3)}{r + 1}', '' if no else A - B - Q, f)
            r += 1
        for c in (3, 9):
            z = f'{L(c)}{r0 + 1}'
            for sign, bg, fg in (('<', '#F8CBAD', '#9C0006'), ('>', '#C6E0B4', '#375623')): w.conditional_format(r0, c, r - 1, c + 2, dict(type='formula', criteria=f'=AND(ISNUMBER({z}),ROUND({z},2){sign}0)', format=s.wb.add_format(dict(bg_color=bg, font_color=fg))))
        r += 1
        for c0, t, p in ((1, 'COST - MONTH', 'm'), (7, 'COST - YEAR TO DATE', 'ytd')): s.bar(w, r, c0, c0 + 4, t)
        w.write(r, 0, '', s.F(bg_color=BLACK, border_color=BLACK)); r += 1; w.set_row(r, 20); s.th(w, r, 0, 'Cost Head')
        for c0 in (1, 7): [s.th(w, r, c0 + i, t) for i, t in enumerate(['Budget', 'Actual', 'Variance', 'Variance %', '% of Revenue'])]
        r += 1; r0 = r; rev = {p: s.value('krv', *s.S[p]) for p in ('m', 'ytd')}; f = s.F(num_format=number(2), align='right')
        for k in ORDER + ['T']:
            tot = k == 'T'; g = dict(bold=True, bg_color=PALE) if tot else {}; w.set_row(r, 18); w.write(r, 0, 'Total Cost' if tot else HEADS[k], s.F(indent=1, **g))
            for c0, p in ((1, 'm'), (7, 'ytd')):
                lo, hi = s.at[p]; a, b = s.S[p]; f = s.F(num_format=number(2), align='right', **g); q = lambda i: f'{L(c0 + i)}{r + 1}'
                for i, x in ((0, 'zz'), (1, 'aa')):
                    if tot: v = [V[z, c0 + i] for z in ORDER]; V[k, c0 + i] = '' if '' in v else math.fsum(v); s.calc(w, r, c0 + i, f'IF(COUNT({L(c0 + i)}{r0 + 1}:{L(c0 + i)}{r})<{len(ORDER)},"",SUM({L(c0 + i)}{r0 + 1}:{L(c0 + i)}{r}))', V[k, c0 + i], f)
                    else: V[k, c0 + i] = s.value(x + k, a, b); s.put(w, r, c0 + i, x + k, '', lo, hi, a, b, f)
                x, y = V[k, c0], V[k, c0 + 1]; no = '' in (x, y); s.calc(w, r, c0 + 2, f'{q(1)}-{q(0)}', '' if no else y - x, f); s.calc(w, r, c0 + 3, f'({q(1)}/{q(0)}-1)', '' if no or not x else y / x - 1, s.F(num_format='+0.0%;-0.0%;0.0%', align='right', **g)); s.calc(w, r, c0 + 4, f'{q(1)}/{s.total("krv", lo, hi)}', '' if no or not rev[p] else y / rev[p], s.F(num_format='0.0%', align='right', **g))
            r += 1
        for c in (3, 9):
            z = f'{L(c)}{r0 + 1}'
            for sign, bg, fg in (('>', '#F8CBAD', '#9C0006'), ('<', '#C6E0B4', '#375623')): w.conditional_format(r0, c, r - 1, c + 1, dict(type='formula', criteria=f'=AND(ISNUMBER(${z}),ROUND(${z},2){sign}0)', format=s.wb.add_format(dict(bg_color=bg, font_color=fg))))
        w.freeze_panes(3, 1)
    def products(s, w):
        s.head(w, 'PRODUCT MARGIN & CUSTOMER SALES', 15, [29] + [10.8] * 7 + [2] + [10.8] * 7); w.set_row(2, 5); r = 3; T = ['Qty Sold\nLakh Tab', 'Net Sales', 'Rate per\n1000 Tab, INR', 'Material\nCost', 'Margin', 'Margin %', 'Share of\nMargin']
        s.bar(w, r, 0, 7, 'PRODUCT - MONTH'); s.bar(w, r, 9, 15, 'PRODUCT - YEAR TO DATE'); r += 1; w.set_row(r, 32); s.th(w, r, 0, 'Product'); [s.th(w, r, c0 + i, t) for c0 in (1, 9) for i, t in enumerate(T)]; r += 1; r0 = r; rt = r0 + len(PRODUCT); V = {}
        for j, (p, n) in enumerate(PRODUCT + [('T', 'Total')]):
            tot = p == 'T'; g = dict(bold=True, bg_color=PALE) if tot else {}; w.set_row(r, 18); w.write(r, 0, n, s.F(indent=1, **g))
            for c0, z in ((1, 'm'), (9, 'ytd')):
                lo, hi = s.at[z]; a, b = s.S[z]; f = s.F(num_format=number(2), align='right', **g); q = lambda i, x=None: f'{L(c0 + i)}{(r if x is None else x) + 1}'
                for i, x in ((0, 't'), (1, 'r'), (3, 'x')):
                    if tot: v = [V[y, c0 + i] for y in range(r0, r)]; V[r, c0 + i] = '' if '' in v else math.fsum(v); s.calc(w, r, c0 + i, f'IF(COUNT({q(i, r0)}:{q(i, r - 1)})=0,"",SUM({q(i, r0)}:{q(i, r - 1)}))', V[r, c0 + i], f)
                    else: V[r, c0 + i] = s.value(x + p, a, b); s.put(w, r, c0 + i, x + p, '', lo, hi, a, b, f)
                Q, R, X = (V[r, c0 + i] for i in (0, 1, 3)); no = '' in (Q, R, X); mg = '' if no else R - X; allm = '' if a is None else math.fsum(s.value(f'r{y}', a, b) - s.value(f'x{y}', a, b) for y, _ in PRODUCT); s.calc(w, r, c0 + 2, f'{q(1)}/{q(0)}*1000', '' if no or not Q else R / Q * 1000, s.F(num_format=number(0), align='right', **g)); s.calc(w, r, c0 + 4, f'{q(1)}-{q(3)}', mg, f); s.calc(w, r, c0 + 5, f'{q(4)}/{q(1)}', '' if no or not R else mg / R, s.F(num_format='0.0%', align='right', **g)); s.calc(w, r, c0 + 6, f'{q(4)}/{q(4, rt)}', '' if no or not allm else mg / allm, s.F(num_format='0.0%', align='right', **g))
            r += 1
        for c in (6, 14): w.conditional_format(r0, c, rt - 1, c, dict(type='3_color_scale', min_color='#F8CBAD', mid_color='#FFF2CC', max_color='#C6E0B4'))
        r += 1; T = ['Net Sales', 'Last Year', 'Change', 'Share']; s.bar(w, r, 0, 4, 'CUSTOMER - MONTH'); s.bar(w, r, 9, 12, 'CUSTOMER - YEAR TO DATE'); r += 1; w.set_row(r, 20); s.th(w, r, 0, 'Customer'); [s.th(w, r, c0 + i, t) for c0 in (1, 9) for i, t in enumerate(T)]; r += 1; r0 = r; rt = r0 + len(CUSTOMER)
        for k, n in CUSTOMER + [('T', 'Total')]:
            tot = k == 'T'; g = dict(bold=True, bg_color=PALE) if tot else {}; w.set_row(r, 18); w.write(r, 0, n, s.F(indent=1, **g))
            for c0, z, y in ((1, 'm', 'ly'), (9, 'ytd', 'yly')):
                f = s.F(num_format=number(2), align='right', **g); pc = lambda nf: s.F(num_format=nf, align='right', **g)
                for i, u in ((0, z), (1, y)):
                    C = L(c0 + i)
                    if tot: v = [V[x, c0 + i] for x in range(r0, r)]; V[r, c0 + i] = '' if '' in v else math.fsum(v); s.calc(w, r, c0 + i, f'IF(COUNT({C}{r0 + 1}:{C}{r})=0,"",SUM({C}{r0 + 1}:{C}{r}))', V[r, c0 + i], f)
                    else: V[r, c0 + i] = s.value(f'c{k}', *s.S[u]); s.put(w, r, c0 + i, f'c{k}', '', *s.at[u], *s.S[u], f)
                x, l = V[r, c0], V[r, c0 + 1]; tt = '' if s.S[z][0] is None else math.fsum(s.value(f'c{q}', *s.S[z]) for q, _ in CUSTOMER); s.calc(w, r, c0 + 2, f'{L(c0)}{r + 1}/{L(c0 + 1)}{r + 1}-1', '' if x == '' or l in ('', 0) else x / l - 1, pc('+0.0%;-0.0%;0.0%')); s.calc(w, r, c0 + 3, f'{L(c0)}{r + 1}/{L(c0)}{rt + 1}', '' if x == '' or not tt else x / tt, pc('0.0%'))
            r += 1
        for c in (3, 11): w.conditional_format(r0, c, rt, c, dict(type='formula', criteria=f'=AND(ISNUMBER({L(c)}{r0 + 1}),{L(c)}{r0 + 1}<0)', format=s.wb.add_format(dict(font_color='#C00000'))))
        w.freeze_panes(3, 1)
    def master(s, w):
        """Daily figures from the master database. Month-end costs and budgets stand on the last day of their month."""
        nice = {'x5': 'Rejected in Compression', 'x6': 'Rejected in Coating', 'x7': 'Rejected in Packing', 'decided': 'Good Tablets of Decided Batches', 'could': 'Possible Tablets of Decided Batches', 'rftn': 'Batches Right First Time', 'qad': 'Days from Packing to QA Decision', 'qab': 'Batches Decided', 'me': 'Month Closed', 'days': 'Days', 'std': 'Purchases at Standard Price', 'krv': 'Closed Month: Revenue', 'kpk': 'Closed Month: Tablets Packed'}; group = lambda k: 'Budget' if k[0] == 'z' and k[1:] in HEADS else 'Actual, closed month' if k[0] == 'k' and k[1:] in HEADS else 'Budget from day 1' if k[0] == 'y' and k[1:] in HEADS else 'Ledger' if k[0] == 'G' and k[1:] in HEADS else 'Budget quantity' if k[:2] == 'bq' else 'Budget revenue' if k[:2] == 'br' and k[2:] in dict(PRODUCT) else 'Quantity sold' if k[0] == 't' and k[1:] in dict(PRODUCT) else 'Revenue' if k[0] == 'r' and k[1:] in dict(PRODUCT) else 'Material in goods sold' if k[0] == 'x' and k[1:] in dict(PRODUCT) else 'Revenue' if k[0] == 'c' and k[1:] in dict(CUSTOMER) else 'Packed' if k in dict(PRODUCT) else 'Closing stock' if k in [f's{q}' for q, _ in KIND] else 'GRN' if k in [f'g{q}' for q, _ in KIND] else ''
        h = s.F(bold=True, bg_color=HEAD, font_color='#3B1B58', text_wrap=True, align='center'); w.set_row(0, 24); w.write(0, 0, 'MASTER', s.F(border=0, bold=True, font_size=14, font_color=PURPLE)); w.set_row(1, 44); w.write(1, 0, 'Date', h); w.write(1, 1, 'Holiday', h); w.set_column(0, 0, 11.5); w.set_column(1, 1, 8); w.set_column(2, len(s.need) + 1, 12.5); w.set_tab_color(BLACK); d1 = s.F(num_format='dd-mmm-yy', bg_color=PALE); g = s.F(num_format='#,##0.00;-#,##0.00;"-"', align='right')
        for k, c in s.dc.items(): n = nice.get(k) or HEADS.get(k[1:] if k[0] in 'kzyG' else k) or M.ITEM.get(k, ('', k))[1].replace('Less: ', ''); q = group(k); w.write(1, c, (q + ': ' if q else '') + n, h)
        for i, d in enumerate(s.days):
            w.write_datetime(i + 2, 0, excel(d), d1); w.write_number(i + 2, 1, s.off[i], g)
            for k, c in s.dc.items(): w.write_number(i + 2, c, s.v[k][i], g)
        c = len(s.need) + 3; w.write(1, c, 'Months', h); [w.write_datetime(i + 2, c, excel(d), s.F(num_format='mmm-yyyy')) for i, d in enumerate(s.months())]; w.freeze_panes(2, 1)

    # ------------------------------------------------------------ proof
    def proof(s):
        a = s.asof; s.checks(); T = lambda k: s.value(k, FIRST, a); one = lambda sql, *x: float(s.q(sql, *x)[0][0] or 0); d1 = (a + dt.timedelta(1)).isoformat()
        def add(name, x, y, tol=.01): s.check.append((name, x, y, x - y, abs(x - y) <= tol))
        add('Materials: opening + purchases - returns - closing against issues', T('con'), T('rm') + T('pm')); add('WIP against orders in process', T('wvl'), one("SELECT SUM(cost_inr) FROM material_consumption JOIN batches b USING(batch_id) JOIN production_orders o ON o.production_order_id=b.production_order_id WHERE issued_at<?1 AND (o.actual_finish IS NULL OR o.actual_finish>=?1)", d1) / LAKH)
        add('Overdue payables against invoice list', T('ovd'), one("SELECT SUM(invoice_amount_inr) FROM purchase_orders JOIN suppliers USING(supplier_id) WHERE julianday(date(invoice_date))+payment_terms_days<julianday(?1) AND (payment_date IS NULL OR payment_date>=?2)", a.isoformat(), d1) / LAKH); add('Material in goods sold against dispatches', math.fsum(T(f'x{p}') for p, _ in PRODUCT), one("SELECT -SUM(value_inr) FROM inventory_movements WHERE movement_type='601 DISPATCH' AND posted_at<?", d1) / LAKH)
        c = (FIRST, month_end(s.closed[-1])); add('Revenue - EBIT against cost file and stock change', s.value('Lrv', *c) - s.value('Lei', *c), one('SELECT SUM(CAST(actual_inr AS REAL)) FROM monthly_costs WHERE date(month_start)<=?', s.closed[-1].isoformat()) / LAKH - s.value('wvl', *c) - s.value('sfg', *c)); add('Budget against month-end file', math.fsum(s.value('zz' + k, *c) for k in ORDER), one('SELECT SUM(CAST(budget_inr AS REAL)) FROM monthly_costs WHERE date(month_start)<=?', s.closed[-1].isoformat()) / LAKH)
        both = [(m, k) for m, k in s.approved if m in s.closed]
        if both: add('Budget in month-end file against approved budget', math.fsum(s.v['y' + k][(m - FIRST).days] for m, k in both), math.fsum(s.approved[q] for q in both) / LAKH)
    def run(s):
        t = time.time(); s.dir.mkdir(exist_ok=True); lock = s.dir / f'~${s.FILE}'; st = lambda **k: (s.dir / 'finance_status.json').write_text(json.dumps(dict(at=f'{s.now():%Y-%m-%d %H:%M:%S}', **k), indent=1), encoding='utf-8')
        if lock.exists() and time.time() - lock.stat().st_mtime < 86400: st(result='WAITING', message=f'{s.FILE} is open in Excel'); return f'{s.FILE} is open in Excel, so it was left alone. Close it and the next run makes it again'
        try:
            s.read(); s.proof(); p = s.dir / f'building_{s.FILE}'; s.build(p)
            with zipfile.ZipFile(p) as z:
                if z.testzip() or p.stat().st_size < 50000: raise RuntimeError('the new file is not whole')
            (s.dir / 'archive').mkdir(exist_ok=True); shutil.copyfile(p, s.dir / 'archive' / f'Finance_MIS_{s.asof:%Y-%m}.xlsx'); os.replace(p, s.dir / s.FILE)
        except Exception as e: st(result='FAILED', message=f'{type(e).__name__}: {e}'[:300]); raise
        finally:
            if getattr(s, 'db', None): s.db.close()
        bad = [c[0] for c in s.check if not c[4]]; st(result='CHECK FAILED' if bad else 'OK', message='; '.join(bad)[:300], data_until=s.asof.isoformat(), last_closed_month=f'{s.closed[-1]:%Y-%m}', checks=[dict(check=c[0], file=round(c[1], 4), second_way=round(c[2], 4), passed=c[4]) for c in s.check])
        return f'{s.FILE} for {s.pick:%b %Y}. {len(s.check) - len(bad)} of {len(s.check)} checks passed' + (f" (FAILED: {'; '.join(bad)})" if bad else '') + f', {s.formulas:,} figures, {time.time() - t:.1f} s'
    def status(s): p = s.dir / 'finance_status.json'; return json.dumps(json.loads(p.read_text()), indent=1) if p.exists() else 'not made yet'
for k in ORDER: LINES['zz' + k] = ('zz' + k, HEADS[k], 'INR Lakh', f'={{z{k}}}{DONE}', 1, 2, ''); LINES['aa' + k] = ('aa' + k, HEADS[k], 'INR Lakh', f'={{k{k}}}{DONE}' if k in FIXED else f'={{{k}}}', 1, 2, '')
def main(a=None):
    p = argparse.ArgumentParser(); p.add_argument('--home', default=str(M.HOME)); p.add_argument('--now'); p.add_argument('cmd', choices=['run', 'status']); a = p.parse_args(a); m = Finance(a.home, dt.datetime.fromisoformat(a.now) if a.now else None)
    try: print('Finance:', m.run() if a.cmd == 'run' else m.status()); return 0
    except Exception as e: print(f'FINANCE FAILED ({type(e).__name__}: {e}). The old file is still there', file=sys.stderr); return 1
if __name__ == '__main__': sys.exit(main())
