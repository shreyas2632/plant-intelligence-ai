#!/usr/bin/env python3
"""Makes the Power BI project 10_powerbi/: one data model and six pages, as text files (PBIP: TMDL and PBIR) that Power BI Desktop opens.

  python3 code/powerbi_build.py                              the project; the data folder is a parameter that you set once in Power BI
  python3 code/powerbi_build.py --folder "C:\\PlantPH01\\data"     with your own data folder
  python3 code/powerbi_build.py --folder https://...            data kept in OneDrive or SharePoint, so Power BI online can refresh it without your computer

Run it only to change the design. The daily numbers come from code/powerbi.py. Everything on the pages is listed below: MEASURES, then PAGES.
"""
import argparse, json, re, shutil, tempfile, uuid
from pathlib import Path
import mis as M, powerbi as P, figures as G
NAVY, BLUE, SKY, GREEN, RED, GREY, INK, EDGE, PAGE, AMBER = '#1F3864', '#2F5597', '#9DB7E0', '#2E7D32', '#C0392B', '#6B7280', '#1F2937', '#D9E0EA', '#F3F6FB', '#C77700'
RELATIONS = [(t, k, d, k) for d, k, ts in (
    ('Date', 'Date', ['Production Plan', 'Packing', 'Machine Hours', 'Machine Stops', 'Maintenance', 'Preventive Maintenance', 'Batch Decisions', 'Deviations', 'Lab Tests', 'Sales', 'Sales Budget', 'Purchase Orders', 'Goods Receipts', 'Closing Balances', 'Profit and Loss']),
    ('Product', 'Product ID', ['Production Plan', 'Packing', 'Batch Decisions', 'Sales', 'Sales Budget']), ('Machine', 'Machine ID', ['Packing', 'Machine Hours', 'Machine Stops', 'Maintenance', 'Preventive Maintenance', 'Machine Risk']),
    ('Customer', 'Customer ID', ['Sales']), ('Supplier', 'Supplier ID', ['Purchase Orders', 'Goods Receipts', 'Unpaid Invoices']), ('Material', 'Material ID', ['Purchase Orders', 'Goods Receipts', 'Material Outlook'])) for t in ts] + [('Periods', 'Date', 'Date', 'Date')]
SORT = {('Date', 'Month'): 'Month No', ('Date', 'Weekday'): 'Weekday No', ('Periods', 'Period'): 'Period No', ('Machine', 'Stage'): 'Stage No', ('Deviations', 'Severity'): 'Severity No', ('Profit and Loss', 'Head'): 'Head No', ('Statement Lines', 'Line'): 'Line No', ('Targets', 'Figure'): 'Figure No', ('Closing Balances', 'Balance'): 'Balance No', ('Unpaid Invoices', 'Age'): 'Age No'}

# ---------------------------------------------------------------------------------------- measures: folder > name, format, DAX. Money in INR lakh.
L_, P1, N0, N1, TX = '#,##0.0', '0.0%', '#,##0', '#,##0.0', None
def target(f): return f'CALCULATE(MAX(Targets[Target]), Targets[Figure] = "{f}")'
def tint(x, goal, good=1): return f'IF(ISBLANK({x}) || ISBLANK({goal}), "{GREY}", IF({x} {">=" if good > 0 else "<="} {goal}, "{GREEN}", "{RED}"))'
def versus(x, b): return f'IF(ISBLANK({x}) || ISBLANK({b}), "No budget for this period", FORMAT(ABS(DIVIDE({x} - {b}, ABS({b}))), "0.0%") & IF({x} >= {b}, " above", " below") & " budget")'
MEASURES = [
 ('Finance', [
  ('Net Sales', L_, "DIVIDE(SUM(Sales[Revenue INR]), 100000)"),
  ('Net Sales Budget', L_, "VAR DaysShown = COUNTROWS('Date')\nVAR DaysBudgeted = DISTINCTCOUNT('Sales Budget'[Date])\nRETURN IF(DaysBudgeted >= DaysShown, DIVIDE(SUM('Sales Budget'[Budget INR]), 100000))"),
  ('Tablets Sold', L_, "DIVIDE(SUM(Sales[Tablets]), 100000)"),
  ('Statement Rows', N0, "COUNTROWS('Profit and Loss')"),
  ('Budgeted Rows', N0, "CALCULATE(COUNTROWS('Profit and Loss'), 'Profit and Loss'[Budget INR] > 0)"),
  ('Profit Actual', L_, "DIVIDE(SUMX('Profit and Loss', 'Profit and Loss'[Sign] * 'Profit and Loss'[Actual INR]), 100000)"),
  ('Profit Budget', L_, "IF([Budgeted Rows] = [Statement Rows], DIVIDE(SUMX('Profit and Loss', 'Profit and Loss'[Sign] * 'Profit and Loss'[Budget INR]), 100000))"),
  ('Effect on Profit', L_, "IF(NOT ISBLANK([Profit Budget]), [Profit Actual] - [Profit Budget])"),
  ('Revenue', L_, "CALCULATE([Profit Actual], 'Profit and Loss'[Group] = \"Revenue\")"),
  ('Material Cost', L_, "-CALCULATE([Profit Actual], 'Profit and Loss'[Group] = \"Material Cost\")"),
  ('Gross Margin', L_, "CALCULATE([Profit Actual], 'Profit and Loss'[Group] IN {\"Revenue\", \"Material Cost\"})"),
  ('Operating Expenses', L_, "-CALCULATE([Profit Actual], 'Profit and Loss'[Group] = \"Operating Expenses\")"),
  ('Operating Expenses Budget', L_, "-CALCULATE([Profit Budget], 'Profit and Loss'[Group] = \"Operating Expenses\")"),
  ('EBITDA', L_, "CALCULATE([Profit Actual], 'Profit and Loss'[Group] <> \"Depreciation\")"),
  ('EBITDA Budget', L_, "CALCULATE([Profit Budget], 'Profit and Loss'[Group] <> \"Depreciation\")"),
  ('EBITDA %', P1, "DIVIDE([EBITDA], [Revenue])"),
  ('EBITDA % Budget', P1, "DIVIDE([EBITDA Budget], CALCULATE([Profit Budget], 'Profit and Loss'[Group] = \"Revenue\"))"),
  ('Gross Margin %', P1, "DIVIDE([Gross Margin], [Revenue])"),
  ('EBIT', L_, "[Profit Actual]"),
  ('Expenses per 1000 Tablets', N1, "DIVIDE([Operating Expenses], CALCULATE([Tablets Packed], 'Date'[Month Closed] = \"Yes\")) * 1000"),
  ('Statement Actual', L_, "VAR Line = SELECTEDVALUE('Statement Lines'[Line])\nRETURN SWITCH(Line, \"Net Sales\", [Revenue], \"Material Cost\", [Material Cost], \"Gross Margin\", [Gross Margin], \"Total Operating Expenses\", [Operating Expenses], \"EBITDA\", [EBITDA], \"EBIT\", [EBIT], -CALCULATE([Profit Actual], 'Profit and Loss'[Head] = Line))"),
  ('Statement Budget', L_, "VAR Line = SELECTEDVALUE('Statement Lines'[Line])\nRETURN SWITCH(Line, \"Net Sales\", CALCULATE([Profit Budget], 'Profit and Loss'[Group] = \"Revenue\"), \"Material Cost\", -CALCULATE([Profit Budget], 'Profit and Loss'[Group] = \"Material Cost\"), \"Gross Margin\", CALCULATE([Profit Budget], 'Profit and Loss'[Group] IN {\"Revenue\", \"Material Cost\"}), \"Total Operating Expenses\", [Operating Expenses Budget], \"EBITDA\", [EBITDA Budget], \"EBIT\", [Profit Budget], -CALCULATE([Profit Budget], 'Profit and Loss'[Head] = Line))"),
  ('Statement Difference', L_, "IF(NOT ISBLANK([Statement Budget]), [Statement Actual] - [Statement Budget])"),
  ('Statement % of Sales', P1, "DIVIDE([Statement Actual], [Revenue])"),
  ('Statement Colour', TX, "VAR Line = SELECTEDVALUE('Statement Lines'[Line])\nVAR Better = IF(Line IN {\"Net Sales\", \"Gross Margin\", \"EBITDA\", \"EBIT\"}, 1, -1)\nRETURN IF([Statement Difference] * Better >= 0, \"" + GREEN + "\", \"" + RED + "\")"),
  ('Expense Actual', L_, "CALCULATE(-[Profit Actual], 'Profit and Loss'[Group] = \"Operating Expenses\")"),
  ('Expense Budget', L_, "CALCULATE(-[Profit Budget], 'Profit and Loss'[Group] = \"Operating Expenses\")")]),
 ('Operations', [
  ('Tablets Packed', L_, "DIVIDE(SUM(Packing[Tablets Packed]), 100000)"),
  ('Production Plan Tablets', L_, "DIVIDE(SUM('Production Plan'[Tablets]), 100000)"),
  ('Plan Achieved', P1, "DIVIDE([Tablets Packed], [Production Plan Tablets])"),
  ('OEE', P1, "VAR Made = SUM('Machine Hours'[Tablets Made])\nVAR Availability = DIVIDE(SUM('Machine Hours'[Running Hours]), SUM('Machine Hours'[Worked Hours]))\nVAR Speed = MIN(1, DIVIDE(Made, SUM('Machine Hours'[Tablets Possible])))\nVAR Quality = DIVIDE(SUM('Machine Hours'[Tablets Good]), Made)\nRETURN IF(Made > 0, Availability * Speed * Quality)"),
  ('Availability', P1, "DIVIDE(SUM('Machine Hours'[Running Hours]), SUM('Machine Hours'[Worked Hours]))"),
  ('Compression OEE', P1, "CALCULATE([OEE], Machine[Stage] = \"Compression\")"),
  ('Packing OEE', P1, "CALCULATE([OEE], Machine[Stage] = \"Packaging\")"),
  ('Stop Hours', N1, "SUM('Machine Stops'[Hours])"),
  ('Breakdown Hours', N1, "CALCULATE([Stop Hours], 'Machine Stops'[Stop Type] = \"Breakdown\", Machine[Stage] <> \"Utility\")"),
  ('Breakdowns', N0, "CALCULATE(SUM('Machine Stops'[Stops]), 'Machine Stops'[Stop Type] = \"Breakdown\", Machine[Stage] <> \"Utility\")"),
  ('Hours to Repair', N1, "DIVIDE([Breakdown Hours], [Breakdowns])"),
  ('Maintenance Cost', L_, "DIVIDE(SUM(Maintenance[Cost INR]), 100000)"),
  ('PM Compliance', P1, "DIVIDE(SUM('Preventive Maintenance'[Jobs on Time]), SUM('Preventive Maintenance'[Jobs Due]))"),
  ('Failure Risk 7 Days', '0%', "MAX('Machine Risk'[Risk 7 Days])"),
  ('Usual Risk', '0%', "MAX('Machine Risk'[Usual Risk])"),
  ('Days since Service', N0, "MAX('Machine Risk'[Days since Service])")]),
 ('Quality', [
  ('Batches Decided', N0, "COUNTROWS('Batch Decisions')"),
  ('Batches Rejected', N0, "COUNTROWS(FILTER('Batch Decisions', 'Batch Decisions'[Decision] = \"Rejected\")) + 0"),
  ('Batch Rejection', P1, "DIVIDE([Batches Rejected], [Batches Decided])"),
  ('Right First Time', P1, "DIVIDE(SUM('Batch Decisions'[Right First Time]), [Batches Decided])"),
  ('Batch Yield', P1, "DIVIDE(SUM('Batch Decisions'[Packed Tablets]), SUM('Batch Decisions'[Theoretical Tablets]))"),
  ('Days to Release', N1, "AVERAGE('Batch Decisions'[Days to Release])"),
  ('Rejected Batch Cost', L_, "DIVIDE(CALCULATE(SUM('Batch Decisions'[Material Cost INR]), 'Batch Decisions'[Decision] = \"Rejected\"), 100000)"),
  ('Deviations Raised', N0, "SUM(Deviations[Deviations])"),
  ('OOS Results', N0, "SUM('Lab Tests'[OOS])"),
  ('Open Deviations', N0, "VAR LastDay = MAX('Date'[Date])\nRETURN CALCULATE(SUM('Closing Balances'[Value]), 'Date'[Date] = LastDay, 'Closing Balances'[Balance Group] = \"Open Deviations\")")]),
 ('Supply Chain', [
  ('Purchase Value', L_, "DIVIDE(SUM('Purchase Orders'[Order Value INR]), 100000)"),
  ('Goods Received', L_, "DIVIDE(SUM('Goods Receipts'[Received Value INR]), 100000)"),
  ('Deliveries', N0, "COUNTROWS('Goods Receipts')"),
  ('Late Deliveries', N0, "[Deliveries] - SUM('Goods Receipts'[On Time])"),
  ('Supplier On-Time', P1, "DIVIDE(SUM('Goods Receipts'[On Time]), [Deliveries])"),
  ('Average Days Late', N1, "AVERAGE('Goods Receipts'[Days Late])"),
  ('Price over Standard', P1, "DIVIDE(SUM('Goods Receipts'[Received Value INR]), SUM('Goods Receipts'[Value at Standard INR])) - IF([Deliveries] > 0, 1)"),
  ('Paid over Standard', L_, "DIVIDE(SUM('Goods Receipts'[Received Value INR]) - SUM('Goods Receipts'[Value at Standard INR]), 100000)"),
  ('Inventory', L_, "VAR LastDay = MAX('Date'[Date])\nRETURN DIVIDE(CALCULATE(SUM('Closing Balances'[Value]), 'Date'[Date] = LastDay, 'Closing Balances'[Balance Group] = \"Stock\"), 100000)"),
  ('Payables', L_, "VAR LastDay = MAX('Date'[Date])\nRETURN DIVIDE(CALCULATE(SUM('Closing Balances'[Value]), 'Date'[Date] = LastDay, 'Closing Balances'[Balance Group] = \"Payables\"), 100000)"),
  ('Payables Overdue', L_, "VAR LastDay = MAX('Date'[Date])\nRETURN DIVIDE(CALCULATE(SUM('Closing Balances'[Value]), 'Date'[Date] = LastDay, 'Closing Balances'[Balance Group] = \"Overdue\"), 100000)"),
  ('Unpaid Today', L_, "DIVIDE(SUM('Unpaid Invoices'[Invoice INR]), 100000)"),
  ('Days of Stock Left', N0, "MAX('Material Outlook'[Days Left])"),
  ('Stock-out Risk', '0%', "MAX('Material Outlook'[Risk])"),
  ('Stock Value Today', L_, "DIVIDE(SUM('Material Outlook'[Stock Value INR]), 100000)"),
  ('Materials under 14 Days', N0, "COUNTROWS(FILTER('Material Outlook', 'Material Outlook'[Days Left] < 14)) + 0")]),
 ('Scorecard', [
  ('Scorecard Actual', TX, "VAR Figure = SELECTEDVALUE(Targets[Figure])\nVAR Actual = [Scorecard Value]\nRETURN IF(ISBLANK(Actual), \"-\", IF(SELECTEDVALUE(Targets[Unit]) = \"%\", FORMAT(Actual, \"0.0%\"), FORMAT(Actual, \"0.0\")))"),
  ('Scorecard Value', TX, "SWITCH(SELECTEDVALUE(Targets[Figure]), " + ', '.join(f'"{g[0]}", [{g[0]}]' for g in P.GOALS) + ")"),
  ('Scorecard Target', TX, "IF(SELECTEDVALUE(Targets[Unit]) = \"%\", FORMAT(MAX(Targets[Target]), \"0.0%\"), FORMAT(MAX(Targets[Target]), \"0.0\"))"),
  ('Scorecard Colour', TX, f"VAR Gap = ([Scorecard Value] - MAX(Targets[Target])) * MAX(Targets[Better])\nRETURN IF(ISBLANK([Scorecard Value]), \"{GREY}\", IF(Gap >= 0, \"{GREEN}\", \"{RED}\"))")]),
 ('Words and Colours', [
  ('Net Sales Note', TX, versus('[Net Sales]', '[Net Sales Budget]')), ('Net Sales Colour', TX, tint('[Net Sales]', '[Net Sales Budget]')),
  ('EBITDA Note', TX, 'IF(ISBLANK([EBITDA]), "Month not closed yet", ' + versus('[EBITDA]', '[EBITDA Budget]') + ')'), ('EBITDA Colour', TX, tint('[EBITDA]', '[EBITDA Budget]')),
  ('EBITDA % Note', TX, 'IF(ISBLANK([EBITDA % Budget]), "No budget for this period", "Budget " & FORMAT([EBITDA % Budget], "0.0%"))'), ('EBITDA % Colour', TX, tint('[EBITDA %]', '[EBITDA % Budget]')),
  ('Gross Margin % Note', TX, 'IF(ISBLANK([Gross Margin %]), "Month not closed yet", "Gross margin " & FORMAT([Gross Margin], "#,##0.0") & " lakh")'),
  ('Operating Expenses Note', TX, 'IF(ISBLANK([Operating Expenses]), "Month not closed yet", ' + versus('[Operating Expenses]', '[Operating Expenses Budget]') + ')'), ('Operating Expenses Colour', TX, tint('[Operating Expenses]', '[Operating Expenses Budget]', -1)),
  ('Tablets Packed Note', TX, 'IF(ISBLANK([Plan Achieved]), "No plan", FORMAT([Plan Achieved], "0.0%") & " of plan")'), ('Tablets Packed Colour', TX, tint('[Plan Achieved]', target('Plan Achieved'))),
  *[x for f, u, _, g in P.GOALS if f in ('Batch Yield', 'Batch Rejection', 'Right First Time', 'Compression OEE', 'Packing OEE', 'PM Compliance', 'Supplier On-Time', 'Price over Standard') for x in ((f'{f} Note', TX, f'"Target " & FORMAT({target(f)}, "0%")'), (f'{f} Colour', TX, tint(f'[{f}]', target(f), g)))],
  ('Breakdown Note', TX, 'FORMAT([Breakdowns], "0") & " breakdowns"'), ('Purchase Note', TX, 'FORMAT([Goods Received], "#,##0.0") & " lakh received"'), ('Inventory Note', TX, '"At the end of the period"'),
  ('Availability Note', TX, '"Running time in time worked"'), ('Maintenance Note', TX, 'FORMAT(SUM(Maintenance[Jobs]), "#,##0") & " jobs finished"'), ('Rejected Note', TX, 'FORMAT([Batches Rejected], "0") & " of " & FORMAT([Batches Decided], "#,##0") & " batches"'), ('Late Note', TX, 'FORMAT([Late Deliveries], "0") & " of " & FORMAT([Deliveries], "#,##0") & " late"'), ('Paid Note', TX, 'FORMAT([Price over Standard], "0.0%") & " over standard"'),
  ('Payables Note', TX, 'FORMAT([Payables Overdue], "#,##0.0") & " lakh overdue"'), ('Payables Colour', TX, f'IF([Payables Overdue] > 0, "{RED}", "{GREEN}")'), ('Plain Colour', TX, f'"{GREY}"'),
  ('Executive Headline', TX, "VAR Gap = [EBITDA] - [EBITDA Budget]\nVAR Worst = MAXX(TOPN(1, FILTER(VALUES('Profit and Loss'[Head]), 'Profit and Loss'[Head] <> \"Depreciation\"), [Effect on Profit], ASC), 'Profit and Loss'[Head])\nRETURN SWITCH(TRUE(), ISBLANK([EBITDA]), \"This month is not closed yet, so profit is not shown.\", ISBLANK([EBITDA Budget]), \"EBITDA was INR \" & FORMAT([EBITDA], \"#,##0.0\") & \" lakh, \" & FORMAT([EBITDA %], \"0.0%\") & \" of sales.\", \"EBITDA was INR \" & FORMAT([EBITDA], \"#,##0.0\") & \" lakh, \" & FORMAT(ABS(Gap), \"#,##0.0\") & IF(Gap < 0, \" below budget. Biggest gap: \" & Worst & \".\", \" above budget.\"))"),
  ('Operations Headline', TX, "VAR Goal = " + target('Compression OEE') + "\nVAR Worst = MAXX(TOPN(1, VALUES('Machine Stops'[Stop Type]), CALCULATE([Stop Hours], Machine[Stage] = \"Compression\"), DESC), 'Machine Stops'[Stop Type])\nVAR Lost = CALCULATE([Stop Hours], Machine[Stage] = \"Compression\", 'Machine Stops'[Stop Type] = Worst)\nRETURN \"Compression OEE was \" & FORMAT([Compression OEE], \"0.0%\") & \" against a target of \" & FORMAT(Goal, \"0%\") & \". \" & Worst & \" took \" & FORMAT(Lost, \"#,##0\") & \" press hours.\""),
  ('Supply Headline', TX, "VAR Goal = " + target('Supplier On-Time') + "\nVAR Low = [Materials under 14 Days]\nRETURN FORMAT([Supplier On-Time], \"0%\") & \" of deliveries were on time against a target of \" & FORMAT(Goal, \"0%\") & \". \" & IF(Low = 0, \"No material has less than 14 days of stock.\", IF(Low = 1, \"1 material has\", FORMAT(Low, \"0\") & \" materials have\") & \" less than 14 days of stock today.\")"),
  ('Footer', TX, "\"Synthetic data, plant PH01.  Data until \" & FORMAT(MAX(About[Data Until]), \"dd mmm yyyy\") & \".  Money in INR lakh, tablets in lakh.\"")])]
ALL = {n: (f, d, g) for g, ms in MEASURES for n, f, d in ms}
MEANING = {**{x['pbi']: x['meaning'] for x in G.FIGURES.values() if x['pbi']}, **{n: f'The budget for {n[:-7]}, shown when every day of the period has one.' for n in G.MORE_PBI if n.endswith(' Budget')}}          # shown when the mouse rests on a measure; the words come from the one list of figures
COL = {('Machine Stops', 'Hours'): '#,##0.0', ('Batch Decisions', 'Days to Release'): '0.0', ('Batch Decisions', 'Packed Tablets'): '#,##0'}

# ---------------------------------------------------------------------------------------- pages. m: measure, c: column
def m(n, label=None): return ('m', n, label or n)
def c(t, n, label=None): return ('c', t, n, label or n)
MONTH = c('Date', 'Month'); TREND = [('Date', 'Trend Month', ['Yes'])]; K = 6; GAP = 10; X0 = 16; W0 = 1248
def kpi(i, title, value, note, colour='Plain Colour'): w = (W0 - GAP * (K - 1)) / K; return dict(kind='kpi', x=X0 + i * (w + GAP), y=100, w=w, h=86, title=title, value=value, note=note, colour=colour)
def box(kind, x, y, w, h, title, **k): return dict(kind=kind, x=x, y=y, w=w, h=h, title=title, **k)
T1, H1 = 196, 238; T2 = T1 + H1 + GAP; H2 = 240; HALF = (W0 - GAP) / 2; THIRD = (W0 - 2 * GAP) / 3; x2 = lambda i: X0 + i * (HALF + GAP); x3 = lambda i: X0 + i * (THIRD + GAP)
PAGES = [
 dict(id='executive', name='Executive', head='Executive Dashboard', line='Executive Headline', items=[
  kpi(0, 'Net Sales', 'Net Sales', 'Net Sales Note', 'Net Sales Colour'), kpi(1, 'EBITDA', 'EBITDA', 'EBITDA Note', 'EBITDA Colour'), kpi(2, 'EBITDA %', 'EBITDA %', 'EBITDA % Note', 'EBITDA % Colour'), kpi(3, 'Tablets Packed', 'Tablets Packed', 'Tablets Packed Note', 'Tablets Packed Colour'), kpi(4, 'Batch Rejection', 'Batch Rejection', 'Batch Rejection Note', 'Batch Rejection Colour'), kpi(5, 'Supplier On-Time', 'Supplier On-Time', 'Supplier On-Time Note', 'Supplier On-Time Colour'),
  box('clusteredColumnChart', X0, T1, 730, H1, 'Net Sales and EBITDA by Month', cat=MONTH, ys=[m('Net Sales'), m('EBITDA')], colors=[SKY, NAVY], filters=TREND + [('Date', 'Month Closed', ['Yes'])], fixed=True),
  box('waterfallChart', X0 + 740, T1, W0 - 740, H1, 'What Moved EBITDA from Budget', cat=c('Profit and Loss', 'Head'), ys=[m('Effect on Profit')], nofilter=[('Profit and Loss', 'Head', ['Depreciation'])]),
  box('clusteredBarChart', x3(0), T2, THIRD, H2, 'Net Sales by Product', cat=c('Product', 'Product'), ys=[m('Net Sales', 'Actual'), m('Net Sales Budget', 'Budget')], colors=[BLUE, '#C9D3E3'], order='Net Sales'),
  box('clusteredBarChart', x3(1), T2, THIRD, H2, 'Net Sales by Customer', cat=c('Customer', 'Customer'), ys=[m('Net Sales')], colors=[BLUE], order='Net Sales'),
  box('tableEx', x3(2), T2, THIRD, H2, 'Plant against Target', cols=[c('Targets', 'Figure'), m('Scorecard Actual', 'Actual'), m('Scorecard Target', 'Target')], widths=[190, 95, 95], paint={'Scorecard Actual': 'Scorecard Colour'}, nofilter=[('Targets', 'Figure', ['Plan Achieved', 'Batch Rejection', 'Supplier On-Time'])])]),
 dict(id='finance', name='Finance', head='Finance Detail', line='Executive Headline', items=[
  kpi(0, 'Net Sales', 'Net Sales', 'Net Sales Note', 'Net Sales Colour'), kpi(1, 'Gross Margin %', 'Gross Margin %', 'Gross Margin % Note'), kpi(2, 'Operating Expenses', 'Operating Expenses', 'Operating Expenses Note', 'Operating Expenses Colour'), kpi(3, 'EBITDA', 'EBITDA', 'EBITDA Note', 'EBITDA Colour'), kpi(4, 'EBITDA %', 'EBITDA %', 'EBITDA % Note', 'EBITDA % Colour'), kpi(5, 'Payables', 'Payables', 'Payables Note', 'Payables Colour'),
  box('tableEx', X0, T1, HALF, H1 + GAP + H2, 'Profit Statement, INR Lakh', cols=[c('Statement Lines', 'Line'), m('Statement Actual', 'Actual'), m('Statement Budget', 'Budget'), m('Statement Difference', 'Difference'), m('Statement % of Sales', '% of Sales')], widths=[210, 95, 95, 95, 95], paint={'Statement Difference': 'Statement Colour'}, size=11, row=5),
  box('clusteredBarChart', x2(1), T1, HALF, H1, 'Operating Expenses against Budget', cat=c('Profit and Loss', 'Head'), ys=[m('Expense Actual', 'Actual'), m('Expense Budget', 'Budget')], colors=[BLUE, '#C9D3E3'], order='Expense Actual', filters=[('Profit and Loss', 'Group', ['Operating Expenses'])]),
  box('lineChart', x2(1), T2, HALF, H2, 'Operating Expenses per 1000 Tablets, INR', cat=MONTH, ys=[m('Expenses per 1000 Tablets')], colors=[NAVY], filters=TREND + [('Date', 'Month Closed', ['Yes'])], fixed=True, labels=True)]),
 dict(id='operations', name='Operations', head='Operations & Quality Dashboard', line='Operations Headline', items=[
  kpi(0, 'Tablets Packed', 'Tablets Packed', 'Tablets Packed Note', 'Tablets Packed Colour'), kpi(1, 'Compression OEE', 'Compression OEE', 'Compression OEE Note', 'Compression OEE Colour'), kpi(2, 'Packing OEE', 'Packing OEE', 'Packing OEE Note', 'Packing OEE Colour'), kpi(3, 'Breakdown Hours', 'Breakdown Hours', 'Breakdown Note'), kpi(4, 'Batch Yield', 'Batch Yield', 'Batch Yield Note', 'Batch Yield Colour'), kpi(5, 'Right First Time', 'Right First Time', 'Right First Time Note', 'Right First Time Colour'),
  box('lineChart', x3(0), T1, THIRD, H1, 'OEE by Month', cat=MONTH, ys=[m('Compression OEE', 'Compression'), m('Packing OEE', 'Packing')], colors=[NAVY, '#E08A1E'], filters=TREND, fixed=True),
  box('clusteredBarChart', x3(1), T1, THIRD, H1, 'OEE by Machine', cat=c('Machine', 'Machine'), ys=[m('OEE')], colors=[BLUE], order='OEE'),
  box('barChart', x3(2), T1, THIRD, H1, 'Stop Hours by Machine', cat=c('Machine', 'Machine'), ys=[m('Stop Hours')], series=c('Machine Stops', 'Stop Type'), colors={'Breakdown': RED, 'Changeover & Cleaning': BLUE, 'PM': '#A9B4C4', 'Short Stops': '#F0B45A'}, order='Stop Hours', filters=[('Machine', 'Stage', ['Compression', 'Packaging'])]),
  box('clusteredBarChart', x3(0), T2, THIRD, H2, 'Tablets Packed against Plan, Lakh', cat=c('Product', 'Product'), ys=[m('Tablets Packed', 'Packed'), m('Production Plan Tablets', 'Plan')], colors=[BLUE, '#C9D3E3'], order='Tablets Packed'),
  box('barChart', x3(1), T2, THIRD, H2, 'Deviations by Root Cause', cat=c('Deviations', 'Root Cause'), ys=[m('Deviations Raised')], series=c('Deviations', 'Severity'), colors={'Critical': RED, 'Major': '#F0B45A', 'Minor': SKY}, order='Deviations Raised'),
  box('tableEx', x3(2), T2, THIRD, H2, 'Chance of a Breakdown in the Next 7 Days', cols=[c('Machine', 'Machine'), c('Machine', 'Stage'), m('Failure Risk 7 Days', 'Next 7 Days'), m('Usual Risk', 'Usual')], widths=[90, 110, 100, 80], shade={'Failure Risk 7 Days': ('#FFFFFF', '#F1948A')}, order='Failure Risk 7 Days')]),
 dict(id='machines', name='Machines', head='Machines & Batches Detail', line='Operations Headline', slicer=('Machine', 'Stage'), items=[
  kpi(0, 'Availability', 'Availability', 'Availability Note'), kpi(1, 'Hours to Repair', 'Hours to Repair', 'Breakdown Note'), kpi(2, 'PM Compliance', 'PM Compliance', 'PM Compliance Note', 'PM Compliance Colour'), kpi(3, 'Maintenance Cost', 'Maintenance Cost', 'Maintenance Note'), kpi(4, 'Batch Rejection', 'Batch Rejection', 'Batch Rejection Note', 'Batch Rejection Colour'), kpi(5, 'Material in Rejected Batches', 'Rejected Batch Cost', 'Rejected Note'),
  box('pivotTable', X0, T1, 800, H1, 'OEE by Machine and Month', rows=[c('Machine', 'Machine')], columns=[MONTH], cols=[m('OEE')], shade={'OEE': ('#F8C9C4', '#FFF6DD', '#A9D8B0')}, filters=TREND, fixed=True, size=9, row=5, widths=[80, 58]),
  box('columnChart', X0 + 810, T1, W0 - 810, H1, 'Deviations by Month', cat=MONTH, ys=[m('Deviations Raised')], series=c('Deviations', 'Severity'), colors={'Critical': RED, 'Major': '#F0B45A', 'Minor': SKY}, filters=TREND, fixed=True),
  box('tableEx', X0, T2, 620, H2, 'Machines', cols=[c('Machine', 'Machine'), c('Machine', 'Stage'), m('Breakdowns'), m('Breakdown Hours', 'Breakdown Hr'), m('Stop Hours', 'Stop Hr'), m('PM Compliance', 'PM on Time'), m('Maintenance Cost', 'Cost Lakh')], widths=[70, 100, 85, 105, 80, 80, 72], bars={'Breakdown Hours': '#F1B0A8'}, order='Breakdown Hours', nofilter=[('Machine', 'Stage', ['Utility'])]),
  box('tableEx', X0 + 630, T2, W0 - 630, H2, 'Rejected Batches', cols=[c('Batch Decisions', 'Batch'), c('Product', 'Product'), c('Batch Decisions', 'Reason'), m('Rejected Batch Cost', 'Material Lakh')], widths=[80, 165, 250, 95], order='Rejected Batch Cost', filters=[('Batch Decisions', 'Decision', ['Rejected'])])]),
 dict(id='supply', name='Supply Chain', head='Supply Chain & Procurement Dashboard', line='Supply Headline', items=[
  kpi(0, 'Purchase Value', 'Purchase Value', 'Purchase Note'), kpi(1, 'Supplier On-Time', 'Supplier On-Time', 'Supplier On-Time Note', 'Supplier On-Time Colour'), kpi(2, 'Price over Standard', 'Price over Standard', 'Price over Standard Note', 'Price over Standard Colour'), kpi(3, 'Inventory', 'Inventory', 'Inventory Note'), kpi(4, 'Payables', 'Payables', 'Payables Note', 'Payables Colour'), kpi(5, 'Materials under 14 Days', 'Materials under 14 Days', 'Today Note'),
  box('clusteredBarChart', x3(0), T1, THIRD, H1, 'Late Deliveries by Supplier', cat=c('Supplier', 'Supplier'), ys=[m('Deliveries'), m('Late Deliveries', 'Late')], colors=['#C9D3E3', RED], order='Late Deliveries'),
  box('clusteredBarChart', x3(1), T1, THIRD, H1, 'Paid over Standard Price, INR Lakh', cat=c('Supplier', 'Supplier'), ys=[m('Paid over Standard')], colors=[BLUE], order='Paid over Standard'),
  box('columnChart', x3(2), T1, THIRD, H1, 'Closing Inventory by Month', cat=MONTH, ys=[m('Inventory')], series=c('Closing Balances', 'Balance'), colors={'Raw Material': NAVY, 'Packing': SKY, 'WIP': '#F0B45A', 'Finished Goods': '#5FA777'}, filters=TREND + [('Closing Balances', 'Balance Group', ['Stock'])], fixed=True),
  box('tableEx', X0, T2, 730, H2, 'Materials That Can Run Out First, Today', cols=[c('Material', 'Material'), c('Material', 'Material Type', 'Type'), m('Days of Stock Left', 'Days Left'), m('Stock-out Risk', 'Risk'), c('Material Outlook', 'Action')], widths=[220, 130, 80, 70, 200], shade={'Stock-out Risk': ('#FFFFFF', '#F1948A')}, order='Days of Stock Left', up=True),
  box('columnChart', X0 + 740, T2, W0 - 740, H2, 'Purchase Value by Month', cat=MONTH, ys=[m('Purchase Value')], series=c('Material', 'Material Type'), colors={'API': NAVY, 'Excipients': SKY, 'Coating Material': '#F0B45A', 'Packing Material': '#5FA777'}, filters=TREND, fixed=True)]),
 dict(id='suppliers', name='Suppliers', head='Suppliers & Stock Detail', line='Supply Headline', slicer=('Supplier', 'Category'), items=[
  kpi(0, 'Deliveries', 'Deliveries', 'Purchase Note'), kpi(1, 'Average Days Late', 'Average Days Late', 'Late Note'), kpi(2, 'Supplier On-Time', 'Supplier On-Time', 'Supplier On-Time Note', 'Supplier On-Time Colour'), kpi(3, 'Paid over Standard', 'Paid over Standard', 'Paid Note'), kpi(4, 'Unpaid Today', 'Unpaid Today', 'Today Note'), kpi(5, 'Materials under 14 Days', 'Materials under 14 Days', 'Today Note'),
  box('tableEx', X0, T1, 800, H1, 'Supplier Scorecard', cols=[c('Supplier', 'Supplier'), c('Supplier', 'Category'), m('Purchase Value', 'Ordered Lakh'), m('Deliveries'), m('Supplier On-Time', 'On Time'), m('Average Days Late', 'Days Late'), m('Price over Standard', 'Over Standard')], widths=[185, 125, 100, 80, 80, 80, 105], shade={'Price over Standard': ('#FFFFFF', '#F1948A'), 'Supplier On-Time': ('#F8C9C4', '#FFF6DD', '#A9D8B0')}, order='Purchase Value'),
  box('barChart', X0 + 810, T1, W0 - 810, H1, 'Unpaid Invoices Today, INR Lakh', cat=c('Supplier', 'Supplier'), ys=[m('Unpaid Today')], series=c('Unpaid Invoices', 'Age'), colors={'Not due': SKY, '1 to 15 days late': '#F0B45A', 'Over 15 days late': RED}, order='Unpaid Today', fixed=True),
  box('tableEx', X0, T2, 800, H2, 'Stock Today', cols=[c('Material', 'Material'), c('Material', 'Material Type', 'Type'), m('Stock Value Today', 'Value Lakh'), m('Days of Stock Left', 'Days Left'), m('Stock-out Risk', 'Risk'), c('Material Outlook', 'Action')], widths=[200, 125, 85, 80, 65, 200], bars={'Stock Value Today': '#B9CBE8'}, order='Stock Value Today'),
  box('lineChart', X0 + 810, T2, W0 - 810, H2, 'Supplier On-Time by Month', cat=MONTH, ys=[m('Supplier On-Time')], colors=[NAVY], filters=TREND, fixed=True)])]
MEASURES[-1][1].append(('Today Note', TX, '"Today, " & FORMAT(MAX(About[Data Until]), "dd mmm yyyy")')); ALL['Today Note'] = (TX, MEASURES[-1][1][-1][2], 'Words and Colours')

# ---------------------------------------------------------------------------------------- the model as TMDL
KIND = {'text': ('string', 'type text'), 'whole': ('int64', 'Int64.Type'), 'number': ('double', 'type number'), 'date': ('dateTime', 'type date')}
Q = lambda n: n if re.fullmatch(r'\w+', n) else f"'{n}'"
tag = lambda *a: str(uuid.uuid5(uuid.NAMESPACE_URL, 'plant-ph01/' + '/'.join(a)))
def source(t, cols, web):
    """The query of one table: read the CSV, use the first row as headings, set the kinds."""
    file = f'Web.Contents(DataFolder, [RelativePath = "{t}.csv"])' if web else f'File.Contents(DataFolder & "\\{t}.csv")'; kinds = ', '.join(f'{{"{n}", {KIND[k][1]}}}' for n, k in cols)
    return ['let', f'    Source = Csv.Document({file}, [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]),', '    Headings = Table.PromoteHeaders(Source, [PromoteAllScalars = true]),', f'    Typed = Table.TransformColumnTypes(Headings, {{{kinds}}}, "en-US")', 'in', '    Typed']
def model(out, T, folder):
    web = folder.lower().startswith('http'); d = out / 'definition'; (d / 'tables').mkdir(parents=True); w = lambda p, x: (d / p).write_text('\n'.join(x) + '\n', encoding='utf-8')
    keys = {(a, b) for a, b, _, _ in RELATIONS} | {(a, b) for _, _, a, b in RELATIONS}; helper = {(t, x) for (t, _), x in SORT.items()}
    w('database.tmdl', ['database', '\tcompatibilityLevel: 1567']); names = list(T) + ['Key Measures']
    w('model.tmdl', ['model Model', '\tculture: en-GB', '\tdefaultPowerBIDataSourceVersion: powerBI_V3', '\tdiscourageImplicitMeasures', '\tsourceQueryCulture: en-GB', '\tdataAccessOptions', '\t\tlegacyRedirects', '\t\treturnErrorValuesAsNull', '', 'annotation __PBI_TimeIntelligenceEnabled = 0', ''] + [f'ref table {Q(n)}' for n in names])
    w('expressions.tmdl', ['/// The folder that holds the CSV files made by code/powerbi.py', f'expression DataFolder = "{folder}" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]', f'\tlineageTag: {tag("DataFolder")}', '', '\tannotation PBI_ResultType = Text'])
    for t, (cols, _) in T.items():
        x = [f'table {Q(t)}'] + (['\tdataCategory: Time'] if t == 'Date' else []) + [f'\tlineageTag: {tag(t)}', '']
        for n, k in cols:
            x += [f'\tcolumn {Q(n)}', f'\t\tdataType: {KIND[k][0]}'] + (['\t\tisKey'] if (t, n) == ('Date', 'Date') else []) + (['\t\tisHidden'] if (n.endswith(' ID') or (t, n) in helper or n == 'Date' and t != 'Date' or t in ('Statement Lines', 'Periods') and n.endswith(' No')) else [])
            x += [f'\t\tformatString: {COL.get((t, n)) or {"date": "dd mmm yyyy", "whole": "0", "number": "#,##0.00"}[k]}'] if k != 'text' else []
            x += [f'\t\tlineageTag: {tag(t, n)}', '\t\tsummarizeBy: none', f'\t\tsourceColumn: {n}'] + ([f'\t\tsortByColumn: {Q(SORT[t, n])}'] if (t, n) in SORT else []) + ['']
        x += [f'\tpartition {Q(t)} = m', '\t\tmode: import', '\t\tsource ='] + ['\t\t\t\t' + y for y in source(t, cols, web)]; w(f'tables/{t}.tmdl', x)
    x = ["table 'Key Measures'", f'\tlineageTag: {tag("Key Measures")}', '']
    for g, ms in MEASURES:
        for n, f, dax in ms:
            y = dax.split('\n'); x += [f'\t/// {MEANING[n]}'] if n in MEANING else []; x += ([f'\tmeasure {Q(n)} = {dax}'] if len(y) == 1 else [f'\tmeasure {Q(n)} ='] + ['\t\t\t' + z for z in y]) + ([f'\t\tformatString: {f}'] if f else []) + [f'\t\tdisplayFolder: {g}', f'\t\tlineageTag: {tag("m", n)}', '']
    x += ['\tcolumn Blank', '\t\tdataType: string', '\t\tisHidden', f'\t\tlineageTag: {tag("m", "Blank col")}', '\t\tsummarizeBy: none', '\t\tsourceColumn: Blank', '', "\tpartition 'Key Measures' = m", '\t\tmode: import', '\t\tsource = #table(type table [Blank = text], {})']; w('tables/Key Measures.tmdl', x); x = []
    for a, b, e, f in RELATIONS: x += [f'relationship {tag("r", a, b)}'] + (['\tcrossFilteringBehavior: bothDirections'] if a == 'Periods' else []) + [f'\tfromColumn: {Q(a)}.{Q(b)}', f'\ttoColumn: {Q(e)}.{Q(f)}', '']
    w('relationships.tmdl', x); (out / 'definition.pbism').write_text(json.dumps({'$schema': 'https://developer.microsoft.com/json-schemas/fabric/item/semanticModel/definitionProperties/1.0.0/schema.json', 'version': '4.2', 'settings': {}}, indent=2))
    platform(out, 'SemanticModel')
def platform(out, kind): (out / '.platform').write_text(json.dumps({'$schema': 'https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json', 'metadata': {'type': kind, 'displayName': 'Plant PH01 Dashboards'}, 'config': {'version': '2.0', 'logicalId': tag(kind)}}, indent=2))

# ---------------------------------------------------------------------------------------- the report as PBIR
S_ = 'https://developer.microsoft.com/json-schemas/fabric/item/report/definition/'
lit = lambda v: {'expr': {'Literal': {'Value': 'true' if v is True else 'false' if v is False else f"'{v}'" if isinstance(v, str) else f'{v}D'}}}
fill = lambda x: {'solid': {'color': lit(x)}}
meas = lambda n: {'Measure': {'Expression': {'SourceRef': {'Entity': 'Key Measures'}}, 'Property': n}}
colm = lambda t, n, src=None: {'Column': {'Expression': {'SourceRef': {'Source': src} if src else {'Entity': t}}, 'Property': n}}
obj = lambda **k: [{'properties': k}]
def field(f): return (meas(f[1]), f'Key Measures.{f[1]}', f[1], f[2]) if f[0] == 'm' else (colm(f[1], f[2]), f'{f[1]}.{f[2]}', f[2], f[3])
def role(fs): return {'projections': [{'field': a, 'queryRef': b, 'nativeQueryRef': n, **({'displayName': l} if l != n else {}), **({'active': True} if a.get('Column') else {})} for a, b, n, l in map(field, fs)]}
def condition(t, n, values, no=False): x = {'In': {'Expressions': [colm(t, n, 's')], 'Values': [[{'Literal': {'Value': f"'{v}'"}}] for v in values]}}; return {'Version': 2, 'From': [{'Name': 's', 'Entity': t, 'Type': 0}], 'Where': [{'Condition': {'Not': {'Expression': x}} if no else x}]}
def filters(v): return [{'name': tag(v['id'], 'f', t, n)[:20].replace('-', ''), 'field': colm(t, n), 'type': 'Categorical', 'filter': condition(t, n, z, no), 'howCreated': 'User'} for no, fs in ((False, v.get('filters', [])), (True, v.get('nofilter', []))) for t, n, z in fs]
def frame(title=None, border=True, size=11, background='#FFFFFF', pad=None):
    return dict(title=obj(show=lit(bool(title)), **(dict(text=lit(title), fontSize=lit(size), bold=lit(True), fontColor=fill(INK), fontFamily=lit('Segoe UI')) if title else {})), background=obj(show=lit(bool(background)), **(dict(color=fill(background), transparency=lit(0)) if background else {})), border=obj(show=lit(border), **(dict(color=fill(EDGE), radius=lit(6), width=lit(1)) if border else {})), visualHeader=obj(show=lit(False)), dropShadow=obj(show=lit(False)), **({} if border and pad is None else dict(padding=obj(top=lit(0 if pad is None else 4), left=lit(4), right=lit(4), bottom=lit(pad or 0)))))
def visual(id_, x, y, w, h, z, kind, query=None, objects=None, box_=None, sort=None, flt=None, sync=None, how=None, alt=None):
    v = {'visualType': kind, **({'query': {'queryState': query, **({'sortDefinition': {'sort': sort, 'isDefaultSort': False}} if sort else {})}} if query else {}), 'objects': objects or {}, 'visualContainerObjects': box_ or {}, 'drillFilterOtherVisuals': True}
    if alt: v['visualContainerObjects']['general'] = obj(altText=lit(alt))
    if sync: v['syncGroup'] = dict(groupName=sync, fieldChanges=True, filterChanges=True)
    return {'$schema': S_ + 'visualContainer/2.1.0/schema.json', 'name': id_, 'position': dict(x=round(x, 1), y=round(y, 1), z=z, width=round(w, 1), height=round(h, 1), tabOrder=z), 'visual': v, **({'filterConfig': {'filters': flt}} if flt else {})}
paint = lambda n: {'solid': {'color': {'expr': meas(n)}}}
def shade(n, cs): stop = lambda q: {'color': {'Literal': {'Value': f"'{q}'"}}}; g = dict(zip(('min', 'max') if len(cs) == 2 else ('min', 'mid', 'max'), map(stop, cs))); g['nullColoringStrategy'] = {'strategy': {'Literal': {'Value': "'noColor'"}}}; return {'solid': {'color': {'expr': {'FillRule': {'Input': meas(n), 'FillRule': {f'linearGradient{len(cs)}': g}}}}}}
def draw(v, z):
    """One item of PAGES as one or two visuals."""
    i, k = v['id'], v['kind']; at = (v['x'], v['y'], v['w'], v['h']); text = dict(fontSize=lit(9), labelColor=fill('#4B5563'), fontFamily=lit('Segoe UI')); measure_axis = dict(show=lit(False), gridlineShow=lit(False), showAxisTitle=lit(False), start=lit(0)); cat_axis = dict(show=lit(True), showAxisTitle=lit(False), gridlineShow=lit(False), **text)
    if k == 'kpi':
        x, y, w, h = at; return [visual(i, x, y, w, h, z, 'card', {'Values': role([m(v['value'])])}, dict(labels=obj(fontSize=lit(22), bold=lit(True), color=fill(NAVY), labelDisplayUnits=lit(1), fontFamily=lit('Segoe UI')), categoryLabels=obj(show=lit(False))), frame(v['title'], size=10, pad=24), alt=v['title']),
                visual(i + 'n', x + 6, y + h - 26, w - 12, 22, z + 1, 'card', {'Values': role([m(v['note'])])}, dict(labels=obj(fontSize=lit(9), color=paint(v['colour']), fontFamily=lit('Segoe UI')), categoryLabels=obj(show=lit(False)), wordWrap=obj(show=lit(False))), frame(None, False, background=None), alt=v['note'])]
    sort = None; up = v.get('up'); fs = filters(v); b = frame(v['title'])
    if v.get('order'): sort = [{'field': meas(v['order']), 'direction': 'Ascending' if up else 'Descending'}]
    if k in ('tableEx', 'pivotTable'):
        size = v.get('size', 10); o = dict(grid=obj(gridHorizontal=lit(True), gridHorizontalColor=fill('#E5EAF1'), gridVertical=lit(False), rowPadding=lit(v.get('row', 2)), outlineColor=fill('#FFFFFF'), textSize=lit(size)), columnHeaders=obj(fontSize=lit(size), bold=lit(True), fontColor=fill(NAVY), backColor=fill('#EAF0F9'), autoSizeColumnWidth=lit(False)), values=[{'properties': dict(fontSize=lit(size), fontColorPrimary=fill(INK), fontColorSecondary=fill(INK), backColorPrimary=fill('#FFFFFF'), backColorSecondary=fill('#FFFFFF'))}], columnWidth=[])
        for f, wd in zip(v['cols'] if k == 'tableEx' else [v['rows'][0], v['cols'][0]], v['widths']): o['columnWidth'].append({'properties': {'value': lit(wd)}, 'selector': {'metadata': field(f)[1]}})
        for n, q in v.get('paint', {}).items(): o['values'].append({'properties': dict(fontColor=paint(q)), 'selector': {'data': [{'dataViewWildcard': {'matchingOption': 1}}], 'metadata': f'Key Measures.{n}'}})
        for n, q in v.get('shade', {}).items(): o['values'].append({'properties': dict(backColor=shade(n, q)), 'selector': {'data': [{'dataViewWildcard': {'matchingOption': 1}}], 'metadata': f'Key Measures.{n}'}})
        if v.get('bars'): o['columnFormatting'] = [{'properties': {'dataBars': dict(positiveColor=fill(q), negativeColor=fill(RED), axisColor=fill('#FFFFFF'), reverseDirection=lit(False), hideText=lit(False))}, 'selector': {'metadata': f'Key Measures.{n}'}} for n, q in v['bars'].items()]
        if k == 'tableEx': o['total'] = obj(totals=lit(False)); q = {'Values': role(v['cols'])}
        else: o['subTotals'] = obj(rowSubtotals=lit(False), columnSubtotals=lit(False)); o['rowHeaders'] = obj(fontSize=lit(size), fontColor=fill(INK)); q = {'Rows': role(v['rows']), 'Columns': role(v['columns']), 'Values': role(v['cols'])}
        if not sort and k == 'tableEx': f = v['cols'][0]; sort = [{'field': field(f)[0], 'direction': 'Ascending'}]
        return [visual(i, *at, z, k, q, o, b, sort, fs, alt=v['title'])]
    q = {'Category': role([v['cat']]), 'Y': role(v['ys'])}; bar = 'bar' in k.lower(); o = dict(categoryAxis=obj(**cat_axis), valueAxis=obj(**measure_axis), labels=obj(show=lit(True), fontSize=lit(8), color=fill('#374151'), labelDisplayUnits=lit(1), fontFamily=lit('Segoe UI')), legend=obj(show=lit(len(v['ys']) > 1 or 'series' in v), position=lit('Top'), fontSize=lit(9), labelColor=fill('#4B5563'), showTitle=lit(False)))
    if 'series' in v: q['Series'] = role([v['series']]); t, n = v['series'][1:3]; o['dataPoint'] = [{'properties': {'fill': fill(h)}, 'selector': {'data': [{'scopeId': {'Comparison': {'ComparisonKind': 0, 'Left': colm(t, n), 'Right': {'Literal': {'Value': f"'{s}'"}}}}}]}} for s, h in v['colors'].items()]
    elif k == 'waterfallChart': o['sentimentColors'] = obj(increaseFill=fill(GREEN), decreaseFill=fill(RED), totalFill=fill(NAVY)); del o['valueAxis'][0]['properties']['start']; o['legend'] = obj(show=lit(False))
    else: o['dataPoint'] = [{'properties': {'fill': fill(h)}, 'selector': {'metadata': field(f)[1]}} for f, h in zip(v['ys'], v['colors'])]
    if k == 'lineChart' and len(v['ys']) > 1: o['labels'][0]['properties']['labelPrecision'] = {'expr': {'Literal': {'Value': '0L'}}}
    if k == 'lineChart': o['lineStyles'] = obj(strokeWidth=lit(2), showMarker=lit(True), markerSize=lit(5)); del o['valueAxis'][0]['properties']['start']
    if 'series' in v and k in ('barChart', 'columnChart'): o['labels'] = obj(show=lit(False)); o['totals'] = obj(show=lit(True), fontSize=lit(8), color=fill('#374151'), labelDisplayUnits=lit(1))
    if not sort: sort = [{'field': field(v['cat'])[0], 'direction': 'Ascending'}]
    return [visual(i, *at, z, k, q, o, b, sort, fs, alt=v['title'])]
def slicer(i, x, y, w, t, n, z, pick=None, sync=None):
    g = {'general': obj(filter={'filter': condition(t, n, [pick])})} if pick else {}
    return visual(i, x, y, w, 30, z, 'slicer', {'Values': role([c(t, n)])}, dict(data=obj(mode=lit('Dropdown')), selection=obj(singleSelect=lit(bool(pick)), strictSingleSelect=lit(bool(pick))), header=obj(show=lit(False)), items=obj(textSize=lit(10), fontColor=fill(INK), background=fill('#FFFFFF')), **g), frame(None), flt=None, sync=sync, alt=n)
def report(out):
    d = out / 'definition'; j = lambda p, x: ((d / p).parent.mkdir(parents=True, exist_ok=True), (d / p).write_text(json.dumps(x, indent=2, ensure_ascii=False), encoding='utf-8')); n = 0
    j('version.json', {'$schema': S_ + 'versionMetadata/1.0.0/schema.json', 'version': '2.0.0'}); j('pages/pages.json', {'$schema': S_ + 'pagesMetadata/1.0.0/schema.json', 'pageOrder': [p['id'] for p in PAGES], 'activePageName': PAGES[0]['id']})
    j('report.json', {'$schema': S_ + 'report/2.0.0/schema.json', 'themeCollection': {'baseTheme': {'name': 'CY24SU10', 'reportVersionAtImport': '5.61', 'type': 'SharedResources'}, 'customTheme': {'name': 'PlantTheme.json', 'reportVersionAtImport': '5.61', 'type': 'RegisteredResources'}}, 'resourcePackages': [{'name': 'RegisteredResources', 'type': 'RegisteredResources', 'items': [{'name': 'PlantTheme.json', 'path': 'PlantTheme.json', 'type': 'CustomTheme'}]}], 'settings': {'useStylableVisualContainerHeader': True, 'defaultDrillFilterOtherVisuals': True, 'useEnhancedTooltips': True}})
    r = out / 'StaticResources' / 'RegisteredResources'; r.mkdir(parents=True); (r / 'PlantTheme.json').write_text(json.dumps(dict(name='Plant PH01', dataColors=[BLUE, SKY, '#5FA777', '#F0B45A', NAVY, RED, '#A9B4C4', '#7F6BB3'], background='#FFFFFF', foreground=INK, tableAccent=BLUE, good=GREEN, neutral='#F0B45A', bad=RED, maximum=NAVY, center='#9DB7E0', minimum='#EAF0F9', textClasses=dict(label=dict(fontFace='Segoe UI', fontSize=9, color='#374151'), title=dict(fontFace='Segoe UI Semibold', fontSize=11, color=INK), callout=dict(fontFace='Segoe UI Semibold', fontSize=22, color=NAVY))), indent=2))
    for p in PAGES:
        vs = []; z = 0
        def put(*x):
            for q in x: j(f"pages/{p['id']}/visuals/{q['name']}/visual.json", q); vs.append(q['name'])
        words = lambda t, size, color, bold: dict(general=[{'properties': {'paragraphs': [{'textRuns': [{'value': t, 'textStyle': dict(fontFamily='Segoe UI', fontSize=f'{size}pt', color=color, **({'fontWeight': 'bold'} if bold else {}))}]}]}}])
        put(visual('band', 0, 0, 1280, 48, 0, 'shape', None, dict(shape=obj(tileShape=lit('rectangle')), fill=[{'properties': dict(show=lit(True))}, {'properties': dict(fillColor=fill('#FFFFFF')), 'selector': {'id': 'default'}}], outline=obj(show=lit(False))), frame(None, False, background=None)), visual('heading', 12, 5, 470, 40, 1, 'textbox', None, words(p['head'], 17, NAVY, True), frame(None, False, background=None)))
        for a, t in enumerate(PAGES):
            on = t is p; w = 124; put(visual(f'go{t["id"]}', 1264 - (len(PAGES) - a) * (w + 4) + 4, 10, w, 28, 5 + a, 'actionButton', None, dict(icon=[{'properties': dict(shapeType=lit('blank'), show=lit(False)), 'selector': {'id': 'default'}}], text=[{'properties': dict(show=lit(True))}, {'properties': dict(text=lit(t['name']), fontSize=lit(10), bold=lit(on), fontColor=fill('#FFFFFF' if on else NAVY), horizontalAlignment=lit('center')), 'selector': {'id': 'default'}}], fill=[{'properties': dict(show=lit(True))}, {'properties': dict(fillColor=fill(NAVY if on else '#E6ECF6'), transparency=lit(0)), 'selector': {'id': 'default'}}], outline=obj(show=lit(False))), {**frame(None, False, background=None), 'visualLink': obj(show=lit(True), type=lit('PageNavigation'), navigationSection=lit(t['id']))}, alt=f'Go to {t["name"]}'))
        s2 = p.get('slicer'); put(visual('line', X0, 56, 800 if s2 else 980, 34, 12, 'card', {'Values': role([m(p['line'])])}, dict(labels=obj(fontSize=lit(12), color=fill(INK), fontFamily=lit('Segoe UI')), categoryLabels=obj(show=lit(False)), wordWrap=obj(show=lit(True))), frame(None, False, background=None)), slicer('period', 1014, 58, 250, 'Periods', 'Period', 13, 'Latest closed month', 'Period'))
        if s2: put(slicer('second', 824, 58, 180, *s2, 14))
        for a, v in enumerate(p['items']): v['id'] = f'v{a:02d}'; put(*draw(v, 20 + a * 2))
        put(visual('foot', X0, 690, W0, 24, 90, 'card', {'Values': role([m('Footer')])}, dict(labels=obj(fontSize=lit(9), color=fill(GREY), fontFamily=lit('Segoe UI')), categoryLabels=obj(show=lit(False))), frame(None, False, background=None)))
        j(f"pages/{p['id']}/page.json", {'$schema': S_ + 'page/2.0.0/schema.json', 'name': p['id'], 'displayName': p['name'], 'displayOption': 'FitToPage', 'height': 720, 'width': 1280, 'objects': dict(background=obj(color=fill(PAGE), transparency=lit(0)), outspace=obj(color=fill(PAGE), transparency=lit(0))), 'visualInteractions': [dict(source='period', target=v['id'], type='NoFilter') for v in p['items'] if v.get('fixed')]}); n += len(vs)
    (out / 'definition.pbir').write_text(json.dumps({'$schema': 'https://developer.microsoft.com/json-schemas/fabric/item/report/definitionProperties/1.0.0/schema.json', 'version': '4.0', 'datasetReference': {'byPath': {'path': '../Plant PH01.SemanticModel'}}}, indent=2)); platform(out, 'Report'); return n
def build(home=M.HOME, folder='C:\\PlantPH01\\data'):
    home = Path(home); s = P.PowerBI(home); s.read(); T = s.tables(); s.db.close(); out = home / '10_powerbi'; new = Path(tempfile.mkdtemp())
    model(new / 'Plant PH01.SemanticModel', T, folder); n = report(new / 'Plant PH01.Report'); (new / 'Plant PH01.pbip').write_text(json.dumps({'$schema': 'https://developer.microsoft.com/json-schemas/fabric/pbip/pbipProperties/1.0.0/schema.json', 'version': '1.0', 'artifacts': [{'report': {'path': 'Plant PH01.Report'}}], 'settings': {'enableAutoRecovery': True}}, indent=2)); (new / '.gitignore').write_text('**/.pbi/localSettings.json\n**/.pbi/cache.abf\ndata/\n')
    files = 0
    for f in sorted(new.rglob('*')):                                             # written over the old files, so nothing has to be deleted
        if f.is_file(): t = out / f.relative_to(new); t.parent.mkdir(parents=True, exist_ok=True); t.write_bytes(f.read_bytes()); files += 1
    shutil.rmtree(new, ignore_errors=True); return f'{len(T)} tables, {len(RELATIONS)} relationships, {len(ALL)} measures, {len(PAGES)} pages, {n} visuals, {files} files'
if __name__ == '__main__': a = argparse.ArgumentParser(); a.add_argument('--home', default=str(M.HOME)); a.add_argument('--folder', default='C:\\PlantPH01\\data'); a = a.parse_args(); print('Power BI project:', build(a.home, a.folder))
