#!/usr/bin/env python3
"""Makes the Power BI project 10_powerbi/: one data model, a home page and 15 dashboards, as text files (PBIP: TMDL and PBIR) that Power BI Desktop opens.

  python3 code/powerbi_build.py                              the project; the data folder is a parameter that you set once in Power BI
  python3 code/powerbi_build.py --folder "C:\\PlantPH01\\data"     with your own data folder
  python3 code/powerbi_build.py --folder https://...            data kept in OneDrive or SharePoint, so Power BI online can refresh it without your computer

Run it only to change the design. The daily numbers come from code/powerbi.py. Everything on the pages is listed below: MEASURES, then PAGES.
"""
import argparse, datetime as dt, json, os, re, shutil, tempfile, uuid
from pathlib import Path
import mis as M, powerbi as P, figures as G
NAVY, BLUE, SKY, GREEN, RED, GREY, INK, EDGE, PAGE, AMBER = '#1F3864', '#2F5597', '#9DB7E0', '#2E7D32', '#C0392B', '#6B7280', '#1F2937', '#D9E0EA', '#F3F6FB', '#C77700'
RELATIONS = [(t, k, d, k) for d, k, ts in (
    ('Date', 'Date', ['Production Plan', 'Packing', 'Machine Hours', 'Machine Stops', 'Maintenance', 'Preventive Maintenance', 'Batch Decisions', 'Deviations', 'Lab Tests', 'Sales', 'Sales Budget', 'Purchase Orders', 'Goods Receipts', 'Closing Balances', 'Profit and Loss', 'Sales Year Ago', 'Customer Orders', 'Customer Deliveries', 'Enquiries', 'Cash Movements', 'Dissolution Tests', 'Safety Events', 'Energy Use', 'Carbon Records', 'Water Records', 'Waste Made', 'Waste Taken Away', 'Attendance', 'Data Quality']),
    ('Product', 'Product ID', ['Production Plan', 'Packing', 'Batch Decisions', 'Sales', 'Sales Budget', 'Sales Year Ago', 'Customer Orders', 'Customer Deliveries', 'Open Orders', 'Enquiries', 'Campaigns', 'Dissolution Tests', 'Waiting for QA']), ('Machine', 'Machine ID', ['Packing', 'Machine Hours', 'Machine Stops', 'Maintenance', 'Preventive Maintenance', 'Machine Risk']),
    ('Customer', 'Customer ID', ['Sales', 'Sales Year Ago', 'Customer Orders', 'Customer Deliveries', 'Open Orders', 'Enquiries', 'Unpaid by Customers']), ('Supplier', 'Supplier ID', ['Purchase Orders', 'Goods Receipts', 'Unpaid Invoices', 'Dissolution Tests']), ('Material', 'Material ID', ['Purchase Orders', 'Goods Receipts', 'Material Outlook'])) for t in ts] + [('Periods', 'Date', 'Date', 'Date')]
SORT = {('Date', 'Month'): 'Month No', ('Date', 'Weekday'): 'Weekday No', ('Periods', 'Period'): 'Period No', ('Machine', 'Stage'): 'Stage No', ('Deviations', 'Severity'): 'Severity No', ('Profit and Loss', 'Head'): 'Head No', ('Statement Lines', 'Line'): 'Line No', ('Targets', 'Figure'): 'Figure No', ('Closing Balances', 'Balance'): 'Balance No', ('Unpaid Invoices', 'Age'): 'Age No', ('Unpaid by Customers', 'Age'): 'Age No', ('Safety Events', 'Event'): 'Event No', ('Year Score', 'Figure'): 'Figure No', ('Year Score', 'Group'): 'Group No'}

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
 ('Sales', [
  ('Sales Last Year', L_, "DIVIDE(SUM('Sales Year Ago'[Revenue INR]), 100000)"),
  ('Sales Growth', P1, "DIVIDE([Net Sales] - [Sales Last Year], [Sales Last Year])"),
  ('Export Share', P1, "DIVIDE(CALCULATE([Net Sales], Customer[Market] = \"Export\"), [Net Sales])"),
  ('Price per 1000 Tablets', N0, "DIVIDE([Net Sales], [Tablets Sold]) * 1000"),
  ('Orders Received', N0, "COUNTROWS('Customer Orders')"),
  ('Order Value', L_, "DIVIDE(SUM('Customer Orders'[Order Value INR]), 100000)"),
  ('Orders Delivered', N0, "SUM('Customer Deliveries'[Orders])"),
  ('Delivered on Time', P1, "DIVIDE(SUM('Customer Deliveries'[On Time]), [Orders Delivered])"),
  ('Enquiries Closed', N0, "SUM(Enquiries[Enquiries])"),
  ('Enquiries Won', N0, "CALCULATE([Enquiries Closed], Enquiries[Outcome] = \"Won\")"),
  ('Enquiries Lost', N0, "CALCULATE([Enquiries Closed], Enquiries[Outcome] = \"Lost\")"),
  ('Win Rate', P1, "DIVIDE([Enquiries Won], [Enquiries Closed])"),
  ('Value Lost', L_, "DIVIDE(CALCULATE(SUM(Enquiries[Value INR]), Enquiries[Outcome] = \"Lost\"), 100000)"),
  ('Open Orders Today', N0, "COUNTROWS('Open Orders')"),
  ('Open Order Value', L_, "DIVIDE(SUM('Open Orders'[Order Value INR]), 100000)"),
  ('Ready to Ship', P1, "DIVIDE(CALCULATE([Open Order Value], 'Open Orders'[Can It Go] = \"Ready to ship\"), [Open Order Value])"),
  ('Days to Promise', N0, "MIN('Open Orders'[Days Left])"),
  ('Campaign Spend', '#,##0.00', "DIVIDE(SUM(Campaigns[Spent INR]), 100000)"),
  ('Campaign Enquiries', N0, "SUM(Campaigns[Enquiries])"),
  ('Campaign Orders', L_, "DIVIDE(SUM(Campaigns[Orders Won INR]), 100000)"),
  ('Orders per Rupee Spent', N1, "DIVIDE([Campaign Orders], [Campaign Spend])")]),
 ('Cash', [
  ('Received from Customers', L_, "DIVIDE(CALCULATE(SUM('Cash Movements'[Amount INR]), 'Cash Movements'[Flow] = \"Received\"), 100000)"),
  ('Paid to Suppliers', L_, "DIVIDE(CALCULATE(SUM('Cash Movements'[Amount INR]), 'Cash Movements'[Flow] = \"Paid\"), 100000)"),
  ('Received less Paid', L_, "[Received from Customers] - [Paid to Suppliers]"),
  ('Receivables', L_, "VAR LastDay = MAX('Date'[Date])\nRETURN DIVIDE(CALCULATE(SUM('Closing Balances'[Value]), 'Date'[Date] = LastDay, 'Closing Balances'[Balance Group] = \"Receivables\"), 100000)"),
  ('Receivables Overdue', L_, "VAR LastDay = MAX('Date'[Date])\nRETURN DIVIDE(CALCULATE(SUM('Closing Balances'[Value]), 'Date'[Date] = LastDay, 'Closing Balances'[Balance Group] = \"Receivables Overdue\"), 100000)"),
  ('Cash Tied Up', L_, "[Inventory] + [Receivables] - [Payables]"),
  ('Owed Today', L_, "DIVIDE(SUM('Unpaid by Customers'[Open INR]), 100000)"),
  ('Customer Days Late', N0, "MAX('Unpaid by Customers'[Days Late])")]),
 ('Quality Detail', [
  ('Average Dissolution', P1, "AVERAGE('Dissolution Tests'[Dissolution])"),
  ('Lowest Dissolution', P1, "MIN('Dissolution Tests'[Dissolution])"),
  ('Open CAPA', N0, "VAR LastDay = MAX('Date'[Date])\nRETURN CALCULATE(SUM('Closing Balances'[Value]), 'Date'[Date] = LastDay, 'Closing Balances'[Balance Group] = \"Open CAPA\")"),
  ('Batches Waiting', N0, "COUNTROWS('Waiting for QA') + 0"),
  ('Days Waiting', N0, "MAX('Waiting for QA'[Days Waiting])")]),
 ('Safety', [
  ('Safety Reports', N0, "SUM('Safety Events'[Events])"),
  ('Injuries', N0, "CALCULATE([Safety Reports], 'Safety Events'[Event] = \"Injury\") + 0"),
  ('Lost Time Injuries', N0, "CALCULATE([Safety Reports], 'Safety Events'[Severity] = \"Lost Time\") + 0"),
  ('Near Misses', N0, "CALCULATE([Safety Reports], 'Safety Events'[Event] = \"Near Miss\") + 0"),
  ('Unsafe Conditions', N0, "CALCULATE([Safety Reports], 'Safety Events'[Event] = \"Unsafe Condition\") + 0"),
  ('Days Lost', N0, "SUM('Safety Events'[Days Lost]) + 0"),
  ('Safety Actions Open', N0, "COUNTROWS('Open Safety Actions') + 0"),
  ('Safety Actions Late', N0, "COUNTROWS(FILTER('Open Safety Actions', 'Open Safety Actions'[Days Late] > 0)) + 0"),
  ('Action Days Late', N0, "MAX('Open Safety Actions'[Days Late])"),
  ('Task Days Left', N0, "MIN('Open Tasks'[Days Left])")]),
 ('Energy and Environment', [
  ('Energy Cost', L_, "DIVIDE(SUM('Energy Use'[Cost INR]), 100000)"),
  ('Power Used', N0, "CALCULATE(SUM('Energy Use'[Quantity]), 'Energy Use'[Unit] = \"kWh\")"),
  ('Power per 1000 Tablets', '0.00', "DIVIDE([Power Used], SUM(Packing[Tablets Packed])) * 1000"),
  ('Total Carbon', N1, "SUM('Carbon Records'[Tonnes])"),
  ('Carbon per 1000 Tablets', '0.00', "DIVIDE([Total Carbon], SUM(Packing[Tablets Packed])) * 1000000"),
  ('Water Taken In', N0, "SUM('Water Records'[Taken In])"),
  ('Water Reused', P1, "DIVIDE(SUM('Water Records'[Reused]), [Water Taken In])"),
  ('Total Waste', N0, "SUM('Waste Made'[Kg])"),
  ('Hazardous Waste', N0, "CALCULATE([Total Waste], 'Waste Made'[Class] = \"Hazardous\")"),
  ('Waste Recycled', P1, "DIVIDE(CALCULATE(SUM('Waste Taken Away'[Kg]), 'Waste Taken Away'[Way Out] = \"Recycling\"), SUM('Waste Taken Away'[Kg]))")]),
 ('People', [
  ('People Present', N0, "SUM(Attendance[Present])"),
  ('Man-days Absent', N0, "SUM(Attendance[Absent])"),
  ('Absenteeism', P1, "DIVIDE([Man-days Absent], [Man-days Absent] + [People Present])"),
  ('Overtime', N0, "SUM(Attendance[Overtime Hours])"),
  ('Hours Worked', N0, "SUM(Attendance[Hours Worked])"),
  ('Overtime Share', P1, "DIVIDE([Overtime], [Hours Worked])"),
  ('Thousand Tablets per Man-day', N1, "DIVIDE(DIVIDE(SUM(Packing[Tablets Packed]), [People Present]), 1000)")]),
 ('Forecasts and Data', [
  ('Forecasts Made', N0, "COUNTROWS(Forecasts)"),
  ('Useful Forecasts', N0, "COUNTROWS(FILTER(Forecasts, Forecasts[Verdict] = \"Useful\")) + 0"),
  ('Better than a Simple Rule', P1, "MAX(Forecasts[Gain])"),
  ('Better, Last 60 Days', P1, "MAX(Forecasts[Gain 60 Days])"),
  ('Forecast Colour', TX, f"SWITCH(SELECTEDVALUE(Forecasts[Verdict]), \"Useful\", \"{GREEN}\", \"Weak\", \"{AMBER}\", \"{GREY}\")"),
  ('Rows Checked', N0, "SUM('Data Quality'[Rows])"),
  ('Rows Held', N0, "SUM('Data Quality'[Held Rows]) + 0"),
  ('Good Data', '0.00%', "DIVIDE(SUM('Data Quality'[Good Rows]), [Rows Checked])"),
  ('Machines at Risk', N0, "COUNTROWS(FILTER('Machine Risk', 'Machine Risk'[Risk 7 Days] > 0.5)) + 0")]),
 ('Year Score', [
  ('This Year', TX, "VAR Unit = SELECTEDVALUE('Year Score'[Unit])\nVAR Actual = MAX('Year Score'[This Year])\nRETURN SWITCH(Unit, \"%\", FORMAT(Actual, \"0.0%\"), \"lakh\", FORMAT(Actual, \"#,##0\") & \" lakh\", \"kg\", FORMAT(Actual, \"0.00\") & \" kg\", FORMAT(Actual, \"0\"))"),
  ('Last Year', TX, "VAR Unit = SELECTEDVALUE('Year Score'[Unit])\nVAR Actual = MAX('Year Score'[Last Year])\nRETURN SWITCH(Unit, \"%\", FORMAT(Actual, \"0.0%\"), \"lakh\", FORMAT(Actual, \"#,##0\") & \" lakh\", \"kg\", FORMAT(Actual, \"0.00\") & \" kg\", FORMAT(Actual, \"0\"))"),
  ('Year Gap', '0.0000', "(MAX('Year Score'[This Year]) - MAX('Year Score'[Last Year])) * MAX('Year Score'[Better])"),
  ('Year Result', TX, "IF(ABS([Year Gap]) < 0.0005, \"Same\", IF([Year Gap] > 0, \"Better\", \"Worse\"))"),
  ('Year Colour', TX, f"IF(ABS([Year Gap]) < 0.0005, \"{GREY}\", IF([Year Gap] > 0, \"{GREEN}\", \"{RED}\"))"),
  ('Figures Better', N0, "COUNTROWS(FILTER('Year Score', ('Year Score'[This Year] - 'Year Score'[Last Year]) * 'Year Score'[Better] >= 0.0005)) + 0"),
  ('Figures Worse', N0, "COUNTROWS(FILTER('Year Score', ('Year Score'[This Year] - 'Year Score'[Last Year]) * 'Year Score'[Better] <= 0 - 0.0005)) + 0")]),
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
  ('Growth Note', TX, 'IF(ISBLANK([Sales Growth]), "No figures a year ago", FORMAT(ABS([Sales Growth]), "0.0%") & IF([Sales Growth] >= 0, " above", " below") & " last year")'), ('Growth Colour', TX, f'IF(ISBLANK([Sales Growth]), "{GREY}", IF([Sales Growth] >= 0, "{GREEN}", "{RED}"))'),
  ('Order Note', TX, 'FORMAT([Orders Received], "0") & " orders"'), ('Win Note', TX, 'FORMAT([Enquiries Won], "0") & " won, " & FORMAT([Enquiries Lost], "0") & " lost"'), ('Lost Note', TX, 'FORMAT([Value Lost], "#,##0.0") & " lakh lost"'), ('Delivery Note', TX, 'FORMAT([Orders Delivered], "0") & " orders delivered"'), ('Export Note', TX, '"INR " & FORMAT([Price per 1000 Tablets], "#,##0") & " per 1000 tablets"'),
  ('Open Order Note', TX, 'FORMAT([Open Orders Today] + 0, "0") & " orders open today"'), ('Campaign Note', TX, 'FORMAT([Campaign Spend], "0.0") & " lakh spent this year"'),
  ('Cash Note', TX, '"Before wages, energy and tax"'),
  ('Receivables Note', TX, 'FORMAT([Receivables Overdue], "#,##0.0") & " lakh overdue"'), ('Receivables Colour', TX, f'IF([Receivables Overdue] > 0, "{RED}", "{GREEN}")'), ('Tied Up Note', TX, '"Stock + customers - suppliers"'), ('In Period Note', TX, '"In this period"'),
  ('Release Note', TX, 'FORMAT([Batches Waiting], "0") & " batches wait today"'), ('Deviation Note', TX, 'FORMAT([Open Deviations], "0") & " still open"'), ('OOS Note', TX, 'FORMAT(SUM(\'Lab Tests\'[Lots Tested]), "#,##0") & " lots tested"'),
  ('Injury Note', TX, 'FORMAT([Days Lost], "0") & " days lost"'), ('Zero Colour', TX, f'IF([Lost Time Injuries] = 0, "{GREEN}", "{RED}")'), ('Zero Note', TX, 'IF([Lost Time Injuries] = 0, "None in this period", "Target 0")'), ('Report Note', TX, '"Early warnings"'), ('Action Note', TX, 'FORMAT([Safety Actions Open], "0") & " actions open today"'), ('Action Colour', TX, f'IF([Safety Actions Late] = 0, "{GREEN}", "{RED}")'),
  ('Power Note', TX, 'FORMAT([Power Used], "#,##0") & " kWh"'), ('Carbon Note', TX, '"tonnes CO2e, scope 1 and 2"'), ('Carbon Unit Note', TX, '"kg CO2e per 1000 tablets"'), ('Carbon Tile Note', TX, 'FORMAT([Total Carbon], "#,##0") & " tonnes in total"'), ('Water Note', TX, 'FORMAT([Water Taken In], "#,##0") & " KL taken in"'), ('Waste Note', TX, 'FORMAT([Total Waste], "#,##0") & " kg made"'),
  ('Absence Note', TX, 'FORMAT([Man-days Absent], "#,##0") & " man-days absent"'), ('Overtime Note', TX, 'FORMAT([Overtime Share], "0.0%") & " of hours worked"'), ('Tablet Note', TX, '"Thousand tablets"'), ('Man-day Note', TX, '"Man-days"'),
  ('Forecast Note', TX, 'IF(ISBLANK([Forecasts Made]), "Not trained yet", "of " & FORMAT([Forecasts Made], "0") & " beat a simple rule")'), ('Data Note', TX, 'FORMAT([Rows Held], "#,##0") & " rows held back"'), ('Risk Note', TX, '"More than 50% in 7 days"'),
  ('Year Note', TX, 'FORMAT([Figures Worse], "0") & " worse than last year"'), ('Procurement Note', TX, 'FORMAT([Materials under 14 Days], "0") & " materials under 14 days"'), ('Finance Tile Note', TX, 'IF(ISBLANK([EBITDA %]), "Month not closed yet", FORMAT([EBITDA %], "0.0%") & " of sales")'), ('Machine Tile Note', TX, 'FORMAT([Breakdown Hours], "#,##0.0") & " breakdown hours"'),
  ('Machine Headline', TX, 'VAR Worst = MAXX(TOPN(1, FILTER(VALUES(Machine[Machine]), [Breakdown Hours] > 0), [Breakdown Hours], DESC), Machine[Machine])\nVAR Next = MAXX(TOPN(1, FILTER(VALUES(Machine[Machine]), NOT ISBLANK([Failure Risk 7 Days])), [Failure Risk 7 Days], DESC), Machine[Machine])\nRETURN IF(ISBLANK(Worst), "No machine broke down in this period. ", Worst & " lost the most hours to breakdowns, " & FORMAT(CALCULATE([Breakdown Hours], Machine[Machine] = Worst), "0.0") & ". ") & IF(ISBLANK(Next), "", Next & " has the highest chance of a breakdown in the next 7 days, " & FORMAT(CALCULATE([Failure Risk 7 Days], Machine[Machine] = Next), "0%") & ".")'),
  ('Supplier Headline', TX, 'VAR Dear = MAXX(TOPN(1, FILTER(VALUES(Supplier[Supplier]), [Paid over Standard] > 0), [Paid over Standard], DESC), Supplier[Supplier])\nRETURN FORMAT([Late Deliveries], "0") & " of " & FORMAT([Deliveries], "0") & " deliveries came late." & IF(ISBLANK(Dear), "", " " & Dear & " cost INR " & FORMAT(CALCULATE([Paid over Standard], Supplier[Supplier] = Dear), "0.0") & " lakh more than the standard price.")'),
  ('Home Headline', TX, 'FORMAT([Open Orders Today] + 0, "0") & " customer orders are open, " & FORMAT([Batches Waiting] + 0, "0") & " batches wait for QA and " & FORMAT([Safety Actions Late] + 0, "0") & " safety actions are late."'),
  ('Stakeholder Headline', TX, '"Against last year, " & FORMAT([Figures Better], "0") & " of " & FORMAT(COUNTROWS(\'Year Score\'), "0") & " figures are better and " & FORMAT([Figures Worse], "0") & " are worse, in the closed months of this financial year."'),
  ('Cash Headline', TX, 'VAR Late = MAXX(TOPN(1, VALUES(Customer[Customer]), CALCULATE([Owed Today], \'Unpaid by Customers\'[Age No] > 1), DESC), Customer[Customer])\nRETURN "Customers paid INR " & FORMAT([Received from Customers], "#,##0.0") & " lakh and suppliers got " & FORMAT([Paid to Suppliers], "#,##0.0") & " lakh. " & Late & " owes the most late money today."'),
  ('Sales Headline', TX, 'VAR Reason = MAXX(TOPN(1, FILTER(VALUES(Enquiries[Lost Reason]), Enquiries[Lost Reason] <> ""), [Value Lost], DESC), Enquiries[Lost Reason])\nRETURN "Sales were INR " & FORMAT([Net Sales], "#,##0.0") & " lakh, " & [Growth Note] & ". Main reason for lost orders: " & Reason & "."'),
  ('Order Headline', TX, 'IF(ISBLANK([Open Order Value]), "No customer order is open today.", FORMAT([Open Orders Today], "0") & " orders worth INR " & FORMAT([Open Order Value], "#,##0.0") & " lakh are open today. " & FORMAT([Ready to Ship] + 0, "0%") & " of the value can ship from released stock.")'),
  ('Quality Headline', TX, 'VAR Weak = MAXX(TOPN(1, FILTER(VALUES(Supplier[Supplier]), NOT ISBLANK([Average Dissolution])), [Average Dissolution], ASC), Supplier[Supplier])\nRETURN "Right first time was " & FORMAT([Right First Time], "0.0%") & ". Tablets made with material from " & Weak & " dissolve least, " & FORMAT(CALCULATE([Average Dissolution], Supplier[Supplier] = Weak), "0.0%") & " against a limit of 80%."'),
  ('Safety Headline', TX, 'FORMAT([Injuries], "0") & IF([Injuries] = 1, " injury and ", " injuries and ") & FORMAT([Near Misses] + [Unsafe Conditions], "0") & " early reports in this period. " & FORMAT([Safety Actions Late], "0") & " safety actions are late today."'),
  ('Energy Headline', TX, '"Each 1000 tablets took " & FORMAT([Power per 1000 Tablets], "0.00") & " kWh and " & FORMAT([Carbon per 1000 Tablets], "0.00") & " kg of CO2e. Energy and water cost INR " & FORMAT([Energy Cost], "#,##0.0") & " lakh."'),
  ('People Headline', TX, 'VAR Worst = MAXX(TOPN(1, VALUES(Attendance[Department]), [Absenteeism], DESC), Attendance[Department])\nRETURN "Absenteeism was " & FORMAT([Absenteeism], "0.0%") & ", highest in " & Worst & ". Overtime was " & FORMAT([Overtime], "#,##0") & " hours."'),
  ('Forecast Headline', TX, 'IF(ISBLANK([Forecasts Made]), "The forecasts are not trained yet.", FORMAT([Useful Forecasts], "0") & " of " & FORMAT([Forecasts Made], "0") & " forecasts beat a simple rule in a back-test over a year. The rest are shown, but not used.")'),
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
 dict(id='home', name='Home', group='Home', head='Plant PH01', line='Home Headline', items=[]),
 dict(id='executive', name='Executive', group='Management', head='Executive Dashboard', line='Executive Headline', items=[
  kpi(0, 'Net Sales', 'Net Sales', 'Net Sales Note', 'Net Sales Colour'), kpi(1, 'EBITDA', 'EBITDA', 'EBITDA Note', 'EBITDA Colour'), kpi(2, 'EBITDA %', 'EBITDA %', 'EBITDA % Note', 'EBITDA % Colour'), kpi(3, 'Tablets Packed', 'Tablets Packed', 'Tablets Packed Note', 'Tablets Packed Colour'), kpi(4, 'Batch Rejection', 'Batch Rejection', 'Batch Rejection Note', 'Batch Rejection Colour'), kpi(5, 'Supplier On-Time', 'Supplier On-Time', 'Supplier On-Time Note', 'Supplier On-Time Colour'),
  box('clusteredColumnChart', X0, T1, 730, H1, 'Net Sales and EBITDA by Month', cat=MONTH, ys=[m('Net Sales'), m('EBITDA')], colors=[SKY, NAVY], filters=TREND + [('Date', 'Month Closed', ['Yes'])], fixed=True),
  box('waterfallChart', X0 + 740, T1, W0 - 740, H1, 'What Moved EBITDA from Budget', cat=c('Profit and Loss', 'Head'), ys=[m('Effect on Profit')], nofilter=[('Profit and Loss', 'Head', ['Depreciation'])]),
  box('clusteredBarChart', x3(0), T2, THIRD, H2, 'Net Sales by Product', cat=c('Product', 'Product'), ys=[m('Net Sales', 'Actual'), m('Net Sales Budget', 'Budget')], colors=[BLUE, '#C9D3E3'], order='Net Sales'),
  box('clusteredBarChart', x3(1), T2, THIRD, H2, 'Net Sales by Customer', cat=c('Customer', 'Customer'), ys=[m('Net Sales')], colors=[BLUE], order='Net Sales'),
  box('tableEx', x3(2), T2, THIRD, H2, 'Plant against Target', cols=[c('Targets', 'Figure'), m('Scorecard Actual', 'Actual'), m('Scorecard Target', 'Target')], widths=[190, 95, 95], paint={'Scorecard Actual': 'Scorecard Colour'}, nofilter=[('Targets', 'Figure', ['Plan Achieved', 'Batch Rejection', 'Supplier On-Time'])])]),
 dict(id='stakeholders', name='Stakeholders', group='Management', head='Stakeholder Dashboard', line='Stakeholder Headline', items=[
  kpi(0, 'Net Sales', 'Net Sales', 'Growth Note', 'Growth Colour'), kpi(1, 'EBITDA %', 'EBITDA %', 'EBITDA % Note', 'EBITDA % Colour'), kpi(2, 'Orders Delivered on Time', 'Delivered on Time', 'Delivery Note'), kpi(3, 'Right First Time', 'Right First Time', 'Right First Time Note', 'Right First Time Colour'), kpi(4, 'Lost Time Injuries', 'Lost Time Injuries', 'Zero Note', 'Zero Colour'), kpi(5, 'Carbon', 'Carbon per 1000 Tablets', 'Carbon Unit Note'),
  box('clusteredColumnChart', X0, T1, 700, H1, 'Net Sales against Last Year, INR Lakh', cat=MONTH, ys=[m('Net Sales', 'This year'), m('Sales Last Year', 'Year before')], colors=[NAVY, '#C9D3E3'], filters=TREND + [('Date', 'Month Closed', ['Yes'])], fixed=True),
  box('tableEx', X0 + 710, T1, W0 - 710, H1 + GAP + H2, 'Year to Date against the Same Months of Last Year', cols=[c('Year Score', 'Figure'), m('This Year'), m('Last Year'), m('Year Result', 'Result')], widths=[215, 100, 100, 80], paint={'Year Result': 'Year Colour'}, size=11, row=6, fixed=True),
  box('lineChart', X0, T2, 345, H2, 'EBITDA to Sales by Month', cat=MONTH, ys=[m('EBITDA %')], colors=[GREEN], filters=TREND + [('Date', 'Month Closed', ['Yes'])], fixed=True),
  box('lineChart', X0 + 355, T2, 345, H2, 'Carbon by Month, kg per 1000 Tablets', cat=MONTH, ys=[m('Carbon per 1000 Tablets')], colors=['#5FA777'], filters=TREND + [('Date', 'Month Closed', ['Yes'])], fixed=True)]),
 dict(id='finance', name='Profit', group='Finance', head='Finance Dashboard', line='Executive Headline', items=[
  kpi(0, 'Net Sales', 'Net Sales', 'Net Sales Note', 'Net Sales Colour'), kpi(1, 'Gross Margin %', 'Gross Margin %', 'Gross Margin % Note'), kpi(2, 'Operating Expenses', 'Operating Expenses', 'Operating Expenses Note', 'Operating Expenses Colour'), kpi(3, 'EBITDA', 'EBITDA', 'EBITDA Note', 'EBITDA Colour'), kpi(4, 'EBITDA %', 'EBITDA %', 'EBITDA % Note', 'EBITDA % Colour'), kpi(5, 'Payables', 'Payables', 'Payables Note', 'Payables Colour'),
  box('tableEx', X0, T1, HALF, H1 + GAP + H2, 'Profit Statement, INR Lakh', cols=[c('Statement Lines', 'Line'), m('Statement Actual', 'Actual'), m('Statement Budget', 'Budget'), m('Statement Difference', 'Difference'), m('Statement % of Sales', '% of Sales')], widths=[210, 95, 95, 95, 95], paint={'Statement Difference': 'Statement Colour'}, size=11, row=5),
  box('clusteredBarChart', x2(1), T1, HALF, H1, 'Operating Expenses against Budget', cat=c('Profit and Loss', 'Head'), ys=[m('Expense Actual', 'Actual'), m('Expense Budget', 'Budget')], colors=[BLUE, '#C9D3E3'], order='Expense Actual', filters=[('Profit and Loss', 'Group', ['Operating Expenses'])]),
  box('lineChart', x2(1), T2, HALF, H2, 'Operating Expenses per 1000 Tablets, INR', cat=MONTH, ys=[m('Expenses per 1000 Tablets')], colors=[NAVY], filters=TREND + [('Date', 'Month Closed', ['Yes'])], fixed=True, labels=True)]),
 dict(id='cash', name='Cash', group='Finance', head='Cash & Working Capital Dashboard', line='Cash Headline', items=[
  kpi(0, 'Received from Customers', 'Received from Customers', 'In Period Note'), kpi(1, 'Paid to Suppliers', 'Paid to Suppliers', 'In Period Note'), kpi(2, 'Received less Paid', 'Received less Paid', 'Cash Note'), kpi(3, 'Owed by Customers', 'Receivables', 'Receivables Note', 'Receivables Colour'), kpi(4, 'Owed to Suppliers', 'Payables', 'Payables Note', 'Payables Colour'), kpi(5, 'Cash Tied Up', 'Cash Tied Up', 'Tied Up Note'),
  box('clusteredColumnChart', X0, T1, HALF, H1, 'Money In and Out by Month, INR Lakh', cat=MONTH, ys=[m('Received from Customers', 'Received'), m('Paid to Suppliers', 'Paid')], colors=[GREEN, '#F0B45A'], filters=TREND, fixed=True),
  box('lineChart', x2(1), T1, HALF, H1, 'Stock, Customers and Suppliers at Month End, INR Lakh', cat=MONTH, ys=[m('Inventory', 'Stock'), m('Receivables', 'Customers owe'), m('Payables', 'We owe')], colors=['#5FA777', NAVY, '#E08A1E'], filters=TREND, fixed=True),
  box('barChart', x3(0), T2, THIRD, H2, 'Owed by Customers Today, INR Lakh', cat=c('Customer', 'Customer'), ys=[m('Owed Today')], series=c('Unpaid by Customers', 'Age'), colors={'Not due': SKY, '1 to 30 days late': '#F0B45A', '31 to 60 days late': '#E08A1E', 'Over 60 days late': RED}, order='Owed Today', fixed=True),
  box('tableEx', x3(1), T2, THIRD, H2, 'Late Invoices to Chase Today', cols=[c('Unpaid by Customers', 'Invoice'), c('Customer', 'Customer'), m('Customer Days Late', 'Days Late'), m('Owed Today', 'Lakh')], widths=[90, 175, 72, 50], shade={'Customer Days Late': ('#FFFFFF', '#F1948A')}, order='Customer Days Late', nofilter=[('Unpaid by Customers', 'Age', ['Not due'])], fixed=True),
  box('barChart', x3(2), T2, THIRD, H2, 'Owed to Suppliers Today, INR Lakh', cat=c('Supplier', 'Supplier'), ys=[m('Unpaid Today')], series=c('Unpaid Invoices', 'Age'), colors={'Not due': SKY, '1 to 15 days late': '#F0B45A', 'Over 15 days late': RED}, order='Unpaid Today', fixed=True)]),
 dict(id='sales', name='Sales', group='Sales', head='Sales Dashboard', line='Sales Headline', slicer=('Customer', 'Market'), items=[
  kpi(0, 'Net Sales', 'Net Sales', 'Net Sales Note', 'Net Sales Colour'), kpi(1, 'Growth on Last Year', 'Sales Growth', 'Growth Note', 'Growth Colour'), kpi(2, 'Order Value', 'Order Value', 'Order Note'), kpi(3, 'Win Rate', 'Win Rate', 'Win Note'), kpi(4, 'Delivered on Time', 'Delivered on Time', 'Delivery Note'), kpi(5, 'Export Share', 'Export Share', 'Export Note'),
  box('clusteredColumnChart', X0, T1, 730, H1, 'Net Sales against Last Year, INR Lakh', cat=MONTH, ys=[m('Net Sales', 'This year'), m('Sales Last Year', 'Year before')], colors=[NAVY, '#C9D3E3'], filters=TREND, fixed=True),
  box('clusteredBarChart', X0 + 740, T1, W0 - 740, H1, 'Net Sales by Product against Last Year', cat=c('Product', 'Product'), ys=[m('Net Sales', 'This year'), m('Sales Last Year', 'Year before')], colors=[NAVY, '#C9D3E3'], order='Net Sales'),
  box('tableEx', X0, T2, 730, H2, 'Customers', cols=[c('Customer', 'Customer'), c('Customer', 'Segment'), m('Net Sales', 'Lakh'), m('Sales Growth', 'Growth'), m('Win Rate'), m('Delivered on Time', 'On Time'), m('Owed Today', 'Owes Today')], widths=[185, 105, 85, 75, 75, 80, 95], shade={'Sales Growth': ('#F8C9C4', '#FFF6DD', '#A9D8B0')}, bars={'Net Sales': '#B9CBE8'}, order='Net Sales'),
  box('clusteredBarChart', X0 + 740, T2, 249, H2, 'Why We Lost, INR Lakh', cat=c('Enquiries', 'Lost Reason'), ys=[m('Value Lost')], colors=[RED], order='Value Lost', filters=[('Enquiries', 'Outcome', ['Lost'])]),
  box('clusteredBarChart', X0 + 999, T2, 249, H2, 'Win Rate by Channel', cat=c('Enquiries', 'Channel'), ys=[m('Win Rate')], colors=[GREEN], order='Win Rate')]),
 dict(id='orders', name='Order Book', group='Sales', head='Order Book & Campaigns', line='Order Headline', slicer=('Customer', 'Segment'), items=[
  kpi(0, 'Open Order Value', 'Open Order Value', 'Open Order Note'), kpi(1, 'Ready to Ship', 'Ready to Ship', 'Today Note'), kpi(2, 'Order Value', 'Order Value', 'Order Note'), kpi(3, 'Enquiries Won', 'Enquiries Won', 'In Period Note'), kpi(4, 'Enquiries Lost', 'Enquiries Lost', 'Lost Note'), kpi(5, 'Orders per Rupee Spent', 'Orders per Rupee Spent', 'Campaign Note'),
  box('tableEx', X0, T1, 800, H1, 'Open Orders, First Asked for First', cols=[c('Open Orders', 'Order'), c('Customer', 'Customer'), c('Product', 'Product'), m('Days to Promise', 'Days Left'), m('Open Order Value', 'Lakh'), c('Open Orders', 'Can It Go')], widths=[80, 200, 195, 75, 65, 130], shade={'Days to Promise': ('#F8C9C4', '#FFFFFF')}, order='Days to Promise', up=True),
  box('barChart', X0 + 810, T1, W0 - 810, H1, 'Can the Open Orders Go, INR Lakh', cat=c('Product', 'Product'), ys=[m('Open Order Value')], series=c('Open Orders', 'Can It Go'), colors={'Ready to ship': '#5FA777', 'After QA release': '#F0B45A', 'Short, make more': RED}, order='Open Order Value', fixed=True),
  box('columnChart', X0, T2, 610, H2, 'Enquiries Won and Lost by Month', cat=MONTH, ys=[m('Enquiries Closed')], series=c('Enquiries', 'Outcome'), colors={'Won': '#5FA777', 'Lost': '#E3A29B'}, filters=TREND, fixed=True),
  box('tableEx', X0 + 620, T2, W0 - 620, H2, 'Campaigns of This Year', cols=[c('Campaigns', 'Campaign'), m('Campaign Spend', 'Spent Lakh'), m('Campaign Enquiries', 'Enquiries'), m('Campaign Orders', 'Orders Lakh'), m('Orders per Rupee Spent', 'per Rupee')], widths=[275, 80, 75, 85, 75], bars={'Campaign Orders': '#BFE0C8'}, order='Campaign Orders', fixed=True)]),
 dict(id='operations', name='Operations', group='Plant', head='Operations Dashboard', line='Operations Headline', items=[
  kpi(0, 'Tablets Packed', 'Tablets Packed', 'Tablets Packed Note', 'Tablets Packed Colour'), kpi(1, 'Compression OEE', 'Compression OEE', 'Compression OEE Note', 'Compression OEE Colour'), kpi(2, 'Packing OEE', 'Packing OEE', 'Packing OEE Note', 'Packing OEE Colour'), kpi(3, 'Breakdown Hours', 'Breakdown Hours', 'Breakdown Note'), kpi(4, 'Batch Yield', 'Batch Yield', 'Batch Yield Note', 'Batch Yield Colour'), kpi(5, 'Right First Time', 'Right First Time', 'Right First Time Note', 'Right First Time Colour'),
  box('lineChart', x3(0), T1, THIRD, H1, 'OEE by Month', cat=MONTH, ys=[m('Compression OEE', 'Compression'), m('Packing OEE', 'Packing')], colors=[NAVY, '#E08A1E'], filters=TREND, fixed=True),
  box('clusteredBarChart', x3(1), T1, THIRD, H1, 'OEE by Machine', cat=c('Machine', 'Machine'), ys=[m('OEE')], colors=[BLUE], order='OEE'),
  box('barChart', x3(2), T1, THIRD, H1, 'Stop Hours by Machine', cat=c('Machine', 'Machine'), ys=[m('Stop Hours')], series=c('Machine Stops', 'Stop Type'), colors={'Breakdown': RED, 'Changeover & Cleaning': BLUE, 'PM': '#A9B4C4', 'Short Stops': '#F0B45A'}, order='Stop Hours', filters=[('Machine', 'Stage', ['Compression', 'Packaging'])]),
  box('clusteredBarChart', x3(0), T2, THIRD, H2, 'Tablets Packed against Plan, Lakh', cat=c('Product', 'Product'), ys=[m('Tablets Packed', 'Packed'), m('Production Plan Tablets', 'Plan')], colors=[BLUE, '#C9D3E3'], order='Tablets Packed'),
  box('barChart', x3(1), T2, THIRD, H2, 'Deviations by Root Cause', cat=c('Deviations', 'Root Cause'), ys=[m('Deviations Raised')], series=c('Deviations', 'Severity'), colors={'Critical': RED, 'Major': '#F0B45A', 'Minor': SKY}, order='Deviations Raised'),
  box('tableEx', x3(2), T2, THIRD, H2, 'Chance of a Breakdown in the Next 7 Days', cols=[c('Machine', 'Machine'), c('Machine', 'Stage'), m('Failure Risk 7 Days', 'Next 7 Days'), m('Usual Risk', 'Usual')], widths=[90, 110, 100, 80], shade={'Failure Risk 7 Days': ('#FFFFFF', '#F1948A')}, order='Failure Risk 7 Days')]),
 dict(id='machines', name='Machines', group='Plant', head='Machines & Maintenance Dashboard', line='Machine Headline', slicer=('Machine', 'Stage'), items=[
  kpi(0, 'Availability', 'Availability', 'Availability Note'), kpi(1, 'Hours to Repair', 'Hours to Repair', 'Breakdown Note'), kpi(2, 'PM Compliance', 'PM Compliance', 'PM Compliance Note', 'PM Compliance Colour'), kpi(3, 'Maintenance Cost', 'Maintenance Cost', 'Maintenance Note'), kpi(4, 'Batch Rejection', 'Batch Rejection', 'Batch Rejection Note', 'Batch Rejection Colour'), kpi(5, 'Material in Rejected Batches', 'Rejected Batch Cost', 'Rejected Note'),
  box('pivotTable', X0, T1, 800, H1, 'OEE by Machine and Month', rows=[c('Machine', 'Machine')], columns=[MONTH], cols=[m('OEE')], shade={'OEE': ('#F8C9C4', '#FFF6DD', '#A9D8B0')}, filters=TREND, fixed=True, size=9, row=5, widths=[80, 58]),
  box('columnChart', X0 + 810, T1, W0 - 810, H1, 'Deviations by Month', cat=MONTH, ys=[m('Deviations Raised')], series=c('Deviations', 'Severity'), colors={'Critical': RED, 'Major': '#F0B45A', 'Minor': SKY}, filters=TREND, fixed=True),
  box('tableEx', X0, T2, 620, H2, 'Machines', cols=[c('Machine', 'Machine'), c('Machine', 'Stage'), m('Breakdowns'), m('Breakdown Hours', 'Breakdown Hr'), m('Stop Hours', 'Stop Hr'), m('PM Compliance', 'PM on Time'), m('Maintenance Cost', 'Cost Lakh')], widths=[70, 100, 85, 105, 80, 80, 72], bars={'Breakdown Hours': '#F1B0A8'}, order='Breakdown Hours', nofilter=[('Machine', 'Stage', ['Utility'])]),
  box('tableEx', X0 + 630, T2, W0 - 630, H2, 'Rejected Batches', cols=[c('Batch Decisions', 'Batch'), c('Product', 'Product'), c('Batch Decisions', 'Reason'), m('Rejected Batch Cost', 'Material Lakh')], widths=[80, 165, 250, 95], order='Rejected Batch Cost', filters=[('Batch Decisions', 'Decision', ['Rejected'])])]),
 dict(id='quality', name='Quality', group='Plant', head='Quality Dashboard', line='Quality Headline', slicer=('Product', 'Product'), items=[
  kpi(0, 'Right First Time', 'Right First Time', 'Right First Time Note', 'Right First Time Colour'), kpi(1, 'Batch Rejection', 'Batch Rejection', 'Batch Rejection Note', 'Batch Rejection Colour'), kpi(2, 'Material in Rejected Batches', 'Rejected Batch Cost', 'Rejected Note'), kpi(3, 'Days to Release', 'Days to Release', 'Release Note'), kpi(4, 'Deviations Raised', 'Deviations Raised', 'Deviation Note'), kpi(5, 'OOS Results', 'OOS Results', 'OOS Note'),
  box('pivotTable', X0, T1, 850, H1, 'Average Dissolution by Supplier of the Active Material, Limit 80%', rows=[c('Supplier', 'Supplier')], columns=[MONTH], cols=[m('Average Dissolution')], shade={'Average Dissolution': ('#F1948A', '#FFF6DD', '#A9D8B0')}, filters=TREND, fixed=True, size=9, row=9, widths=[150, 56]),
  box('clusteredBarChart', X0 + 860, T1, W0 - 860, H1, 'Rejected Batches by Failed Test', cat=c('Batch Decisions', 'Reason'), ys=[m('Batches Rejected')], colors=[RED], order='Batches Rejected', filters=[('Batch Decisions', 'Decision', ['Rejected'])]),
  box('tableEx', X0, T2, 570, H2, 'Batches Waiting for QA Today', cols=[c('Waiting for QA', 'Batch'), c('Product', 'Product'), c('Waiting for QA', 'State'), c('Waiting for QA', 'Laboratory'), m('Days Waiting', 'Days')], widths=[78, 180, 150, 90, 42], shade={'Days Waiting': ('#FFFFFF', '#F1948A')}, order='Days Waiting', fixed=True),
  box('lineChart', X0 + 580, T2, 270, H2, 'Days to Release by Month', cat=MONTH, ys=[m('Days to Release')], colors=[NAVY], filters=TREND, fixed=True),
  box('barChart', X0 + 860, T2, W0 - 860, H2, 'Deviations by Type', cat=c('Deviations', 'Type'), ys=[m('Deviations Raised')], series=c('Deviations', 'Severity'), colors={'Critical': RED, 'Major': '#F0B45A', 'Minor': SKY}, order='Deviations Raised')]),
 dict(id='people', name='People', group='Plant', head='People Dashboard', line='People Headline', slicer=('Attendance', 'Department'), items=[
  kpi(0, 'Present', 'People Present', 'Man-day Note'), kpi(1, 'Absenteeism', 'Absenteeism', 'Absence Note'), kpi(2, 'Overtime Hours', 'Overtime', 'Overtime Note'), kpi(3, 'Hours Worked', 'Hours Worked', 'In Period Note'), kpi(4, 'Tablets Packed', 'Tablets Packed', 'Tablets Packed Note', 'Tablets Packed Colour'), kpi(5, 'Tablets per Man-day', 'Thousand Tablets per Man-day', 'Tablet Note'),
  box('pivotTable', X0, T1, 800, H1, 'Absenteeism by Department and Month', rows=[c('Attendance', 'Department')], columns=[MONTH], cols=[m('Absenteeism')], shade={'Absenteeism': ('#A9D8B0', '#FFF6DD', '#F1948A')}, filters=TREND, fixed=True, size=9, row=7, widths=[118, 54]),
  box('clusteredColumnChart', X0 + 810, T1, W0 - 810, H1, 'Absenteeism by Weekday', cat=c('Date', 'Weekday'), ys=[m('Absenteeism')], colors=[BLUE]),
  box('columnChart', X0, T2, 610, H2, 'Overtime Hours by Month', cat=MONTH, ys=[m('Overtime')], series=c('Attendance', 'Department'), colors={'Production': NAVY, 'Packaging': SKY, 'Quality Control': '#5FA777', 'Quality Assurance': '#BFE0C8', 'Maintenance': '#F0B45A', 'Warehouse': '#A9B4C4'}, filters=TREND, fixed=True),
  box('tableEx', X0 + 620, T2, W0 - 620, H2, 'Departments', cols=[c('Attendance', 'Department'), m('People Present', 'Present'), m('Man-days Absent', 'Absent'), m('Absenteeism', 'Absent %'), m('Overtime', 'Overtime Hr'), m('Overtime Share', 'of Hours')], widths=[145, 85, 80, 85, 100, 85], shade={'Absenteeism': ('#FFFFFF', '#F1948A')}, order='People Present')]),
 dict(id='supply', name='Procurement', group='Procurement', head='Procurement Dashboard', line='Supply Headline', items=[
  kpi(0, 'Purchase Value', 'Purchase Value', 'Purchase Note'), kpi(1, 'Supplier On-Time', 'Supplier On-Time', 'Supplier On-Time Note', 'Supplier On-Time Colour'), kpi(2, 'Price over Standard', 'Price over Standard', 'Price over Standard Note', 'Price over Standard Colour'), kpi(3, 'Inventory', 'Inventory', 'Inventory Note'), kpi(4, 'Payables', 'Payables', 'Payables Note', 'Payables Colour'), kpi(5, 'Materials under 14 Days', 'Materials under 14 Days', 'Today Note'),
  box('clusteredBarChart', x3(0), T1, THIRD, H1, 'Late Deliveries by Supplier', cat=c('Supplier', 'Supplier'), ys=[m('Deliveries'), m('Late Deliveries', 'Late')], colors=['#C9D3E3', RED], order='Late Deliveries'),
  box('clusteredBarChart', x3(1), T1, THIRD, H1, 'Paid over Standard Price, INR Lakh', cat=c('Supplier', 'Supplier'), ys=[m('Paid over Standard')], colors=[BLUE], order='Paid over Standard'),
  box('columnChart', x3(2), T1, THIRD, H1, 'Closing Inventory by Month', cat=MONTH, ys=[m('Inventory')], series=c('Closing Balances', 'Balance'), colors={'Raw Material': NAVY, 'Packing': SKY, 'WIP': '#F0B45A', 'Finished Goods': '#5FA777'}, filters=TREND + [('Closing Balances', 'Balance Group', ['Stock'])], fixed=True),
  box('tableEx', X0, T2, 730, H2, 'Materials That Can Run Out First, Today', cols=[c('Material', 'Material'), c('Material', 'Material Type', 'Type'), m('Days of Stock Left', 'Days Left'), m('Stock-out Risk', 'Risk'), c('Material Outlook', 'Action')], widths=[220, 130, 80, 70, 200], shade={'Stock-out Risk': ('#FFFFFF', '#F1948A')}, order='Days of Stock Left', up=True),
  box('columnChart', X0 + 740, T2, W0 - 740, H2, 'Purchase Value by Month', cat=MONTH, ys=[m('Purchase Value')], series=c('Material', 'Material Type'), colors={'API': NAVY, 'Excipients': SKY, 'Coating Material': '#F0B45A', 'Packing Material': '#5FA777'}, filters=TREND, fixed=True)]),
 dict(id='suppliers', name='Suppliers', group='Procurement', head='Suppliers & Stock Dashboard', line='Supplier Headline', slicer=('Supplier', 'Category'), items=[
  kpi(0, 'Deliveries', 'Deliveries', 'Purchase Note'), kpi(1, 'Average Days Late', 'Average Days Late', 'Late Note'), kpi(2, 'Supplier On-Time', 'Supplier On-Time', 'Supplier On-Time Note', 'Supplier On-Time Colour'), kpi(3, 'Paid over Standard', 'Paid over Standard', 'Paid Note'), kpi(4, 'Unpaid Today', 'Unpaid Today', 'Today Note'), kpi(5, 'Materials under 14 Days', 'Materials under 14 Days', 'Today Note'),
  box('tableEx', X0, T1, 800, H1, 'Supplier Scorecard', cols=[c('Supplier', 'Supplier'), c('Supplier', 'Category'), m('Purchase Value', 'Ordered Lakh'), m('Deliveries'), m('Supplier On-Time', 'On Time'), m('Average Days Late', 'Days Late'), m('Price over Standard', 'Over Standard')], widths=[185, 125, 100, 80, 80, 80, 105], shade={'Price over Standard': ('#FFFFFF', '#F1948A'), 'Supplier On-Time': ('#F8C9C4', '#FFF6DD', '#A9D8B0')}, order='Purchase Value'),
  box('barChart', X0 + 810, T1, W0 - 810, H1, 'Unpaid Invoices Today, INR Lakh', cat=c('Supplier', 'Supplier'), ys=[m('Unpaid Today')], series=c('Unpaid Invoices', 'Age'), colors={'Not due': SKY, '1 to 15 days late': '#F0B45A', 'Over 15 days late': RED}, order='Unpaid Today', fixed=True),
  box('tableEx', X0, T2, 800, H2, 'Stock Today', cols=[c('Material', 'Material'), c('Material', 'Material Type', 'Type'), m('Stock Value Today', 'Value Lakh'), m('Days of Stock Left', 'Days Left'), m('Stock-out Risk', 'Risk'), c('Material Outlook', 'Action')], widths=[200, 125, 85, 80, 65, 200], bars={'Stock Value Today': '#B9CBE8'}, order='Stock Value Today'),
  box('lineChart', X0 + 810, T2, W0 - 810, H2, 'Supplier On-Time by Month', cat=MONTH, ys=[m('Supplier On-Time')], colors=[NAVY], filters=TREND, fixed=True)]),
 dict(id='safety', name='Safety', group='Safety & Environment', head='Safety Dashboard', line='Safety Headline', slicer=('Safety Events', 'Place'), items=[
  kpi(0, 'Injuries', 'Injuries', 'Injury Note'), kpi(1, 'Lost Time Injuries', 'Lost Time Injuries', 'Zero Note', 'Zero Colour'), kpi(2, 'Near Misses', 'Near Misses', 'Report Note'), kpi(3, 'Unsafe Conditions', 'Unsafe Conditions', 'Report Note'), kpi(4, 'Days Lost', 'Days Lost', 'In Period Note'), kpi(5, 'Safety Actions Late', 'Safety Actions Late', 'Action Note', 'Action Colour'),
  box('columnChart', X0, T1, 730, H1, 'Safety Reports by Month', cat=MONTH, ys=[m('Safety Reports')], series=c('Safety Events', 'Event'), colors={'Injury': RED, 'Near Miss': '#F0B45A', 'Unsafe Condition': SKY, 'Spill': '#7F6BB3', 'Fire': '#7A1F14'}, filters=TREND, fixed=True),
  box('barChart', X0 + 740, T1, W0 - 740, H1, 'Safety Reports by Place', cat=c('Safety Events', 'Place'), ys=[m('Safety Reports')], series=c('Safety Events', 'Event'), colors={'Injury': RED, 'Near Miss': '#F0B45A', 'Unsafe Condition': SKY, 'Spill': '#7F6BB3', 'Fire': '#7A1F14'}, order='Safety Reports'),
  box('clusteredBarChart', x3(0), T2, THIRD, H2, 'Causes, Last 12 Months', cat=c('Safety Events', 'Cause'), ys=[m('Safety Reports')], colors=[BLUE], order='Safety Reports', filters=TREND, fixed=True),
  box('tableEx', x3(1), T2, THIRD, H2, 'Open Safety Actions Today', cols=[c('Open Safety Actions', 'Action'), c('Open Safety Actions', 'Owner'), m('Action Days Late', 'Days Late')], widths=[219, 95, 75], shade={'Action Days Late': ('#FFFFFF', '#F1948A')}, order='Action Days Late', fixed=True),
  box('tableEx', x3(2), T2, THIRD, H2, 'Tasks Required by Rule, Still Open', cols=[c('Open Tasks', 'Task'), c('Open Tasks', 'Owner'), m('Task Days Left', 'Days Left')], widths=[180, 130, 75], order='Task Days Left', up=True, fixed=True)]),
 dict(id='energy', name='Energy & Carbon', group='Safety & Environment', head='Energy & Environment Dashboard', line='Energy Headline', items=[
  kpi(0, 'Energy and Water Cost', 'Energy Cost', 'Power Note'), kpi(1, 'Power per 1000 Tablets', 'Power per 1000 Tablets', 'Power Note'), kpi(2, 'Total Carbon', 'Total Carbon', 'Carbon Note'), kpi(3, 'Carbon per 1000 Tablets', 'Carbon per 1000 Tablets', 'Carbon Unit Note'), kpi(4, 'Water Reused', 'Water Reused', 'Water Note'), kpi(5, 'Waste Recycled', 'Waste Recycled', 'Waste Note'),
  box('columnChart', X0, T1, HALF, H1, 'Carbon by Month, Tonnes CO2e', cat=MONTH, ys=[m('Total Carbon')], series=c('Carbon Records', 'Source'), colors={'Grid Electricity': NAVY, 'Natural Gas': '#F0B45A', 'Diesel': '#A9B4C4'}, filters=TREND, fixed=True),
  box('columnChart', x2(1), T1, HALF, H1, 'Energy and Water Cost by Month, INR Lakh', cat=MONTH, ys=[m('Energy Cost')], series=c('Energy Use', 'Utility'), colors={'Grid Electricity': NAVY, 'Natural Gas': '#F0B45A', 'Diesel': '#A9B4C4', 'Raw Water': SKY}, filters=TREND + [('Energy Use', 'Utility', ['Grid Electricity', 'Natural Gas', 'Diesel', 'Raw Water'])], fixed=True),
  box('lineChart', x3(0), T2, THIRD, H2, 'Power by Month, kWh per 1000 Tablets', cat=MONTH, ys=[m('Power per 1000 Tablets')], colors=[NAVY], filters=TREND, fixed=True),
  box('barChart', x3(1), T2, THIRD, H2, 'Waste, kg', cat=c('Waste Made', 'Waste'), ys=[m('Total Waste')], series=c('Waste Made', 'Class'), colors={'Hazardous': RED, 'Non-hazardous': SKY}, order='Total Waste'),
  box('lineChart', x3(2), T2, THIRD, H2, 'Water Reused by Month', cat=MONTH, ys=[m('Water Reused')], colors=['#2A7F9E'], filters=TREND, fixed=True)]),
 dict(id='forecasts', name='Forecasts & Data', group='Forecasts & Data', head='Forecasts & Data Quality', line='Forecast Headline', items=[
  kpi(0, 'Useful Forecasts', 'Useful Forecasts', 'Forecast Note'), kpi(1, 'Machines at Risk', 'Machines at Risk', 'Risk Note'), kpi(2, 'Materials under 14 Days', 'Materials under 14 Days', 'Today Note'), {**kpi(3, 'Good Data', 'Good Data', 'Data Note'), 'fixed': True}, {**kpi(4, 'Rows Checked', 'Rows Checked', 'Data Note'), 'fixed': True}, kpi(5, 'Batches Waiting for QA', 'Batches Waiting', 'Today Note'),
  box('tableEx', X0, T1, 800, H1 + GAP + H2, 'Every Forecast against a Simple Rule, Back-test over 52 Weeks', cols=[c('Forecasts', 'Forecast'), c('Forecasts', 'Made'), m('Better than a Simple Rule', 'Better by'), m('Better, Last 60 Days', 'Last 60 Days'), c('Forecasts', 'Verdict')], widths=[320, 185, 90, 95, 75], bars={'Better than a Simple Rule': '#BFE0C8'}, size=9, row=0, order='Better than a Simple Rule', fixed=True),
  box('clusteredBarChart', X0 + 810, T1, W0 - 810, H1, 'Chance of a Breakdown in 7 Days', cat=c('Machine', 'Machine'), ys=[m('Failure Risk 7 Days', 'Next 7 days'), m('Usual Risk', 'Usual')], colors=[RED, '#C9D3E3'], order='Failure Risk 7 Days', fixed=True),
  box('clusteredBarChart', X0 + 810, T2, W0 - 810, H2, 'Good Rows by Source, since the Feed Started', cat=c('Data Quality', 'Source'), ys=[m('Good Data')], colors=[BLUE], order='Good Data', up=True, fixed=True)])]
# the home page: one tile for each dashboard, with its most important figure and a button
TILES = [('executive', 'EBITDA', 'EBITDA, INR lakh', 'Finance Tile Note', 'EBITDA Colour'), ('stakeholders', 'Figures Better', 'Figures better than last year', 'Year Note', 'Plain Colour'), ('finance', 'Net Sales', 'Net sales, INR lakh', 'Net Sales Note', 'Net Sales Colour'), ('cash', 'Receivables', 'Owed by customers, INR lakh', 'Receivables Note', 'Receivables Colour'), ('sales', 'Sales Growth', 'Growth on last year', 'Growth Note', 'Growth Colour'),
 ('orders', 'Open Order Value', 'Open orders, INR lakh', 'Open Order Note', 'Plain Colour'), ('supply', 'Supplier On-Time', 'Deliveries on time', 'Supplier On-Time Note', 'Supplier On-Time Colour'), ('suppliers', 'Paid over Standard', 'Paid over standard price, INR lakh', 'Paid Note', 'Plain Colour'), ('operations', 'Tablets Packed', 'Tablets packed, lakh', 'Tablets Packed Note', 'Tablets Packed Colour'), ('machines', 'Compression OEE', 'OEE of the tablet presses', 'Machine Tile Note', 'Plain Colour'),
 ('quality', 'Batches Waiting', 'Batches waiting for QA', 'Today Note', 'Plain Colour'), ('people', 'Absenteeism', 'Absenteeism', 'Absence Note', 'Plain Colour'), ('safety', 'Safety Actions Late', 'Safety actions late', 'Action Note', 'Action Colour'), ('energy', 'Carbon per 1000 Tablets', 'kg CO2e per 1000 tablets', 'Carbon Tile Note', 'Plain Colour'), ('forecasts', 'Useful Forecasts', 'Useful forecasts', 'Forecast Note', 'Plain Colour')]
TW, TH = (W0 - 4 * GAP) / 5, 188
PAGES[0]['items'] = [dict(kind='tile', x=X0 + i % 5 * (TW + GAP), y=100 + i // 5 * (TH + 8), w=TW, h=TH, title=next(p['name'] for p in PAGES if p['id'] == k), under=u, value=n, note=t, colour=z, go=k) for i, (k, n, u, t, z) in enumerate(TILES)]
def links(p): return [PAGES[0]] + [t for t in PAGES if t['group'] == p['group'] and t is not PAGES[0]]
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
    if k == 'tile':
        x, y, w, h = at; return [visual(i, x, y, w, h - 34, z, 'card', {'Values': role([m(v['value'], v['under'])])}, dict(labels=obj(fontSize=lit(26), bold=lit(True), color=fill(NAVY), labelDisplayUnits=lit(1), fontFamily=lit('Segoe UI')), categoryLabels=obj(show=lit(True), fontSize=lit(9), color=fill(GREY), fontFamily=lit('Segoe UI'))), frame(v['title'], size=13, pad=30), alt=v['title']),
                visual(i + 'n', x + 6, y + h - 64, w - 12, 24, z + 1, 'card', {'Values': role([m(v['note'])])}, dict(labels=obj(fontSize=lit(9), color=paint(v['colour']), fontFamily=lit('Segoe UI')), categoryLabels=obj(show=lit(False)), wordWrap=obj(show=lit(False))), frame(None, False, background=None), alt=v['note']), button(i + 'b', x, y + h - 30, w, 28, z + 40, 'Open', v['go'], False)]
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
def button(i, x, y, w, h, z, text, page, on): return visual(i, x, y, w, h, z, 'actionButton', None, dict(icon=[{'properties': dict(shapeType=lit('blank'), show=lit(False)), 'selector': {'id': 'default'}}], text=[{'properties': dict(show=lit(True))}, {'properties': dict(text=lit(text), fontSize=lit(10), bold=lit(on), fontColor=fill('#FFFFFF' if on else NAVY), horizontalAlignment=lit('center')), 'selector': {'id': 'default'}}], fill=[{'properties': dict(show=lit(True))}, {'properties': dict(fillColor=fill(NAVY if on else '#E6ECF6'), transparency=lit(0)), 'selector': {'id': 'default'}}], outline=obj(show=lit(False))), {**frame(None, False, background=None), 'visualLink': obj(show=lit(True), type=lit('PageNavigation'), navigationSection=lit(page))}, alt=f'Go to {text}')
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
        near = links(p)
        for a, t in enumerate(near if len(near) > 1 else []): put(button(f'go{t["id"]}', 1264 - (len(near) - a) * 128 + 4, 10, 124, 28, 5 + a, t['name'], t['id'], t is p))
        s2 = p.get('slicer'); put(visual('line', X0, 56, 800 if s2 else 980, 34, 12, 'card', {'Values': role([m(p['line'])])}, dict(labels=obj(fontSize=lit(12), color=fill(INK), fontFamily=lit('Segoe UI')), categoryLabels=obj(show=lit(False)), wordWrap=obj(show=lit(True))), frame(None, False, background=None)), slicer('period', 1014, 58, 250, 'Periods', 'Period', 13, 'Latest closed month', 'Period'))
        if s2: put(slicer('second', 824, 58, 180, *s2, 14))
        for a, v in enumerate(p['items']): v['id'] = f'v{a:02d}'; put(*draw(v, 20 + a * 2))
        put(visual('foot', X0, 690, W0, 24, 90, 'card', {'Values': role([m('Footer')])}, dict(labels=obj(fontSize=lit(9), color=fill(GREY), fontFamily=lit('Segoe UI')), categoryLabels=obj(show=lit(False))), frame(None, False, background=None)))
        j(f"pages/{p['id']}/page.json", {'$schema': S_ + 'page/2.0.0/schema.json', 'name': p['id'], 'displayName': p['name'], 'displayOption': 'FitToPage', 'height': 720, 'width': 1280, 'objects': dict(background=obj(color=fill(PAGE), transparency=lit(0)), outspace=obj(color=fill(PAGE), transparency=lit(0))), 'visualInteractions': [dict(source='period', target=q, type='NoFilter') for v in p['items'] if v.get('fixed') for q in ([v['id'], v['id'] + 'n'] if v['kind'] == 'kpi' else [v['id']])]}); n += len(vs)
    (out / 'definition.pbir').write_text(json.dumps({'$schema': 'https://developer.microsoft.com/json-schemas/fabric/item/report/definitionProperties/1.0.0/schema.json', 'version': '4.0', 'datasetReference': {'byPath': {'path': '../Plant PH01.SemanticModel'}}}, indent=2)); platform(out, 'Report'); return n
def build(home=M.HOME, folder='C:\\PlantPH01\\data'):
    home = Path(home); s = P.PowerBI(home); s.read(); T = s.tables(); s.db.close(); out = home / '10_powerbi'; new = Path(tempfile.mkdtemp())
    model(new / 'Plant PH01.SemanticModel', T, folder); n = report(new / 'Plant PH01.Report'); (new / 'Plant PH01.pbip').write_text(json.dumps({'$schema': 'https://developer.microsoft.com/json-schemas/fabric/pbip/pbipProperties/1.0.0/schema.json', 'version': '1.0', 'artifacts': [{'report': {'path': 'Plant PH01.Report'}}], 'settings': {'enableAutoRecovery': True}}, indent=2)); (new / '.gitignore').write_text('**/.pbi/localSettings.json\n**/.pbi/cache.abf\ndata/\n')
    files = 0; old = home / 'logs' / 'old_powerbi' / f'{dt.datetime.now():%Y-%m-%d_%H%M%S}'
    for d in ('Plant PH01.Report', 'Plant PH01.SemanticModel'):                  # a visual that is no longer used would still show in Power BI, so the old project moves away
        if any(f.is_file() and '.pbi' not in f.parts and not (new / f.relative_to(out)).exists() for f in (out / d).rglob('*')): old.mkdir(parents=True, exist_ok=True); os.replace(out / d, old / d)
    for f in sorted(new.rglob('*')):
        if f.is_file(): t = out / f.relative_to(new); t.parent.mkdir(parents=True, exist_ok=True); t.write_bytes(f.read_bytes()); files += 1
    shutil.rmtree(new, ignore_errors=True); return f'{len(T)} tables, {len(RELATIONS)} relationships, {len(ALL)} measures, {len(PAGES)} pages, {n} visuals, {files} files'
if __name__ == '__main__': a = argparse.ArgumentParser(); a.add_argument('--home', default=str(M.HOME)); a.add_argument('--folder', default='C:\\PlantPH01\\data'); a = a.parse_args(); print('Power BI project:', build(a.home, a.folder))
