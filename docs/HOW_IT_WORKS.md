*Notes of the running copy. Paths are inside `pipeline/`, or `demo_run/` after the demo.*

# Plant pipeline: intake, checks, fixes and master database

Receives the daily plant files, checks that each file is whole, new and for the right day, and keeps a safe copy.
All data is synthetic. Stage 3, further down, checks the values inside.

## How it works

1. Files arrive in `0_landing`. The intake reads them and never changes or deletes them.
2. Each file is copied, checked, and given one result.
3. Good files go to `1_raw/<source>/<year>/<month>/` as a read-only copy with a version number. Nothing is overwritten.
4. Files that cannot be used go to `2_quarantine` with a note that says why.
5. The run compares what came with what should have come, writes `logs/latest_report.md`, and sends a short report to n8n.

| Result | Meaning | What you do |
|---|---|---|
| ACCEPTED | All file checks passed | Nothing |
| HELD | Looks wrong but might be true, for example few rows or an early end | Approve or discard it |
| REJECTED | Cannot be used: damaged, cut off, wrong plant, missing column | Ask the source to send it again |
| DUPLICATE | Same data as a file already in | Nothing |

A file that changed in the last 60 seconds waits for the next run, because it may still be downloading. A file for a day that has not ended waits until after midnight.

## The twenty-two sources

| Source | What it holds | How it arrives | Due by | Each file holds | Critical |
|---|---|---|---|---|---|
| scada_equipment | Machine readings every 15 minutes, 24 machines | Same file name, replaced each morning | 06:30 | 1 day | yes |
| scada_rooms | Room temperature, humidity and pressure | Same file name, replaced each morning | 06:30 | 1 day | yes |
| utilities | Electricity, gas, water and steam | Same file name, replaced each morning | 07:00 | 1 day | no |
| sap_production | Production orders, batches, process steps and in-process readings | New Excel file with the date in its name | 06:30 | last 7 days | yes |
| sap_materials | Stock movements, material lots and material used | Same Excel file name, replaced each morning | 06:30 | last 7 days | yes |
| sap_purchasing_sales | Purchase orders and dispatches | Same Excel file name, replaced each morning | 07:00 | last 7 days | no |
| sap_maintenance | Maintenance orders, breakdowns, stops and spare parts | Same Excel file name, replaced each morning | 07:00 | last 7 days | yes |
| quality_lab | Inspections, test results, deviations and actions | New Excel file with the date in its name | 07:00 | last 7 days | yes |
| hr_attendance | Attendance by employee and shift | New CSV file with the date in its name, working days only | 09:00 | 1 day | no |
| sap_master | Products, materials, recipe, suppliers, customers, equipment, rooms, employees and spare parts | New Excel file every Monday morning | 08:00 | full list | yes |

SAP and lab files hold the last 7 days, so one missed day is filled by the next file. SCADA, meter and HR files hold one day, so a missed day stays open until someone resends it.
Times use this computer's clock. Change sources, times and limits in `settings/sources.json`; no code change is needed.

| finance_budget | Cost budget of the month, sales budget of the financial year | New Excel file before each month | 1st | 1 month | no |
| finance_close | Ledger cost of the closed month | New Excel file after the month ends | 5 days after | 1 month | no |

Seven business files joined on 27 December 2026. In `settings/sources.json` the line `starts_on` says from which day a file is expected, so the days before are not reported as missing.

| Source | What it holds | How it arrives |
|---|---|---|
| sap_operations | Confirmed output and scrap, machine capacity | New Excel file every day |
| sap_procurement | Purchase requisitions, supplier quotations | New Excel file every day |
| sap_sales_orders | Customer orders | New Excel file every day |
| sap_billing | Invoices, invoice lines, returns | New Excel file every day |
| sap_payments | Money received and paid | New Excel file every day |
| sap_ledger | Accounts, cost centres, journal lines | New Excel file every day |
| sap_marketing | Campaigns, spend, enquiries | New Excel file every day |

`generator/business_tables.py` makes their history from the plant data, and `python3 code/load.py extend --dataset dataset` takes it in through the same checks.

Daily and batch totals such as `inventory_daily`, `batch_costs` and `equipment_performance_daily` are calculated in later stages. Employee pay is left out on purpose.

## Commands (run inside this folder)

```
python3 code/intake.py run
python3 code/intake.py status
python3 code/intake.py approve 12 --by "Name" --reason "Checked with the plant"
python3 code/intake.py discard 12 --by "Name" --reason "Wrong export"
python3 code/intake.py recheck 12        after you changed a setting
python3 code/intake.py verify            proves no raw copy was changed or lost
```

## Try it

The folder already holds 14 played mornings (data for 8 to 21 December 2026) with planned faults. Next day:

```
python3 code/deliver_day.py --day 2026-12-22
python3 code/intake.py --now 2026-12-23T09:10 run
```

`deliver_day.py` stands in for SAP, SCADA, the lab and HR. Add `--fault scada_equipment=cut` to see a failure. Tests: `python3 code/test_intake.py`.

## Schedule on this Mac

On since 22 December 2026: 06:35, 07:05, 08:05 and 09:05, and once when the Mac wakes if it was asleep. The test run passed.
This folder lives in the home folder because macOS blocks scheduled programs from reading the Desktop. `Pipeline` in the project folder is a shortcut to it, and `dataset` here is a shortcut to the pharma dataset.
To stop it, double-click `schedule/turn_off_schedule.command`. Results go to `logs/schedule_output.txt`.

## n8n (outside this Mac)

- **Plant Intake Monitor** receives each run report, saves it, opens alerts and closes them when solved.
- **Plant Intake Alarm** runs at 09:30 Dublin time. If no report came, it opens a critical alert. This works even when this Mac is off.

Connected since 22 December 2026. This Mac signs each report with a private key in `settings/signing_key.pem`, and n8n checks the signature with the matching public key. Never share or move the private key.
The alarm sends you an email when something is wrong. The email step went live on 22 December 2026.

**Plant New Problem Helper** answers questions about problems nobody has solved. See The AI step below.

Reports hold counts, dates, file states and reasons. They hold no plant readings and no employee details. If n8n cannot be reached, reports are kept and sent at the next run. `n8n/` holds copies of the four workflows, without accounts or addresses.

## Stage 3: Python checks

Runs right after the intake. No AI and no tokens. About one second a day.

| Outcome | Meaning |
|---|---|
| Passed | The row goes to `3_checked/checked.db` |
| Flagged | The row passes with a mark in `_flags`, for example an unusual price |
| Value not trusted | One sensor value is left blank and marked. It is never guessed |
| Held | The row waits. The next SAP file often brings it right and closes it by itself |
| Waiting | A good row whose parent row is held |
| Copy dropped | The same record sent twice |
| Format fixed | Only safe fixes: spaces, letter case, clear dates and numbers. Each is logged |

What it checks: blanks, numbers and dates, allowed values, codes, limits, 78 rules between fields, 65 links between tables, duplicates, records changed after closing, unit changes, silent machines, blank, frozen and jumping sensors, and whether SAP, SCADA, stock and HR agree with each other.
A long rise in a sensor is kept and marked REAL CHANGE?, because it may be a real machine problem.
If more than 20% of a table is wrong, nothing from that table passes and the n8n alarm is told.

```
python3 code/check.py status              latest report, also in logs/latest_check_report.md
python3 code/check.py explain 12          one problem with its original row
python3 code/check.py learn --dataset dataset     learn normal ranges again from history
python3 code/test_check.py                the tests
```

`settings/checks.json` holds every rule. `settings/known_problems.json` holds every known cause and how to stop it. A problem that is not in that list is reported as new; that is the only kind the AI step will see later.

Score on 15 days (8 to 22 December 2026) against the hidden fault log: 16 of 16 sensor faults found, 29 of 29 duplicates, no false alarms. The faults were planted by the same project, so real plant data will be harder.

## Stage 4: Fixes, only when a person approved them

After each run, held rows are written to `4_decisions/problems_to_decide.xlsx`. Fill in the yellow boxes, save and close it. The next run reads the answers.

| Decision | What happens |
|---|---|
| USE SUGGESTION | Takes the value worked out from the same row, or the closest known code |
| USE AI VALUE | Takes the value in the purple columns. It has already passed every check |
| CORRECT | Takes the value you write |
| ACCEPT | Keeps the odd value because it is true. The row carries a mark |
| REJECT | Leaves the row out for good |
| LEAVE | Nothing yet |

Write yes under Every time and the answer becomes a saved fix in `settings/saved_fixes.json`, with your name. From then on it runs by itself.

Safety: a fix needs a name, a date and a reason. A fixed row must pass every check again. Each saved fix has a limit of rows per file. Every value before and after is logged. Lab results, batch decisions and other quality evidence can never be changed here, only in the source system. Raw files never change. No saved fixes exist yet, because no row needed one.

## The AI step: only for new problems

Fixed rules solve known problems and cost nothing. AI is asked only when no rule, no saved fix and no confirmed cause has an answer. AI never changes data. It fills the purple columns in `4_decisions/problems_to_decide.xlsx`, and you decide.

```
python3 code/ai.py ask --dry     shows what would be sent, and sends nothing
python3 code/ai.py ask           done by every scheduled run
python3 code/ai.py status        calls, tokens, and how often people agreed with AI
python3 code/test_ai.py          the tests; they replay real answers and use no tokens
```

1. Similar problems become one question, with evidence from linked records.
2. The question is signed on this Mac and sent to n8n, which asks Claude (`claude-haiku-5-5`) with n8n credits.
3. A suggested value is tried here against every check. A value that fails is thrown away.
4. You decide in the form. In the sheet New causes you confirm or rewrite a cause. It is saved in `settings/confirmed_causes.json` and used from then on.

- Never sent: names, employee numbers, attendance, lab results and other quality evidence. Sent: the held row without those fields, so order values and prices do leave this Mac.
- Text inside the data is never followed as an instruction.
- Limits in `settings/ai.json`: 8 questions per run, 3 of one kind, 6 calls a day. n8n stops at 20 calls a day. `"on": false` switches AI off. If AI cannot be reached, everything else runs as before.
- Tested on 13 planted faults: 8 right values, 5 times it said ask the source, no wrong value. This is a small test on faults planted by the author, and the instructions and evidence were improved after the first 8 answers. The agreement score in `ai.py status` is the real proof over time.
- About 800 tokens per question.

## Stage 5: Master database

`5_master/master.db` (SQLite) is the one place dashboards, SQL and forecasts read from.

```
python3 code/load.py run        done by every scheduled run
python3 code/load.py status     last loads and health
```

- A load is all or nothing. Links, row counts and totals must agree with the checked data, or nothing changes and the n8n alarm is told.
- `_change_log` keeps every changed value. A backup is made before each load.
- `data_quality_daily` and `data_problems` are ready for a data quality page. Ready views: `v_batches`, `v_stock_now`, `v_downtime_daily`, `v_sensor_hourly`, `v_data_quality`.
- `monthly_costs`, `cost_budget` and `sales_budget` come from the two finance files. An approved AOP fills their budget columns. `production_plan` holds history only.

Proof: history plus 15 daily deliveries gave all 675,603 records the plant has for these 34 tables, apart from 151 duplicate sensor rows dropped on purpose. The only other differences are sensor values blanked because they could not be trusted.
Two faults in the daily files were found this way and fixed: HR sent nothing for Sunday call-outs, and SAP did not send old lots again when they were rejected later. Ask for the same in a real plant: exports must follow the date of change, not the date of creation.

Tests: `test_intake.py` (46), `test_check.py` (65), `test_fix_load.py` (32), `test_ai.py` (31), `test_mis.py` (24), `test_finance.py` (13), `test_month_end.py` (13), `test_summary.py` (31), `test_review.py` (15), `test_feed.py` (12), `test_audit.py` (16), `test_powerbi.py` (15), `test_ask.py` (42), `test_quality.py` (24), `test_business.py` (21), `test_plan.py` (23), `test_aop.py` (15), `test_esg.py` (24), `test_dept.py` (12), `test_backup.py` (8), `ml/test_ml.py` (65), `ml/lab/test_lab.py` (6).

## Data monitor

`python3 code/monitor.py run` writes `12_quality/Monitor.html` and `Data_Quality_Report.xlsx`: files received and missing, rows held, failed jobs, reports still waiting to be sent, runs that were cut off. `python3 code/register.py run` lists every dataset and link in `Dataset_Register.xlsx`. `run_intake.command` keeps the Mac awake while it works.

`settings/connectors.json` lists links to real systems such as SAP. All are switched off, and `code/connect.py` does nothing for a link that is off.

## MIS workbooks

`7_mis/Daily_MIS.xlsx` has the dates across and `7_mis/Monthly_MIS.xlsx` has the months across. Both have a Summary and twelve department sheets: Operations, Quality, Engineering, Utilities, Manpower, Procurement, Stock, Sales, Sales & Cash, Safety, Environment and Finance. Every scheduled run makes both again after a good load.

```
python3 code/mis.py run        make both now
python3 code/mis.py status     when they were made, and did the checks pass
python3 code/test_mis.py       the tests
```

- Type another date (or choose another month) in the yellow box on the Summary and every sheet follows.
- FTD is the day, MTD the month to date, LMTD the same days last month, YTD the financial year to date, LY last year.
- Both files are made from the same daily figures in one run, so they agree. There are no links between the two files that could break.
- Do not keep notes in them, because every run replaces them. If one is open in Excel, both wait for the next run.
- Money is in INR lakh, tablets in lakh. OEE and yield are never averages of days.
- Fixed cost comes with the month-end file. Budget is compared with complete months only.
- Sales & Cash shows the order book, enquiries, billing, money in and out, what customers owe, how late it is, and marketing. An invoice due today is not late yet.
- 31 totals are worked out a second way in every run; see `7_mis/status.json`. `7_mis/archive` keeps the last version of each month.
- A batch that is packed, coated or dried a second time counts once. Until 25 December 2026 it counted twice, so tablets packed was 0.7% to 2.2% too high in 11 of 33 months (15 batches; October 2026 showed 853.71, correct is 841.47 lakh). The test of the assistant found it.
- `code/vendor` holds a copy of xlsxwriter (BSD licence), used only if it is not installed.

### Finance workbook

`7_mis/Finance_MIS.xlsx` is made by `code/finance.py` after the MIS files in every run. Choose a month in the yellow box on Dashboard and every sheet follows: P&L, Budget vs Actual, Cost Sheet, Product Margin, Working Capital. All figures are formulas over the sheet Master, which is written from `5_master/master.db`.

- It opens on the last month that has a month-end cost file. An open month shows sales, material, power, fuel and maintenance; it is judged against its budget for the days gone, and Required Rate is what the days left must bring. Profit stays blank until the month-end file arrives. Year to date covers closed months only.
- Finished goods and work in progress are valued at material cost. The P&L ends at EBIT: interest and tax are not in the plant data. Marketing spend and customer receipts are on the Sales & Cash page of the MIS. The sales budget exists for FY2026-27 only.
- Budget vs Actual splits the revenue variance: volume at the budget price, and the rest is price. Reconciliation puts the ledger next to the plant's own records.
- Tests: `python3 code/test_finance.py` and `python3 code/test_month_end.py`. Result of the last run: `7_mis/finance_status.json`.

### Planning workbooks

`code/plan.py` makes six more Excel files in `7_mis` after the forecasts, in about 2 seconds. The sums are in `code/plan_data.py`, the assumptions in `settings/plan.json`.

| File | What it answers |
|---|---|
| `Action_List.xlsx` | What needs a person today, who does it and by when. Usual Range shows 25 figures against their own past |
| `Profit_Analysis.xlsx` | Why EBIT moved against budget, last month or last year. Margin per packing hour, the year end, and late entries |
| `Money_Lost.xlsx` | Nine kinds of loss in INR lakh, ranked, by month, batch and machine |
| `Cash_Forecast.xlsx` | Money in and out for 13 weeks, every open invoice and bill, and how far past forecasts were off |
| `What_If.xlsx` | Three cases side by side: volume, price, cost, yield, days to pay |
| `Decision_Log.xlsx` | What was decided, and what the figure did after it |

- Type only in yellow cells. The next run reads them and puts them into the new file. A file that is open in Excel waits for the next run. A file that cannot be read is never replaced. `archive/<file>_before.xlsx` is the version before the last run.
- Cash Forecast needs the bank balance once, in the yellow cell. The plant data holds none. Until then the line is called Running Total.
- A closed month is written into `7_mis/locked_months.json` once. Profit Analysis uses those figures for good, and a later change shows up on the sheet Late Entries. Finance_MIS still shows the live figures. To close a month again, delete its lines in that file.
- The cash range held 8 to 9 of 10 past weeks. It covers customers and suppliers only. Wages, bills and GST are put on fixed days from `settings/plan.json`, and there is no record to test them against.
- Worth so far in the Decision Log is the change of the figure times its value. It does not prove that the decision caused it.
- EBIT does not include marketing cost (about 8 lakh a month). The cash forecast does.
- Tests: `python3 code/test_plan.py` (23). Result of the last run: `7_mis/plan_status.json`.

### Department files

`code/dept.py` makes three workbooks after every run. A department head needs only one of them. Result: `7_mis/dept_status.json`, 21 totals against the MIS.

| File | Sheets |
|---|---|
| `Operations_Report.xlsx` | Summary, Batches Now, Plan, Machines, Stops, People, Batch Register |
| `Procurement_Report.xlsx` | Summary, To Buy, Open Orders, Bills to Pay, Suppliers, Prices, Quotations, Order Register |
| `Sales_Report.xlsx` | Summary, Open Orders, Stock to Sell, Customers, Products, Money to Collect, Enquiries, Returns and Campaigns, Order Register |

- Summary compares the day, the month so far with the same days of last month, and the year so far with the same days of last year.
- Open work is sorted with the most urgent row first. The registers hold every record of the financial year, newest first, with filters.
- To Buy uses the use per day and the reorder point of the daily forecast. Order by is the day the stock, the lots in test and the open orders fall to that point.
- In Open Orders of the sales file the released stock goes to the order asked for first. An order that needs a batch still in test says so.
- Hours Behind compares a batch with the middle value of the last 90 days for the same product and step.
- The files show the plant's data and decide nothing. No employee is named.
- Tests: `python3 code/test_dept.py` (12).

### Safety and ESG

Three more SAP-style files arrive every day from 29 December 2026. They are laid out like exports of an environment, health and safety system. The column names are my own, not SAP fields.

| File | Tables |
|---|---|
| `sap_safety` | Injuries and near misses, safety actions, work permits, safety rounds, dust and noise tests, training |
| `sap_environment` | Carbon, effluent, waste |
| `sap_esg` | Compliance calendar, supplier reviews |

`generator/esg_tables.py` makes them from what the plant already has. Carbon and water come from the meters, permits from maintenance orders, waste from rejected tablets and batches, and hours from attendance. The checks hold a row that does not agree with those records.

- `code/esg.py` makes `Safety_Report.xlsx` and `ESG_Report.xlsx` after every run. Result: `7_mis/esg_status.json`.
- The MIS has two new pages, Safety and Environment. The assistant answers from the same figures.
- Grid power uses the average of the Indian grid for each year: 0.710 kg CO2 per kWh for 2024-25 and 0.675 for 2025-26 (CEA). The 2025-26 factor stays until a newer one is out. When a new factor comes, change it in the source of the file, not in the report.
- The cleaner grid lowers carbon without any work in the plant. The Carbon sheet therefore shows a second column with one factor for all months.
- An injury is health data. No name and no employee number is kept with it, and the AI step never sees these rows.
- Hazardous waste may stay in the store for 90 days. The Action List warns from day 75.
- Assumptions: 3 mg/m3 dust, 85 dB(A) noise, 36 MJ per SCM of gas, the dates of the compliance calendar and the points for suppliers.
- Not in it: scope 3, cooling gas, contractor hours, gender, cost of waste. The sheet BRSR Core lists what is missing.
- Tests: `python3 code/test_esg.py` (24).

### Annual Operating Plan (AOP)

`code/aop.py` makes `7_mis/AOP_<year>.xlsx` from October to March, for the financial year that comes next. It starts from the last 12 closed months and the speed at which prices, wages and volumes moved.

| Sheet | What it holds |
|---|---|
| Summary | The year at a glance, what moves EBIT from this year's outlook to the plan, and what to check before approval |
| Assumptions | One yellow cell for each assumption. Empty means: use the trend |
| Initiatives | What each action would change, how much of it is counted, and from which month |
| Key Matrix | Every figure by month and quarter, next to last year and this year's outlook |
| Sales, Production, Material Plan | Quantity, price, revenue; batches, stock and machine load; every material with price and first order day |
| Manpower, Cost Plan, P&L, Cash Flow, Capex | People by department, energy, repairs, profit, working capital and cash |
| Targets, Risks | Targets by quarter with weights; what EBIT loses if something goes wrong |

How it is approved:

1. While Status is Draft, every morning run renews the base and keeps what was typed.
2. Set Status to Approved and type a name. The next run writes the plan to `7_mis/aop_<year>.json` and leaves the Excel file alone.
3. From April the budget file of the new year carries these numbers, so Finance MIS, Monthly MIS, Profit Analysis, the review packs and Power BI all compare with the plan. In a real plant the finance team would send the same file.
4. Setting Status back to Draft works until the year starts. 45 days before, the Action List asks for the approval.

- EBIT leaves out marketing, as in the other reports. The plan shows EBIT after Marketing on its own line.
- The savings of the initiatives are counted as material saved, less any higher price. The digital twin shows more, because it values each lost tablet at its selling price. With 27% of the packing hours free, a failed batch can be made again, so the plan does not count that.
- There is no capex and no bank balance in the plant data. Both wait for a number in a yellow cell. Interest and tax are not planned.
- Working days: Sundays are exact; holidays and the March shutdown are taken from the last full calendar year.
- Rehearsed on the plant model: approved in December, played on to May 2027. The April budget in Finance MIS was the plan, line by line. The outlook for 2026-27 made in December was INR 883 lakh, the year closed at 900.
- Tests: `python3 code/test_aop.py` (15). Result of the last run: `7_mis/aop_status.json`.

## Stage 6: Analysis and forecasts

`ml/` reads the master database and never writes to it. Results go to `6_analysis/`. Open `6_analysis/report.html` in any browser, or `actions_today.xlsx`.

```
python3 ml/run.py setup --dataset "<dataset folder>"    once: keeps the hourly sensor history
python3 ml/run.py daily                                 done by every scheduled run, about 25 seconds
python3 ml/run.py full                                  learns again, about 6 minutes; happens by itself every 7 days
python3 ml/test_ml.py                                   checks
```

| Kind | File | What it gives |
|---|---|---|
| Exploratory, descriptive, statistical | `ml/explore.py` | Profile of every column, monthly figures, Pareto, OEE, 18 tests with false alarms held at 5%, control charts, Ppk, machine lifetimes (Weibull), trends, natural groups |
| Diagnostic | `ml/diagnose.py` | Cause of each failed batch, drivers of each forecast, hours lost, unusual batches and days |
| Predictive | `ml/predict.py` | 25 forecasts, each tested on four 2026 quarters it never saw and compared with the best simple rule |
| Causal | `ml/causal.py` | Six questions, each with checks that could prove the answer wrong |
| Prescriptive | `ml/prescribe.py` | Material limit, power limit, service days, orders, product changes, with money and range |

### New since 28 December 2026

| What | File | What it does |
|---|---|---|
| Honest ranges | `ml/trust.py` | The 90% range comes from the errors a forecast really made in the last year. In the back-test the ranges of cost, late deliveries and demand held 81%, 82% and 84% of the time before, and 90%, 92% and 90% now. Raw material use stays at 86% |
| Alarms by money | `ml/trust.py`, `settings/ml_money.json` | A risk becomes an alarm only when acting should save more than it costs. Costs come from the plant's own books; write a number in the settings to use yours |
| Fewer warnings | `ml/run.py` | A model gets a warning only when its error has grown. Changed inputs alone are noted, not shouted. The number of warnings went from 18 to 0 |
| Known orders | `ml/predict.py` | Open customer orders make the error of the demand forecast 14% smaller. Capacity and quotation data did not help for certain, so they are left out |
| "I don't know" | `ml/trust.py` | An item unlike anything learned gets no number. In the back-test this happened mostly in January to March 2026, when the first coarse lots of SUP-02 came |
| Batch advisor | `ml/advise.py` | Which released lots to use and where to stop the granulator. A person approves it |
| What changed | `ml/watch.py` | Compares every machine and supplier with its own past, without being told where to look |
| Blind challenge | `ml/lab/challenge.py` | 54 random faults hidden in 40 plants, key sealed first. 39 found at the right place. 82 of its 151 reports were false alarms |
| Digital twin | `ml/lab/twin.py` | The year 2027 in 20 futures, with and without the advice |

```
python3 ml/lab/challenge.py new --folder try1 --plants 10     hides new random faults (about 2 minutes)
python3 ml/lab/challenge.py find --folder try1                looks for them
python3 ml/lab/challenge.py open --folder try1                opens the key and counts
python3 ml/lab/twin.py --futures 8 --out try1.json            the digital twin (about 10 minutes)
python3 ml/lab/test_lab.py                                    checks of both
```

The open orders in this data were made from the dispatches, so real orders would help the demand forecast less. The kinds of hidden fault were chosen by the author; `challenge.py add --file mine.json` takes faults written by someone else. The twin runs on the same equations that made the data, so a real plant would gain less.

- Only forecasts marked USE beat a simple rule clearly. The others are shown as weak or not to be used.
- `6_analysis/analysis.db` holds every result as a table for Power BI. `predictions` keeps the first forecast of each item and adds the real result later. It is never rewritten.
- A fault in this stage never touches the master database and is written in the table `runs`.
- Needs pandas, scikit-learn, scipy, statsmodels and openpyxl. Anaconda has them.
- Honest limits: the problems were planted by the same person who wrote the analysis, so this was not a blind test. Six of seven were found; the extra wear of dryer FBD-01 was missed. The design was improved while looking at the 2026 scores, so live results may be a little lower. The Saturday, Sunday and holiday pattern is known; future public holidays are not.

## Known limits

- SQLite suits one plant and a few readers. For five plants move the master to PostgreSQL; the tables stay the same.
- If a replaced one-day file is overwritten before the intake runs, that day is lost here and must be resent. Run it several times each morning.
- Raw copies are read-only and checked by fingerprint, but an administrator of this Mac could still change them. A real plant should use locked storage.
- The name on an approval is typed in, not proved by a login.
- HR and master files hold employee details. Keep them on this Mac.

If you import the workflow copies into a new n8n account, first create three data tables, `plant_intake_runs`, `plant_intake_alerts` and `plant_ai_log`, with the columns listed inside the workflows, and choose them again in each data table step.

### Closing a month

1. The budget file `PH01_finance_budget_2027-01-01.xlsx` arrives before the month starts, the ledger file `PH01_finance_close_2026-12-31.xlsx` within 5 days after it ends. Both go into `0_landing` like any other file.
2. A month closes only when all nine cost heads are in and passed their checks. A missing head, a wrong period or a wrong sum leaves it open.
3. A closed month cannot be changed quietly. A restated cost waits for your decision. This lock covers months closed through these files, not the older history.
4. If the ledger and the plant's records differ, the difference turns red and the n8n report says FINANCE CHECK FAILED.

The sales budget is synthetic: last year's volume evened out over three months plus 5%, at last year's fourth-quarter price plus 2%. The December cost budget is the dataset's, brought back from 22 days to the full month.

## Backup

`code/backup.py` makes one zip a week that is enough to bring the whole plant back: raw files, databases, forecast history, models, decisions, finished packs, settings and the program. It opens the zip, reads the databases back and compares the rows before it counts. The last three are kept.

- Put a folder on another drive into `settings/backup.json`. Until then the zip stays on the same Mac, and that does not help if the Mac is lost.
- The signing key and `local.json` are never in the zip.
- To go back: unzip it into an empty PlantPipeline folder and run `run_intake.command`. The reports are written again in that run. The alarm service and the AI step need the setup steps again, because their keys are not in the zip.

## When a run is slow

`logs/run_times.txt` holds start and end of each run. A line SLEPT gives the seconds the Mac was asleep in the middle. The monitor turns it into a warning. A normal first run takes one to two minutes, and about ten more on the day of the week when the models learn again.

## Audit files

When a month closes, `9_audit/<year>/<month>/` gets a new set of seven Excel files for the financial year to that month: index, operations, quality, procurement, inventory, finance and data records. The last full year has its own set.

- Every register holds all records of the period, not a sample. The auditor picks the sample.
- `Control Totals` in the index compares the count and total of each register with a second reading of the master database. `Tie-Out` compares registers with each other and with the P&L. If one does not agree, no file is made.
- `Audit Tests` shows each test with the number of records tested, also when nothing was found. `Exceptions` lists every hit. Type the answer in the yellow column; the next set of the year brings it along.
- `Request List` also names the documents that this system does not hold, such as the general ledger, bank statements, signed batch records and licences. The departments add them.
- The test limits are in `settings/audit.json`. They are assumptions; set them to yours.
- `fingerprints.csv` holds the SHA-256 of each file on the day it was made. Typing in a file changes its fingerprint, so give the auditor the file first and answer in a copy.
- All data is synthetic. The files show how an audit file is built; they are no proof of compliance.

```
python3 code/audit.py run                                       the sets that are due
python3 code/audit.py run --from 2026-07-01 --to 2026-09-30     any closed months
python3 code/audit.py verify                                    were files changed after they were made
python3 code/test_audit.py                                      the tests
```

## Daily feed

There is no real plant behind this project, so `code/feed.py` plays the part of SAP, SCADA, the lab, HR and finance. Each morning, before the intake, it puts the files of the day before into `0_landing`.

- The records come from the same synthetic plant model as the dataset, run on from 23 December 2026 to 31 December 2027. Batches that were open on 22 December go on from where they stood; the published records do not change.
- All days were made in one go and wait in `feed/`. Each morning only what was known at the end of that day is sent, so forecasts never see the future.
- If the Mac was off, the missed days are sent one by one, oldest first.
- The model has its own trouble: material shortages, breakdowns, sensor gaps, rejected batches. Some mornings a file is held and waits for a person. That is on purpose.
- 30 days before the end, the run says that the data is running out.
- When real systems send the files, set `"on": false` in `settings/feed.json`.

```
python3 code/feed.py status
python3 code/feed.py run
python3 code/test_feed.py
```

## Review meetings

`8_reviews/` gets one pack for every finished week, month, quarter and financial year: an Excel workbook, a PowerPoint deck and a Word report. All three show the same figures.

- A week is ready when its Sunday is loaded. A month, quarter or year is ready when its costs are closed.
- A finished pack is a record. The run never changes it. Type Status and Remarks in the yellow boxes of `Action Plan` in the Excel file; the next pack of the same kind shows them under `Action Taken`.
- Targets, responsible heads and due days are in `settings/review.json`. Budget and plan come from the plant data; the other targets are assumptions, so change them to yours. The new targets count from the next pack.
- To change the look of the deck, open `settings/review_template.pptx` and change the slide master.
- Complaints, recalls, audits, inspections, change control, stability, training and safety are not in the plant data. The Word report has an empty table for the departments to fill in.
- All figures are synthetic. The packs are not GMP records.

```
python3 code/review.py run                                      every pack that is due and not made yet
python3 code/review.py run --kind monthly --period 2026-10-15   the pack of the month with that day
python3 code/review.py run --kind weekly --again                make it again; this replaces the pack and your remarks in it
python3 code/test_review.py                                     the tests
```

## Daily summary

`7_mis/Daily_Summary.pptx` is the last step of the morning run. The same file is made new once for each new data day, and every day's deck is kept in `7_mis/archive`. Six slides: the day, output, sales, cost, risks, actions. Without forecasts of the same day the risk slide is left out.

- All charts are real PowerPoint charts that you can edit. Do not edit the deck itself if you want to keep the change: the next new day replaces it.
- To change the look, open `settings/summary_template.pptx`, change the slide master (colours, fonts, title), and save. Every new deck follows.
- If the deck is open in PowerPoint it is left alone, and the next run makes it.
- `code/vendor/python_pptx` is the PowerPoint writer (MIT licence), used only if none is installed. It needs lxml and Pillow, which Anaconda has.

```
python3 code/summary.py facts           the facts, sends nothing
python3 code/summary.py run --again     make it again for the same day
python3 code/test_summary.py            the tests; no network, no tokens
```

- Python works out every figure and every action. AI (`claude-haiku-5-5`, n8n workflow Plant Daily Summary) only writes the title of slide 1 and 3 to 5 sentences in its speaker notes.
- Every number in a sentence must stand in the facts that the sentence names. If one does not, or a sentence claims compliance, the whole AI text is thrown away, in n8n and again on this computer.
- Without AI or n8n the deck is made with Python's own sentences.
- Machine, batch and stock warnings are used only when the analysis step has finished for the same day.
- Sent to n8n: the facts and actions as sentences, with sales, cost and stock totals. Never sent: names, employees, single lab results.
- Limit: the 20 AI calls a day are shared with the problem helper. One summary used about 2,800 tokens, half of them for the model's own thinking.

## Alarm on Google instead of n8n

`google/Code.gs` does the work of the four n8n workflows on Google Apps Script, which is free: it receives the signed reports, writes every morning if something is wrong or no report came, sends the daily summary and, with your own key, asks AI about new problems. Steps: `google/SETUP.md`. Tests: `python3 code/test_google.py` (needs node). `code/connect_alarm.py` tests the new address and then switches; `--undo` goes back.

## Power BI dashboards

`10_powerbi/` holds one Power BI project with a home page and 15 dashboards on one data model:

| For | Dashboards |
|---|---|
| Upper management | Executive, Stakeholders |
| Finance | Profit, Cash |
| Sales | Sales, Order Book |
| Procurement | Procurement, Suppliers |
| Plant | Operations, Machines, Quality, People |
| Safety and environment | Safety, Energy & Carbon |
| Data team | Forecasts & Data |

The home page shows one figure of each dashboard with a button to open it. `10_powerbi/Dashboards.html` is the same set as one web page, made by `code/powerbi_view.py` after every run. It opens in any browser without Power BI or internet and has four periods to choose from; clicking on a bar to filter works only in Power BI.

`code/powerbi.py` writes the tables in `10_powerbi/data/` after every run, straight from the master database. Totals are read twice and must agree; otherwise the old files stay.

- **Open it (Windows, Power BI Desktop):** copy the folder `10_powerbi`, open `Plant PH01.pbip`, choose Transform data > Edit parameters, set `DataFolder` to the folder with the CSV files, then Refresh. Publish puts it in your workspace online.
- **Refresh without a Windows computer:** keep the CSV files in OneDrive for work or school. Put the synced folder in `settings/powerbi.json` as `copy_to`, and make the project again with `python3 code/powerbi_build.py --folder https://...` (the web address of that folder). Power BI online then reads the files itself on a schedule.
- `Period` on every page follows the data: latest closed month, year to date, last 12 months, last year, the open month, or any one month. Trend charts always show the last 12 closed months.
- Profit is shown for closed months only. Budgets are shown only when every day of the period has one.
- `code/powerbi_check.py` works out the measures from the DAX text and the CSV files and compares 304 figures with the MIS and Finance engine. It is a check, not Power BI itself.
- To change a page or a measure, edit the lists in `code/powerbi_build.py` and run it.

## Tables for Excel

`python3 code/tables.py run` writes the clean data to `3_checked/tables` and the master data to `5_master/tables`, one CSV file for each table. Every scheduled run makes them again, so do not edit them. The databases stay the source.

## Plant Intelligence: questions in plain words

You ask Claude, for example "Why was EBITDA below budget in November?", and Claude reads the answer from this pipeline. Python works out every figure. Claude picks the tool and explains the answer.

1. `code/figures.py` is the one list of 187 figures: name, other names, meaning, target. The MIS engine, Power BI and the assistant use the same names.
2. `code/ask_data.py` makes a safe copy after every run: `11_ask/plant.db`. Employee numbers and names are left out. The master database is never opened by the assistant.
3. The copy is used only when 60 of 60 test questions are right. Otherwise the copy of the day before stays. The figures are also compared with the Power BI files. If one of the two checks fails, the alarm is told.
4. `code/ask_plant.py` answers through nine read-only tools. `11_ask/Plant_Intelligence.mcpb` connects them to the Claude app.

**Install (once):** double-click `11_ask/Plant_Intelligence.mcpb` and press Install. Or open the settings of the Claude app, Extensions, Advanced settings, Install Extension. The folder is `PlantPipeline` in your home folder.

| Tool | Answers |
|---|---|
| get_figures | How much, against budget or target, the period before and last year |
| split_figure | Which product, customer, supplier, machine, cost head; and what moved the profit |
| trace | One batch, material lot, order, deviation, shipment or machine from start to end |
| forecasts | Breakdown risk, stock, batches at risk, and which forecasts may be used |
| findings | What the analysis found: causes, why each batch was rejected, what to change and what it is worth, room to the lab limits |
| find_figures, plant_facts | What a figure means, how far the data goes, what is missing |
| list_records, search_records | A free search, always marked as not a checked figure |

- Nothing can be written, sent or approved. The file is opened read-only, only SELECT is allowed, and a search stops after 8 seconds or 100 rows.
- Text inside records is shown in quotes and is never an instruction.
- What is not in the data is refused: profit after tax, money owed by customers, complaints, who worked on a batch, any claim of compliance.
- `11_ask/log/` keeps the questions, not the answers. Switch it off in `settings/ask.json`. `hide_people` is there too.
- What you ask and the figures in the answer go to Claude, like any other chat. The database stays on this computer.

```
python3 code/ask_data.py run           make the safe copy again, with the test
python3 code/ask_test.py run           the 60 questions, also in 11_ask/Test_60_questions.xlsx
python3 code/ask_plant.py call get_figures '{"figures": ["EBITDA"], "period": "last month"}'
python3 code/ask_build.py              make the extension file again
python3 code/test_ask.py               the tests
```

Test: the tools give 60 of 60. A small Claude model (Haiku) that had never seen the plant gave 58, 56, 59 and 60 of 60 in four rounds, half of them in careless wording, and 10 of 10 new questions about causes and advice in the last round. It refused all 7 questions that it must refuse, in every round.
Limits: the misses of each round were used to improve the tools, and the author of the tools wrote the questions, so expect a little less on questions of your own. The figures are checked, but Claude's sentence around a figure is not. Check an answer that matters with the file named under it.
