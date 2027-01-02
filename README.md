# Plant Intelligence AI

**Every morning a plant's raw files go in. By the time people sit down, the data is checked and the MIS, finance, review packs, audit files, forecasts and dashboards are ready. And you can ask it questions in plain words.**

Python does the checking and every calculation. AI suggests the cause when a problem is new, and it explains the figures when you ask. A new fix is used only after a person approves it.

> **All data is synthetic.** I made up the plant, its suppliers, customers and employees. Nothing here shows that any rule or certificate is met.
>
> Synthetic plant in India, figures in INR lakh (1 lakh = 100,000).

![Executive dashboard preview](docs/images/dashboard_executive.png)
*From the web version of the dashboards, drawn from the same data and measures as the Power BI project. It is not a screenshot of Power BI. Download [Dashboards.html](docs/sample_outputs/Dashboards.html) to click through all 16 pages in a browser or on a phone.*

## The problem

A plant runs on SAP exports, SCADA readings, lab sheets and HR files. Someone downloads them each morning, looks for the gaps, fixes them by hand and builds the same report as yesterday. Nobody writes down why an error happened, so it comes back. And when two reports disagree, the meeting is spent on the numbers instead of the plant.

## What it does

```mermaid
flowchart LR
  A[SCADA, SAP-style,<br/>lab, HR, finance files] --> B[Intake<br/>new, late, damaged, missing]
  B --> C[Checks<br/>blanks, copies, bad values]
  C -->|good or known| E[(Master database)]
  C -->|new problem| D[AI suggests<br/>cause and fix]
  D --> P[A person decides]
  P -->|approved| E
  P -.->|becomes a rule, no AI next time| C
  E --> F[MIS, finance, planning,<br/>department and ESG Excel]
  E --> G[Forecasts and analysis]
  E --> H[Daily slides, review packs]
  E --> I[Audit files]
  E --> J[15 dashboards<br/>Power BI and web page]
  E --> M[Data monitor<br/>late files, failed jobs]
  E --> K[(Safe copy<br/>without people)]
  G --> K
  K --> L[Plant Intelligence<br/>Claude answers in plain words]
```

| Stage | What it does |
|---|---|
| Intake | Takes in 22 raw files, 19 of them on most mornings. It can tell when a file was not replaced since yesterday, and it keeps a dated copy that is never edited |
| Checks | Learns the normal range of each value from history. A doubtful row is held for someone to look at. It is never deleted |
| Fixes | Saves an approved fix as a rule, so the same problem needs no AI the next time |
| Master database | Holds 68 tables. Each changed value is logged with the old value, the new one and the file it came from |
| Data monitor | One page that shows which files came, what failed and what is still open |
| Outputs | Works out each figure once, in one place. If the totals don't agree, the old file stays |
| Plant Intelligence | Claude picks a read-only tool, Python works out the figure. The copy it reads is used only when 60 of 60 test questions are right |

![From raw files to reports](docs/images/reports_flow.png)

Ten of the files are SAP-style exports I added later: operations, procurement, sales orders, billing, payments, the ledger, marketing, safety, environment and ESG. They are not loose tables. An invoice must equal its dispatch, debit must equal credit, and the carbon must follow from the meter readings, or the row is held.

![Sales and cash page of the daily MIS](docs/images/mis_sales_cash.png)

## One dashboard for each reader

A home page shows one figure of each dashboard and opens it. The set is rebuilt after every run.

| For | Dashboards |
|---|---|
| Upper management | Executive |
| Stakeholders | Stakeholders, against last year |
| Finance | Profit, Cash |
| Sales | Sales, Order Book |
| Procurement | Procurement, Suppliers |
| Plant | Operations, Machines, Quality, People |
| Safety and environment | Safety, Energy & Carbon |
| Data | Forecasts & Data |

![Home page](docs/images/dashboard_home.png)

| Quality: one supplier stands out | Procurement: who is late and what runs out |
|---|---|
| ![Quality dashboard](docs/images/dashboard_quality.png) | ![Procurement dashboard](docs/images/dashboard_procurement.png) |

| Cash: who owes money and how late | Energy, carbon and waste |
|---|---|
| ![Cash dashboard](docs/images/dashboard_cash.png) | ![Energy dashboard](docs/images/dashboard_energy.png) |

I opened the first version, with six pages, in Power BI Desktop and it worked. The version here has 16 pages. Its files pass Microsoft's published format rules, but I have not opened it in Power BI Desktop yet.

Department heads also get their own Excel file, and there is a safety report and an ESG report:

| File | What it answers |
|---|---|
| Operations Report | Which batches are behind, what stopped the machines, who was missing |
| Procurement Report | What to buy and by which day, which orders are late, which bills are due |
| Sales Report | Which orders can ship, who bought less, whom to call for money |
| Safety Report | Injuries, near misses, late actions, open permits |
| ESG Report | Carbon, water, waste, compliance dates, supplier reviews, and what is still missing for BRSR Core |

## What it found in the synthetic plant

1. **One supplier sits behind many of the rejected batches.** SUP-02's raw material is too coarse. That explains 17 of the 38 rejected batches, and it lowers tablet dissolution by 8.3 points.
2. **You can see a machine wearing out before it stops.** On 23 December the press TCP-02 had a 66% chance of a wear breakdown in the next 7 days. Its usual level is 51%.
3. **Sales, not cost, sank the November profit.** EBITDA was INR 88.0 lakh, 69.9 below budget. Lower sales took away 80.0, and costs gave 10.1 back.
4. **More sales, less profit.** From April to November sales are 4.3% above last year, but EBITDA fell from INR 829 to 810 lakh. Eight of 13 figures on the stakeholder page are worse than last year.

A fair warning: the supplier and machine problems were planted in the data on purpose, and the same project then went looking for them. That proves the method works. It says nothing about a real plant.

## Putting my own project on trial

I planted the problems and I wrote the program that found them, so I built two tests that could prove me wrong.

**Blind challenge.** A script hides random faults in made-up plants and seals the key before anyone looks. The place, size and day are random. I still chose the kinds of fault, so `challenge.py add` takes faults written by someone else.

**Digital twin.** The same plant lives through 2027 in 20 different futures, with and without the advice of the models. The advice may learn only from the time before.

| Change against working as today | Failed batches a year | INR lakh a year, with 95% range |
|---|---|---|
| Buy from the other supplier | 35 fewer | +137 (+110 to +165) |
| Stop the granulator at 33.5 kW | 11 fewer | +54 (+47 to +61) |
| Mix coarse lots with fine ones | 10 fewer | +45 (+26 to +67) |
| Service on the days the forecast points to | no change | +10 (-18 to +41), not proven |
| Refuse coarse lots at the gate | 34 fewer | **-39** (-76 to -2) |

The last line surprised me. My report used to recommend a tighter limit at the gate. The twin showed that batches then wait for material and money is lost, so I changed the advice.

**A correction to the first line.** The +137 is too high. The twin values each lost tablet at its selling price, but about 27% of the packing hours are free, so a failed batch can be made again. What is really saved is the material, less the higher price of the other supplier. That is about INR 15 lakh a year, or up to 34 by the forecast model. I left the change out of the annual plan. The granulator and lot-mixing lines are valued the same way, so they are too high too: the plan counts 18 and 16 for a full year.

The twin also runs on the same equations that made the data. A real plant would gain less.

Other things that changed in the forecasts:

- A risk becomes an alarm only when acting should save more than it costs. For batches this turned 125 alarms and a loss of INR 4.0 lakh into 13 alarms and a saving of 2.2 lakh. It also catches fewer bad batches, 5 of 25 instead of 14.
- The program says "I don't know" when a batch looks unlike anything it learned from.
- It suggests which lots to use for the next batch and where to stop the granulator. A person approves it.
- I also tried capacity and quotation data. They gave no sure gain, so I left them out.

![How the forecasts work](docs/images/ml_flow.png)

## Planning, not only reporting

The MIS says what happened. Seven more Excel files help to decide what to do next. They are renewed after every run, and whatever you type in a yellow cell stays.

| File | What it answers |
|---|---|
| Action List | What needs a person today, who does it and by when |
| Profit Analysis | Why EBIT moved, margin per packing hour, where the year will end |
| Money Lost | Nine kinds of loss, ranked in INR lakh |
| Cash Forecast | Money in and out for 13 weeks |
| What If | Three cases side by side: price, volume, cost, yield, days to pay |
| Decision Log | What was decided, and what the figure did after it |
| Annual Operating Plan | Next year by month: sales, production, material, people, cost, profit, cash, targets and risks |

![Annual Operating Plan, summary page](docs/images/aop_summary.png)

The plan for 2027-28 shows revenue of INR 6,863 lakh and EBIT of 919, against an outlook of 883 for this year. Almost all of that comes from higher prices. Without them EBIT would fall. The plan says so on its first page, next to the fact that this year is heading for 5% less volume than planned.

Once someone approves the plan, it becomes the monthly budget for every report. I rehearsed that on the plant model up to May 2027, and the April budget matched the plan.

## The Plant Intelligence assistant

You ask in the Claude app: *"Why was EBITDA below budget in November?"* Claude calls a tool, and the tool answers with tested figures:

```
Why EBITDA of November 2026 differs from budget
  EBITDA INR 88.00 lakh. Budget INR 157.94 lakh (1.58 crore): INR 69.93 lakh (44.3%) below budget, worse.
  1. Sales Volume: took away INR 77.36 lakh
  2. Selling Price: took away INR 2.61 lakh
  ...
```

- **The model never does the maths.** 187 figures come from one list that the MIS, the finance workbook and Power BI use too.
- **It can only read.** Nine tools, no write access, no employee numbers in the copy. Text inside the records is never treated as an instruction.
- **It says no.** Net profit after tax, bank balance or proof of GMP are not in the data, so it says so.
- **Building it found a real mistake.** Its cross-check showed that batches packed a second time were counted twice: 15 batches, 0.7% to 2.2% too much output in 11 of 33 months. The 297 older tests had missed it, because they repeated the same assumption.

## Results, including the weak ones

| Question | Result |
|---|---|
| Do the reports agree? | 304 dashboard figures compared with the MIS and finance engine, 0 different |
| Does the assistant answer right? | Its tools give 60 of 60. A small Claude model that had never seen the plant gave 58, 56, 59 and 60 of 60 in four rounds. I used the misses to improve the tools and I wrote the questions, so expect a little less on your own |
| Does the code hold? | 490 tests of the pipeline and 73 checks of the forecasts and trials pass |
| Do the forecasts work? | 18 of 25 clearly beat a simple rule on data they had not seen. 3 are weak, and 4 are no better than the simple rule. I left all 25 in |
| Can the ranges be trusted? | A 90% range should be right 90% of the time. Cost, late deliveries and demand managed 81% to 84%. Now they hold 90% to 92%. Raw material use is still at 86% |
| Does the money add up? | What customers owe is the same in the MIS, the ledger and a plain list of invoices. Money received matches the ledger too |
| Best forecast | Tablet dissolution, before production even starts. It is off by 1.6 points on average; the simple rule is off by 4.4 |
| Were the planted patterns found? | 6 of 7. It missed the extra wear on dryer FBD-01 |
| Can it find faults nobody told it about? | 39 of 54 random hidden faults, in a blind test with a sealed key. But 82 of its 151 reports were false alarms, and it missed every fault that sits in only one shift or one pair of supplier and press |
| Does the AI step help? | On 13 planted faults it gave 8 right values, said "ask the source" 5 times and gave no wrong value. It is a small test, and I improved the instructions after the first 8 answers |

## What it would take in a real plant

I also worked out how to put this into a business: four phases over 22 weeks, each with a gate where management can stop. I rehearsed them on the synthetic plant. No real plant has used it yet.

| Question | Answer |
|---|---|
| What does the pilot cost? | INR 27.3 lakh before GST, with a 20% reserve |
| What does it cost to run? | INR 14.0 lakh a year, or 4.3 for a lean version without the assistant and outside support |
| Does it pay back? | In 29 months if half of the value found comes true. If only a quarter does, the pilot is not worth it |
| Do the figures agree with a second calculation? | 886 of 896 on the first morning, 895 after a week |
| What went wrong? | I cut the file link for a day. 16 of 19 files came back by themselves, but the three that keep the same name every day were lost. A real plant should put the date in those names |

Day rates, hosting and connection software are my estimates and need quotes. The [rollout report](docs/rollout/Business_rollout_report.pdf) has five pages, and the [workbook](docs/rollout/Business_Rollout.xlsx) holds the plan, costs, checklists and all 896 comparisons.

![The whole project, from raw files to a rollout](docs/images/full_flowchart.png)

## Try it

```
pip install -r requirements.txt
python3 demo.py
```

This takes about 3 minutes. It plays 15 mornings of plant files, some of them faulty, adds the ten business, safety and ESG files on the last day, and builds the master database, all Excel reports, slides, review packs, audit files, the Power BI project, the web dashboards, data monitor and the assistant in a new folder called `demo_run/`. Open `demo_run/10_powerbi/Dashboards.html` first; its forecast page stays empty until you train the forecasts. To ask questions, double-click `demo_run/11_ask/Plant_Intelligence.mcpb` with the Claude desktop app installed and choose the folder `demo_run`. Nothing is sent anywhere and no AI is used. Run `python3 test.py` afterwards for the tests, or `python3 demo.py --ml` if you also want to train the forecasts.

To hide your own faults and see if it finds them (about 2 minutes, after the demo):

```
cd demo_run
python3 ml/lab/challenge.py new --folder try1 --plants 10
python3 ml/lab/challenge.py find --folder try1
python3 ml/lab/challenge.py open --folder try1
```

If you don't want to run anything, open [`docs/sample_outputs`](docs/sample_outputs).

## Look inside

![Data monitor](docs/images/data_monitor.png)

| Finance workbook | Monthly review slides |
|---|---|
| ![Profit statement](docs/images/finance_mis.png) | ![Review slides](docs/images/review_slides.png) |

![Forecast report](docs/images/forecast_report.png)

| Folder | What is in it |
|---|---|
| `pipeline/` | The program: intake, checks, fixes, database, reports, forecasts, alarms (n8n or Google), tests |
| `powerbi/` | Power BI project: one data model with 50 tables and 245 measures, home page and 15 dashboards. Opens in Power BI Desktop on Windows |
| `data/` | The synthetic plant: 45 linked tables, 1.36 million rows, April 2024 to December 2026 |
| `generator/` | The Python model that made the plant, and the scripts that make the business, safety and ESG tables |
| `docs/` | [How it works](docs/HOW_IT_WORKS.md), [plant scenario](docs/PLANT_SCENARIO.md), data dictionary, data model, sample reports, [rollout report and workbook](docs/rollout) |

## Limits

- The plan has no capex, bank balance, interest or tax, because the plant data holds none. EBIT leaves out marketing, about INR 5 to 8 lakh a month.
- It is one plant, and it runs on files. There is no live SAP or SCADA connection yet.
- The new files are SAP-style. I made them up, they are not a real S/4HANA export. `pipeline/settings/connectors.json` lists 15 links to real systems and all of them are switched off.
- The ledger covers sales, stock, buying and payments. Wages and overhead are not posted yet, so it cannot give a full balance sheet.
- Of the ten added files the forecasts use only the open sales orders, and I made those orders from the dispatches. Real orders would help the demand forecast less.
- Injury records carry no name and no employee number. Scope 3, cooling gas and contractor hours are not in the ESG data.
- The web dashboards are a picture of the Power BI pages with four periods to choose from. Filtering by a click works only in Power BI.
- SQLite is fine for one plant and a few readers. For several plants I would move to PostgreSQL.
- The targets and test limits are my assumptions. You can change them in `pipeline/settings/`.
- When someone approves a fix, they type their name. No login proves it was them.

## How it was built

I'm **Shreyas Patil**, a mechanical engineer. I worked in plant operations and reporting, and I'm now studying for an MSc in Business Analytics at Dublin City University. I designed and directed this project, and I vibe coded it.

*Tools: Python, SQLite, Excel, Power BI (TMDL, DAX), scikit-learn, n8n, Google Apps Script.*
