#!/usr/bin/env python3
"""The one list of figures: name, other names, meaning, how it can be split, and its measure in Power BI.

  python3 code/figures.py            print the list

The sums themselves stay in mis.py, finance.py and review.py. This list only points to them, so there is one definition of each figure.
The assistant (ask_plant.py) reads it, powerbi_build.py takes the descriptions from it, and powerbi_check.py takes the pairs to compare.
"""
import mis as M, review as R
from mis import PRODUCT, COSTS, FIXED, LAKH, per
import finance as F
PRESS, LINE = [m for m, _ in M.MACHINE if m.startswith('TCP')], [m for m, _ in M.MACHINE if not m.startswith('TCP')]

# Figures that only this list needs, written the same way as in mis.py: id, name, UOM, how, divide by, decimals, look
part = lambda g: [(f'av{g[0]}', f'{g} Availability', '%', '={%s run}/{%s worked}*100' % (g, g), 1, 1, ''), (f'sp{g[0]}', f'{g} Speed', '%', '=MIN(1,{%s made}/{%s possible})*100' % (g, g), 1, 1, ''), (f'ql{g[0]}', f'{g} Quality', '%', '={%s good}/{%s made}*100' % (g, g), 1, 1, '')]
EXTRA = [('stp', 'Machine Stop Hours', 'Hrs', per('started_at', 'SUM(duration_minutes)/60.0', 'equipment_downtime'), 1, 1, ''), ('lat', 'Late Deliveries', 'Nos', '={dlv}-{ont}', 1, 0, ''), ('shp', 'Shipments to Customers', 'Nos', per('dispatch_date', 'COUNT(DISTINCT shipment_id)', 'dispatches'), 1, 0, ''),
         ('opl', 'Purchase Orders Past Due', 'Nos', M.balance("SELECT date(promised_date,'+1 day') d, 1 v FROM purchase_orders WHERE received_date IS NULL OR date(received_date)>date(promised_date)", 'SELECT date(received_date), -1 FROM purchase_orders WHERE date(received_date)>date(promised_date)'), 1, 0, ''), *part('Press'), *[(k.replace('P', 'K'), n, *x) for k, n, *x in part('Packing')],
         ('pmg', 'Product Margin', 'INR Lakh', '={rev}-(' + '+'.join('{x%s}' % p for p, _ in PRODUCT) + ')', 1, 2, ''), ('pmp', 'Product Margin %', '%', '={pmg}/{rev}*100', 1, 1, '')]

# id | name | other names | meaning | measure in Power BI
LIST = {
 'Production': """
packed|Tablets Packed|production, total production, units produced, output, tablets made, tablets produced, packed quantity, total packed, how much did we make|Good tablets that left the packing lines, on the day the packing step finished. A batch that is packed a second time counts once.|Tablets Packed
plan|Production Plan|planned tablets, planned production, production target, plan|Tablets in the orders that were planned to start in the period.|Production Plan Tablets
ach|Plan Achieved|plan attainment, schedule adherence, plan versus actual, production against plan|Tablets packed as a share of the tablets planned.|Plan Achieved
bst|Batches Started|new batches|Production orders whose first step started in the period.|
bpk|Batches Packed|batches finished, batches completed|Batches whose packing finished in the period.|
wip|Batches in Process|wip batches, batches running, unfinished batches|Batches that were started and not finished, at the end of the period.|
rwk|Steps Reprocessed|rework, reprocessing|Process steps that were done a second time.|
o1|Dispensing Output||Material weighed for batches, on the day the step finished.|
o2|Granulation Output||Material granulated, on the day the step finished.|
o3|Drying Output||Material dried, on the day the step finished.|
o4|Blending Output||Material blended, on the day the step finished.|
o5|Compression Output|tablets compressed, tablets pressed|Good tablets from the presses, on the day the step finished.|
o6|Coating Output|tablets coated|Good tablets from coating, on the day the step finished.|
yld|Batch Yield|yield, tablet yield|Packed tablets as a share of the tablets the batch could have given. A batch counts on the day of the QA decision.|Batch Yield
rj5|Compression Rejection|press rejection, press rejects|Tablets rejected at the presses as a share of all tablets pressed.|
rj6|Coating Rejection|coating rejects|Tablets rejected at coating as a share of all tablets coated.|
rj7|Packing Rejection|packing rejects, blister rejection|Tablets rejected at packing as a share of all tablets packed.|""",
 'Quality': """
dec|Batches Decided by QA|batches reviewed, batches decided|Batches that QA released or rejected in the period.|Batches Decided
rel|Batches Released|released batches|Batches that QA released in the period.|
rej|Batches Rejected|rejected batches, failed batches|Batches that QA rejected in the period.|Batches Rejected
rejp|Batch Rejection|rejection rate, batch rejection rate, share of batches rejected|Rejected batches as a share of the batches QA decided.|Batch Rejection
rft|Right First Time|rft, first pass|Batches released without any rework, as a share of the batches QA decided.|Right First Time
und|Batches under Test|waiting for qa, batches waiting, awaiting release, pending release|Batches that are fully packed and still wait for the QA decision, at the end of the period.|
tat|Days to Release|release time, packing to qa release, release lead time, turnaround time|Average days from the end of packing to the QA decision.|Days to Release
qfp|Finished Product Lots Tested|finished lots tested|Finished product inspections decided by the lab.|
qrm|Incoming Material Lots Tested|raw material lots tested, incoming lots tested|Incoming material inspections decided by the lab.|
oos|OOS Results|oos, out of specification, lab failures|Lab inspections with a result out of specification.|OOS Results
dev|Deviations Raised|deviations, total deviations|Deviations written in the period.|Deviations Raised
d1|Critical Deviations||Critical deviations written in the period.|
d2|Major Deviations||Major deviations written in the period.|
d3|Minor Deviations||Minor deviations written in the period.|
dcl|Deviations Closed||Deviations closed in the period.|
dop|Open Deviations|deviations open, deviations not closed|Deviations not closed yet, at the end of the period.|Open Deviations
cap|CAPA Raised|capa opened, corrective actions raised|Corrective and preventive actions opened in the period.|
cop|Open CAPA|open corrective actions, capa not closed|Corrective and preventive actions not completed yet, at the end of the period.|
env|Room Readings out of Limit|room excursions, excursions, environment excursions|Room readings of temperature, humidity or pressure outside the limit.|
evp|Share of Room Readings out of Limit|excursion rate|Room readings outside the limit as a share of all room readings.|""",
 'Engineering': """
oep|Compression OEE|press oee, tablet press oee, oee of the presses, oee compression|Running time x speed x good tablets of the three tablet presses, on the hours worked. Never an average of days.|Compression OEE
oek|Packing OEE|blister line oee, packaging oee, oee packing|Running time x speed x good tablets of the three blister lines, on the hours worked. Never an average of days.|Packing OEE
avP|Compression Availability|press availability|Press running hours as a share of the hours worked, changeovers included.|
spP|Compression Speed|press speed, press performance|Tablets pressed as a share of the tablets possible at standard speed.|
qlP|Compression Quality|press quality rate|Good tablets as a share of all tablets pressed.|
avK|Packing Availability|blister line availability|Packing line running hours as a share of the hours worked, changeovers included.|
spK|Packing Speed|blister line speed, packing performance|Tablets packed as a share of the tablets possible at standard speed.|
qlK|Packing Quality|packing quality rate|Good tablets as a share of all tablets on the packing lines.|
run|Running Hours|machine running hours|Hours that process machines ran on finished steps.|
stp|Machine Stop Hours|downtime, total downtime, stoppage, machine stops, stop time|Hours of all stops: breakdowns, short stops, changeover and cleaning, planned maintenance. Utility machines are included.|Stop Hours
chg|Changeover and Cleaning Hours|changeover time, changeovers, cleaning time|Hours spent on changeover and cleaning.|
sst|Short Stop Hours|short stops, minor stops|Hours of short stops.|
brh|Breakdown Hours|hours lost to breakdowns, breakdown time|Hours of breakdowns on process machines. Utility machines are counted apart.|Breakdown Hours
but|Utility Breakdown Hours|breakdown hours utility|Hours of breakdowns on utility machines such as chillers and compressors.|
brk|Breakdowns|number of breakdowns, breakdown count|Breakdowns on process machines.|Breakdowns
mttr|Hours to Repair|mttr, mean time to repair, repair time|Breakdown hours per breakdown on process machines.|Hours to Repair
mtbf|Hours between Breakdowns|mtbf, mean time between failures|Running hours per breakdown on process machines.|
pmd|Service Jobs Due|pm due, preventive maintenance due|Preventive maintenance jobs planned in the period.|
pmt|Service Jobs on Time|pm done on time|Preventive maintenance jobs done by their planned day.|
pmc|PM Compliance|preventive maintenance compliance, service on time|Preventive maintenance jobs done on time as a share of the jobs due.|PM Compliance""",
 'Energy': """
kwh|Total Power|electricity used, power consumption, power used, energy used|Grid and generator electricity.|
grd|Grid Power|grid electricity|Electricity bought from the grid.|
dgp|Generator Power|dg power, generator electricity|Electricity made by the diesel generator.|
kpt|Power per 1000 Tablets|specific energy, energy per tablet, specific power|Total power for every 1000 tablets packed.|
gas|Natural Gas|gas used|Natural gas used.|
hsd|Diesel|hsd, diesel used|Diesel used.|
stm|Steam|steam used|Steam used.|
raw|Raw Water|water used|Raw water used.|
pw|Purified Water|pure water|Purified water used.|
air|Compressed Air|air used|Compressed air used.|""",
 'People': """
pre|Man-days Present|attendance, people present, manpower present|Shifts worked by people who were present.|
abs|Man-days Absent|absences|Shifts missed without leave.|
lev|Man-days on Leave|leave|Shifts on approved leave.|
abp|Absenteeism|absence rate, absent percentage, absenteeism rate|Absent man-days as a share of absent and present man-days. Leave is not counted.|
ot|Overtime|overtime hours, ot|Overtime hours.|
tpm|Tablets per Man-day|labour productivity, productivity, tablets packed per man-day|Thousand tablets packed for each man-day present.|""",
 'Purchasing': """
pon|Purchase Orders Placed|number of purchase orders, po released|Purchase orders placed in the period.|
pov|Purchase Order Value|po value, value ordered, purchases ordered|Value of the purchase orders placed in the period.|Purchase Value
opn|Open Purchase Orders|purchase orders not received|Purchase orders not received yet, at the end of the period.|
opl|Purchase Orders Past Due|overdue purchase orders, late open orders, pos past promised date, purchase orders overdue|Purchase orders whose promised day has passed and that have not been received, at the end of the period.|
opv|Open Purchase Order Value|value on order|Value of the purchase orders not received yet, at the end of the period.|
grv|Goods Received Value|grn value, purchases received, material received|Received quantity x order price, on the day of receipt.|Goods Received
dlv|Deliveries|receipts, number of deliveries|Purchase orders received in the period.|Deliveries
lat|Late Deliveries|deliveries late|Deliveries that came after the promised day.|Late Deliveries
otp|On-Time Delivery|supplier on time, otd, otif, delivery performance, supplier performance, deliveries on time|Deliveries that came by the promised day, as a share of all deliveries.|Supplier On-Time
ret|Lots Returned to Supplier|returns to supplier, rejected deliveries|Received lots that were sent back to the supplier.|
ppv|Price over Standard|ppv, purchase price variance percent|How much more was paid than the standard price, in percent.|Price over Standard
ppl|Purchase Price Variance|paid over standard, price variance|Goods received at the price paid, less the same goods at standard price.|Paid over Standard
inv|Supplier Invoices Booked|invoices booked|Supplier invoices dated in the period.|
paid|Payments to Suppliers|payments made, supplier payments|Supplier invoices paid in the period.|
due|Payables|owed to suppliers, accounts payable, trade payables, creditors, unpaid invoices|Supplier invoices not paid yet, at the end of the period.|Payables
ovd|Payables Overdue|overdue invoices, overdue payables, overdue to suppliers|Supplier invoices past their payment day and not paid, at the end of the period.|Payables Overdue
Wpd|Payable Days|dpo, days payable|Payables as days of purchases.|""",
 'Stock': """
Win|Total Stock|total inventory, inventory, stock value, inventory value|Raw and packing material, work in progress and finished goods, at material cost, at the end of the period.|Inventory
srm|Material Stock|raw material stock, stock of materials|Value of raw and packing material in the store, at the end of the period.|
sfg|Finished Goods Stock Value|finished goods stock, fg stock value|Value of packed tablets in the store, at material cost, at the end of the period.|
sfq|Finished Goods Stock Quantity|fg stock quantity, tablets in stock|Packed tablets in the store, at the end of the period.|
wvl|Work in Progress Value|wip value, work in progress|Material in batches that were started and not finished, at the end of the period.|
Wid|Stock Days|inventory days, days of inventory, days of stock|Total stock as days of material cost.|
iss|Material Issued to Batches|material issued|Value of material taken from the store for batches.|
scr|Goods Scrapped|scrap, scrap value, write off|Value of goods scrapped.|""",
 'Sales': """
rev|Net Sales|revenue, sales, top line, turnover, total revenue, sales value, total sales|Value of goods dispatched, on the day of dispatch.|Net Sales
tab|Tablets Sold|quantity sold, sales volume, sales quantity, total quantity|Tablets dispatched.|Tablets Sold
shp|Shipments to Customers|shipments, dispatches, number of shipments, number of dispatches, consignments|Shipments that left for customers.|
prc|Net Sales per 1000 Tablets|average selling price, selling price, price per 1000 tablets, realisation|Net sales for every 1000 tablets sold.|
dom|Domestic Sales|sales in india|Net sales to customers in the home market.|
exp|Export Sales|exports|Net sales to export customers.|
exs|Export Share|share of exports|Export sales as a share of net sales.|
pmg|Product Margin|margin of the products, contribution of products|Net sales less the material cost of the tablets sold.|
pmp|Product Margin %|product margin percent|Product margin as a share of net sales.|""",
 'Sales and Cash': """
jon|Customer Orders Received|sales orders received, new sales orders, customer orders|Orders that customers placed in the period.|
jov|Customer Order Value|order intake, value of customer orders, sales order value|Value of the orders that customers placed in the period, before GST.|
jop|Open Customer Orders|open sales orders, order book, orders not delivered|Customer orders that are not delivered or cancelled yet, at the end of the period.|
job|Open Customer Order Value|order book value, value of open sales orders, backlog|Value of customer orders not delivered yet, at the end of the period, before GST.|
jot|Customer Orders Delivered on Time|on time to customer, customer service level|Orders delivered by the day the customer asked for, as a share of the orders delivered.|
jen|Customer Enquiries|enquiries received, enquiries, inquiries, leads|Enquiries that came from customers in the period.|
jer|Enquiry Win Rate|win rate, conversion rate, enquiries won|Enquiries that became an order, as a share of the enquiries closed in the period.|
jgr|Total Billed|invoiced sales, billing, invoiced to customers|Customer invoices of the period, with GST.|
jgs|GST on Sales|gst, gst billed, output gst|GST on the customer invoices of the period.|
jcr|Credit Notes for Returns|customer returns, credit notes, goods returned by customers|Credit given for goods that customers sent back, with GST.|
jrc|Received from Customers|collections, cash collected, customer receipts, money received, cash received|Money that customers paid in the period, with GST.|
jnc|Received less Paid|net cash from trading, cash surplus|Money received from customers less money paid to suppliers. Wages, energy and overhead are not in it.|
jdp|Average Days to Pay|collection days, days to collect, collection period, dso|Average days from invoice to payment, for the invoices paid in the period.|
jar|Owed by Customers|receivables, money customers owe us, what customers owe, accounts receivable, trade receivables, debtors, outstanding from customers|Customer invoices not paid yet, after credit notes, at the end of the period, with GST.|
jod|Overdue from Customers|overdue receivables, late customer payments, overdue customer invoices|Customer invoices past their due day and not paid, at the end of the period, with GST.|
jos|Overdue Share of Customer Debt|share of receivables overdue|Overdue customer invoices as a share of all money owed by customers.|
jms|Marketing Spend|marketing cost, campaign spend, promotion spend|Money spent on marketing campaigns in the period.|
jmw|Orders Won from Campaigns|campaign orders, orders from marketing|Value of orders won from enquiries that came during a campaign. It does not prove that the campaign caused them.|""",
 'Safety': """
Yin|Injuries|total injuries, people hurt, accidents, injury, work accidents|First aid, medical treatment and lost time injuries, on the day they happened.|
Yfa|First Aid Injuries|first aid cases|Injuries that needed first aid only.|
Ymt|Medical Treatment Injuries|medical treatment cases|Injuries that needed a doctor, without a day lost.|
Ylt|Lost Time Injuries|lti, lost time accidents, lost time incidents|Injuries after which the person could not work the next day.|
Yld|Days Lost to Injuries|lost days, days lost|Working days lost, counted on the day of the injury. Known when the case is closed.|
Yds|Days since the Last Lost Time Injury|days without accident, days without lti, accident free days, safe days|Days since the last lost time injury, at the end of the period.|
Yfr|LTIFR|lost time injury frequency rate, ltifr last 12 months, injury frequency rate, accident rate|Lost time injuries for each million hours worked, over the 12 months up to the end of the period.|
Yhr|Hours Worked|working hours, man-hours worked|Hours of all employees with overtime. Contractor hours are not recorded.|
Ynm|Near Misses|near miss reports|Events where nobody was hurt but someone could have been. More reports can mean that people speak up more.|
Yuc|Unsafe Conditions|unsafe condition reports, unsafe acts, hazards reported|Dangers that people reported before anything happened.|
Ysp|Spills|chemical spills|Spills reported.|
Yfi|Fires|fire incidents|Fires, small ones included.|
Yao|Safety Actions Opened|new safety actions|Actions opened after a safety event.|
Yac|Safety Actions Done|safety actions closed|Safety actions finished in the period.|
Yop|Open Safety Actions|safety actions open|Safety actions not finished, at the end of the period.|
Yod|Overdue Safety Actions|late safety actions, safety actions past due|Safety actions past their due day and not finished, at the end of the period.|
Ypt|Work Permits Issued|permits to work, work permits, permits|Permits for electrical isolation, hot work, height and confined space, each from a maintenance order.|
Ypl|Permits Closed Late|late permits|Permits closed after the time they were valid.|
Ypi|Permits without Isolation Check|isolation not checked, lock and tag missing|Permits where the lock and tag check was not ticked.|
Yrs|Safety Round Score|safety inspection score, safety walk score|Points in order as a share of the points checked on the weekly safety rounds.|
Yth|Safety Training Hours|safety training, training hours|Hours of safety training, people times length.|
Yta|Training Attendance|training attendance rate|People who came as a share of the people invited.|
Yxl|Dust and Noise Tests above Limit|exposure tests above limit, dust tests, noise tests|Work place tests of dust and noise above the plant limit. The limits are assumptions of this project.|""",
 'Environment': """
Ygt|Total Carbon|carbon footprint, co2 emissions, carbon emissions, ghg emissions, greenhouse gas emissions, emissions, co2|Carbon from fuel burnt here and electricity bought. Transport, materials and cooling gas are not in it.|
Yg1|Scope 1 Carbon|scope 1, scope 1 emissions, direct emissions|Carbon from natural gas and diesel burnt in the plant.|
Yg2|Scope 2 Carbon|scope 2, scope 2 emissions, indirect emissions|Carbon from bought electricity, with the average of the Indian grid for that year. The factor of 2025-26 is used until a newer one is out.|
Ygp|Carbon per 1000 Tablets|carbon intensity, emission intensity, carbon per tablet|Total carbon for every 1000 tablets packed.|
Ywi|Water Taken In|water withdrawal, water intake|Raw water taken in, from the meter.|
Ywr|Water Reused|reused water, recycled water|Treated water used again.|
Ywd|Water Discharged|effluent discharged, waste water|Treated water that left the plant.|
Ywp|Share of Water Reused|water reuse rate, water recycling rate|Reused water as a share of the water taken in.|
Ywt|Water per 1000 Tablets|water intensity, specific water use|Water taken in for every 1000 tablets packed.|
Yex|Days Effluent out of Limit|effluent limit days, effluent failures|Days with pH, COD, BOD or suspended solids of the treated water outside the limit.|
Ywa|Total Waste|waste, waste generated|All waste, on the day it came up.|
Ywh|Hazardous Waste|hazardous waste generated|Rejected product, laboratory chemicals, sludge and used oil.|
Ywn|Other Waste|non hazardous waste|Film, foil, paper, cartons and general waste.|
Yrp|Waste Recycled|recycling rate, waste recycling rate|Waste sent to recycling as a share of all waste that left.|
Yst|Hazardous Waste in Store|hazardous waste stock|Hazardous waste still in the store, at the end of the period.|
Yso|Hazardous Waste over 90 Days|old hazardous waste, waste over 90 days|Hazardous waste in the store for more than 90 days, at the end of the period.|
Yct|Compliance Tasks Done|compliance tasks completed|Tasks of the compliance calendar done in the period, such as drills, inspections and returns.|
Yco|Open Compliance Tasks|compliance tasks open|Compliance tasks not done yet, at the end of the period.|
Ycl|Overdue Compliance Tasks|late compliance tasks|Compliance tasks past their due day, at the end of the period.|""",
 'Finance': """
Leb|EBITDA|operating profit before depreciation, profit|Gross margin less operating expenses. Known when the month-end costs are in.|EBITDA
Lep|EBITDA %|ebitda margin, profitability, profit margin|EBITDA as a share of net sales.|EBITDA %
Lei|EBIT|operating profit|EBITDA less depreciation. The plant data ends here: interest and tax are not in it.|EBIT
Liq|EBIT %|ebit margin, ebit percent|EBIT as a share of net sales.|
Lgm|Gross Margin|gross profit|Net sales less material cost.|Gross Margin
Lgp|Gross Margin %|gross margin percent, gross profit margin|Gross margin as a share of net sales.|Gross Margin %
Ctr|Contribution before Fixed Cost|contribution|Gross margin less power, fuel and repairs. Known every day, before the month closes.|
Lmt|Material Cost|total material cost, cost of materials|Raw and packing material used, corrected for the change in finished goods and work in progress.|Material Cost
Lox|Operating Expenses|opex, total operating expenses|Employees, power, fuel, repairs, quality and overhead. Known when the month-end costs are in.|Operating Expenses
tot|Total Cost|cost, total plant cost, cost of production, production cost, plant cost|All nine cost heads together, for closed months.|
cpt|Total Cost per 1000 Tablets|cost per 1000 tablets, unit cost, cost per tablet|Total cost for every 1000 tablets packed, for closed months.|
rm|Raw Material Cost|raw material|Raw material issued to batches, at purchase price.|
pm|Packing Material Cost|packing material, packaging material cost|Packing material issued to batches, at purchase price.|
pow|Electricity Cost|power cost, electricity bill|Cost of grid electricity.|
ful|Fuel and Water Cost|fuel cost, water cost|Cost of gas, diesel and water.|
mnt|Repairs and Maintenance Cost|maintenance cost, repair cost, repairs and maintenance, maintenance spend|Parts and outside work on finished maintenance orders.|Maintenance Cost
Llab|Employee Cost|labour cost, wages, salary cost, staff cost, manpower cost|Pay of all employees, for closed months.|
Lqlb|Quality and Laboratory Cost|lab cost, quality cost|Quality and laboratory cost, for closed months.|
Lovh|Factory Overhead|plant overhead, overhead, overheads|Factory overhead, for closed months.|
Ldep|Depreciation||Depreciation, for closed months.|"""}
FIGURES = {}
for dept, text in LIST.items():
    for row in text.strip().split('\n'):
        k, name, also, meaning, pbi = row.split('|'); FIGURES[k] = dict(id=k, name=name, dept=dept, also=[a.strip() for a in also.split(',') if a.strip()], meaning=meaning, pbi=pbi or None)
MORE_PBI = {'Net Sales Budget': 'BRT', 'Revenue': 'Lrv', 'EBITDA Budget': 'Beb', 'EBITDA % Budget': 'Bep', 'Operating Expenses Budget': 'Box', **{'Orders Received': 'jon', 'Order Value': 'jov', 'Delivered on Time': 'jot', 'Enquiries Won': 'jew', 'Enquiries Lost': 'jel', 'Win Rate': 'jer', 'Export Share': 'exs', 'Received from Customers': 'jrc', 'Paid to Suppliers': 'jps', 'Receivables': 'jar', 'Receivables Overdue': 'jod', 'Open CAPA': 'cop', 'Injuries': 'Yin', 'Lost Time Injuries': 'Ylt', 'Near Misses': 'Ynm', 'Unsafe Conditions': 'Yuc', 'Days Lost': 'Yld', 'Power Used': 'kwh', 'Power per 1000 Tablets': 'kpt', 'Total Carbon': 'Ygt', 'Carbon per 1000 Tablets': 'Ygp', 'Water Taken In': 'Ywi', 'Water Reused': 'Ywp', 'Total Waste': 'Ywa', 'Hazardous Waste': 'Ywh', 'Waste Recycled': 'Yrp', 'People Present': 'pre', 'Man-days Absent': 'abs', 'Absenteeism': 'abp', 'Overtime': 'ot', 'Hours Worked': 'Yhr', 'Thousand Tablets per Man-day': 'tpm'}}     # second measures of a figure
PAIRS = {**{x['pbi']: k for k, x in FIGURES.items() if x['pbi']}, **MORE_PBI}

# +1 more is better, -1 less is better, 0 no judgement; and what it is measured against: another figure, 'set' for settings/review.json
GOAL = {k: (g, t) for _, ls in R.SECTIONS for k, g, t in ls if k in FIGURES}
GOAL.update({k: (-1, 'BC' + k.lstrip('L')) for k in ('rm', 'pm', 'pow', 'ful', 'mnt', 'Llab', 'Lqlb', 'Lovh', 'Ldep')})
GOAL.update({k: (-1, None) for k in ('opl', 'rej', 'oos', 'dev', 'd2', 'env', 'stp', 'chg', 'sst', 'brh', 'but', 'brk', 'lat', 'ret', 'ppl', 'scr', 'rwk', 'abs', 'cpt', 'und', 'jcr', 'jdp', 'jar', 'jod', 'jos') if GOAL.get(k, (0, None))[1] is None}); GOAL.update({k: (1, None) for k in ('exp', 'exs', 'pmg', 'pmp', 'Liq', 'avP', 'spP', 'qlP', 'avK', 'spK', 'qlK', 'tpm', 'prc', 'jon', 'jov', 'jot', 'jen', 'jer', 'jrc', 'jnc') if k not in GOAL or not GOAL[k][0]})
GOAL.update({k: (-1, None) for k in ('Yin', 'Yfa', 'Ymt', 'Ylt', 'Yld', 'Yfr', 'Ysp', 'Yfi', 'Yop', 'Yod', 'Ypl', 'Ypi', 'Yxl', 'Ygt', 'Yg1', 'Yg2', 'Ygp', 'Ywi', 'Ywd', 'Ywt', 'Yex', 'Ywa', 'Ywh', 'Ywn', 'Yst', 'Yso', 'Yco', 'Ycl')}); GOAL.update({k: (1, None) for k in ('Yds', 'Yrs', 'Yth', 'Yta', 'Ywr', 'Ywp', 'Yrp', 'Yac', 'Yct')})      # near misses have no good side: more reports can mean more trust
AGAINST = {'plan': 'plan', 'set': 'target'}                                    # everything else is a budget
BOTH = {'capa': ('cap', 'cop'), 'capas': ('cap', 'cop'), **{w: ('oep', 'oek') for w in ('oee', 'overall equipment effectiveness', 'machine efficiency', 'equipment effectiveness')}}                      # one word, two figures
READ_AS = {'profit': 'Profit was read as EBITDA. Interest and tax are not in the plant data, so there is no net profit.', 'cost': 'Cost was read as Total Cost of the plant.', 'inventory': 'Inventory was read as Total Stock.', 'production': 'Production was read as Tablets Packed.', 'output': 'Output was read as Tablets Packed.'}
MONTHLY = {'Leb', 'Lep', 'Lei', 'Liq', 'Lox', 'tot', 'cpt', 'Llab', 'Lqlb', 'Lovh', 'Ldep'}                      # blank until the month is closed

# ---------------------------------------------------------------------------------------- splits
# A base is: tables, day column, condition, what it can be split by. In a closing base the condition holds :e, the first moment after the period.
R_, B_ = 'JOIN products r ON r.product_id=', 'JOIN batches b ON b.batch_id='; GOODS = dict(supplier='o.supplier_id', material='o.material_id', material_type='m.material_type'); PO = 'purchase_orders o JOIN materials m ON m.material_id=o.material_id'; STOP = 'equipment_downtime w JOIN equipment e ON e.equipment_id=w.equipment_id'
PROCESS = f'e.process_stage IN {M.PROCESS}'; MACH = dict(machine='w.equipment_id', stage='e.process_stage', reason='w.downtime_reason', stop_type='w.downtime_category')
CUST = dict(customer='g.customer_id', region='c.region', customer_type='c.segment', market="CASE WHEN c.segment='EXPORT' THEN 'EXPORT' ELSE 'DOMESTIC' END"); OPEN = lambda when: f'SUM(g.gross_inr-COALESCE((SELECT SUM(q.credit_gross_inr) FROM customer_returns q JOIN invoice_lines l USING(invoice_line_id) WHERE l.invoice_id=g.invoice_id{when}),0))/1e5'
ROOMS = 'JOIN rooms r ON r.room_id=y.room_id'; EVENT = dict(room='r.room_name', shift='y.shift', department='y.department', machine='y.equipment_id', type='y.hazard', root_cause='y.root_cause', severity='y.severity'); DO_ = dict(department='y.owner_department', type='y.control_level'); BIN = dict(type='y.waste_type', source='y.disposal_route')
BASE = {
 'event': (f'safety_incidents y {ROOMS}', 'y.happened_at', '1=1', EVENT), 'act': ('safety_actions y', 'y.opened_on', '1=1', DO_), 'acted': ('safety_actions y', 'y.completed_on', '1=1', DO_), 'openact': ('safety_actions y', None, 'y.opened_on<:e AND (y.completed_on IS NULL OR y.completed_on>=:e)', DO_), 'lateact': ('safety_actions y', None, "date(y.due_date,'+1 day')<:e AND (y.completed_on IS NULL OR y.completed_on>=:e)", DO_),
 'permit': ('work_permits y', 'y.issued_at', '1=1', dict(machine='y.equipment_id', type='y.permit_type')), 'permit_end': ('work_permits y', 'y.closed_at', '1=1', dict(machine='y.equipment_id', type='y.permit_type')), 'round': (f'safety_inspections y {ROOMS}', 'y.inspected_on', '1=1', dict(room='r.room_name')), 'air': (f'workplace_monitoring y {ROOMS}', 'y.measured_on', '1=1', dict(room='r.room_name', type='y.agent')), 'teach': ('safety_training y', 'y.held_on', '1=1', dict(department='y.department', type='y.topic')),
 'carbon': ('emission_records y', 'y.emission_date', '1=1', dict(source='y.emission_source')), 'waste': ('waste_records y', 'y.generated_on', '1=1', BIN), 'waste_out': ('waste_records y', 'y.disposed_on', '1=1', BIN), 'waste_in': ('waste_records y', None, "y.hazard_class='HAZARDOUS' AND y.generated_on<:e AND (y.disposed_on IS NULL OR y.disposed_on>=:e)", BIN), 'task': ('compliance_tasks y', 'y.done_on', '1=1', dict(department='y.owner_department', type='y.area')),
 'pack': (f'packaging_operations p {B_}p.batch_id', 'p.finished_at', '1=1', dict(product='b.product_id', machine='p.equipment_id', batch='p.batch_id')),
 'step': (f'batch_steps t {B_}t.batch_id', 't.finished_at', "t.step_status='COMPLETED'", dict(product='b.product_id', machine='t.equipment_id', stage='t.process_stage', batch='t.batch_id')),
 'redo': (f'batch_steps t {B_}t.batch_id', 't.started_at', 't.is_rework=1', dict(product='b.product_id', machine='t.equipment_id', stage='t.process_stage', batch='t.batch_id')),
 'order': ('production_orders o', 'o.planned_start', '1=1', dict(product='o.product_id')), 'begun': ('production_orders o', 'o.actual_start', '1=1', dict(product='o.product_id')),
 'qa': ('batches b', 'b.qa_decision_at', "b.batch_status IN ('RELEASED','REJECTED')", dict(product='b.product_id', reason='b.rejection_reason', batch='b.batch_id')),
 'wait': (f'batches b JOIN {M.PACKED} k ON k.batch_id=b.batch_id', 'b.qa_decision_at', '1=1', dict(product='b.product_id', batch='b.batch_id')),
 'lab': ('qc_inspections q LEFT JOIN batches b ON b.batch_id=q.batch_id LEFT JOIN material_lots l ON l.material_lot_id=q.material_lot_id', 'q.decided_at', '1=1', dict(test_type='q.inspection_type', product='b.product_id', material='l.material_id', supplier='l.supplier_id')),
 'dev': ('deviations v LEFT JOIN batches b ON b.batch_id=v.batch_id', 'v.raised_at', '1=1', dict(severity='v.severity', type='v.deviation_type', root_cause='v.root_cause_category', product='b.product_id', machine='v.equipment_id', room='v.room_id')),
 'capa': ('capas c', 'c.opened_date', '1=1', dict(department='c.owner_department', type='c.action_type')), 'room': ('environmental_monitoring n', 'n.reading_at', '1=1', dict(room='n.room_id')),
 'stop': (STOP, 'w.started_at', '1=1', MACH), 'down': (STOP, 'w.started_at', f"w.downtime_category='BREAKDOWN' AND {PROCESS}", MACH),
 'job': ('maintenance_orders k JOIN equipment e ON e.equipment_id=k.equipment_id', 'k.finished_at', '1=1', dict(machine='k.equipment_id', stage='e.process_stage', job_type='k.order_type')), 'pm': ('preventive_maintenance k JOIN equipment e ON e.equipment_id=k.equipment_id', 'k.planned_date', '1=1', dict(machine='k.equipment_id', stage='e.process_stage')),
 'util': ('utility_consumption u', 'u.usage_date', '1=1', dict(source='u.utility_type')), 'hr': ('shift_attendance h', 'h.work_date', '1=1', dict(department='h.department', shift='h.shift')),
 'buy': (PO, 'o.order_date', '1=1', GOODS), 'got': (PO, 'o.received_date', '1=1', GOODS), 'bill': (PO, 'o.invoice_date', '1=1', GOODS), 'pay': (PO, 'o.payment_date', '1=1', GOODS),
 'move': ('inventory_movements i LEFT JOIN materials m ON m.material_id=i.material_id', 'i.posted_at', '1=1', dict(material='i.material_id', material_type='m.material_type', product='i.product_id')),
 'ship': ('dispatches x JOIN customers c ON c.customer_id=x.customer_id', 'x.dispatch_date', '1=1', dict(product='x.product_id', customer='x.customer_id', region='c.region', customer_type='c.segment', market="CASE WHEN c.segment='EXPORT' THEN 'EXPORT' ELSE 'DOMESTIC' END")),
 'use': (f'material_consumption c JOIN materials m ON m.material_id=c.material_id {B_}c.batch_id', 'c.issued_at', '1=1', dict(material='c.material_id', product='b.product_id', batch='c.batch_id')),
 **{k: (f'{t} JOIN customers c ON c.customer_id=g.customer_id', d, '1=1', {**CUST, **({} if k == 'cash' or k == 'billed' else dict(product='g.product_id')), **more}) for k, t, d, more in (('sold_order', 'sales_orders g', 'g.order_date', {}), ('done_order', 'sales_orders g', 'g.delivered_on', {}), ('asked', 'sales_enquiries g', 'g.received_on', dict(channel='g.channel')), ('answered', 'sales_enquiries g', 'g.closed_on', dict(channel='g.channel', reason='g.lost_reason')), ('billed', 'customer_invoices g', 'g.invoice_date', {}), ('cash', 'customer_receipts g', 'g.received_on', {}), ('settled', 'customer_invoices g', 'g.paid_on', {}))},
 'book': ('sales_orders g JOIN customers c ON c.customer_id=g.customer_id', None, 'g.order_date<:e AND (COALESCE(g.delivered_on,g.cancelled_on) IS NULL OR COALESCE(g.delivered_on,g.cancelled_on)>=:e)', {**CUST, 'product': 'g.product_id'}),
 'owing': ('customer_invoices g JOIN customers c ON c.customer_id=g.customer_id', None, 'g.invoice_date<:e AND (g.paid_on IS NULL OR g.paid_on>=:e)', CUST), 'owing_late': ('customer_invoices g JOIN customers c ON c.customer_id=g.customer_id', None, "date(g.due_date,'+1 day')<:e AND (g.paid_on IS NULL OR g.paid_on>=:e)", CUST),
 'spend': ('marketing_spend g JOIN marketing_campaigns p ON p.campaign_id=g.campaign_id', 'g.spent_on', '1=1', dict(product='p.product_id', type='g.spend_type', customer_type='p.target_segment')),
 'openorder': ('production_orders o', None, 'o.actual_start<:e AND (o.actual_finish IS NULL OR o.actual_finish>=:e)', dict(product='o.product_id')),
 'opentest': (f'batches b JOIN {M.PACKED} k ON k.batch_id=b.batch_id', None, 'k.f<:e AND (b.qa_decision_at IS NULL OR b.qa_decision_at>=:e)', dict(product='b.product_id', batch='b.batch_id')),
 'opendev': ('deviations v LEFT JOIN batches b ON b.batch_id=v.batch_id', None, 'v.raised_at<:e AND (v.closed_at IS NULL OR v.closed_at>=:e)', dict(severity='v.severity', type='v.deviation_type', root_cause='v.root_cause_category', product='b.product_id')),
 'opencapa': ('capas c', None, 'c.opened_date<:e AND (c.completed_date IS NULL OR c.completed_date>=:e)', dict(department='c.owner_department', type='c.action_type')),
 'lateorder': (PO, None, "date(o.promised_date,'+1 day')<:e AND (o.received_date IS NULL OR o.received_date>=:e)", GOODS), 'openbuy': (PO, None, 'o.order_date<:e AND (o.received_date IS NULL OR o.received_date>=:e)', GOODS), 'openbill': (PO, None, 'o.invoice_date<:e AND (o.payment_date IS NULL OR o.payment_date>=:e)', GOODS),
 'latebill': (PO + ' JOIN suppliers s ON s.supplier_id=o.supplier_id', None, "date(o.invoice_date,'+'||CAST(s.payment_terms_days+1 AS INT)||' day')<:e AND (o.payment_date IS NULL OR o.payment_date>=:e)", GOODS),
 'store': ('inventory_movements i LEFT JOIN materials m ON m.material_id=i.material_id', None, 'i.posted_at<:e', dict(material='i.material_id', material_type='m.material_type', product='i.product_id')),
 'inbatch': (f'material_consumption c {B_}c.batch_id JOIN production_orders o ON o.production_order_id=b.production_order_id', None, "date(c.issued_at)<:e AND (o.actual_finish IS NULL OR MAX(date(o.actual_finish),date(c.issued_at))>=:e)", dict(product='b.product_id', batch='c.batch_id', material='c.material_id'))}
# figure: base, sum, sum below the line, times, what the line below counts, extra condition
L5 = 1e5; count = 'COUNT(*)'; bad = lambda st, where: ('step', 'SUM(COALESCE(t.rejected_tablets,0))', f'SUM(CASE WHEN {M.LAST_STEP} THEN t.output_qty ELSE 0 END+COALESCE(t.rejected_tablets,0))', 100, 'tablets', where)
SPLIT = {
 **{k: ('event', count, None, 1, '', w) for k, w in (('Yin', "y.incident_type='INJURY'"), ('Yfa', "y.severity='FIRST AID'"), ('Ymt', "y.severity='MEDICAL TREATMENT'"), ('Ylt', "y.severity='LOST TIME'"), ('Ynm', "y.incident_type='NEAR MISS'"), ('Yuc', "y.incident_type='UNSAFE CONDITION'"), ('Ysp', "y.incident_type='SPILL'"), ('Yfi', "y.incident_type='FIRE'"))}, 'Yao': ('act', count), 'Yac': ('acted', count), 'Yop': ('openact', count), 'Yod': ('lateact', count),
 'Ypt': ('permit', count), 'Ypi': ('permit', count, None, 1, '', 'y.isolation_checked=0'), 'Ypl': ('permit_end', count, None, 1, '', 'y.closed_at>y.valid_until'), 'Yrs': ('round', 'SUM(y.points_ok)', 'SUM(y.points_checked)', 100, 'points checked'), 'Yxl': ('air', count, None, 1, '', 'y.within_limit=0'), 'Yth': ('teach', 'SUM(y.attended*y.hours_each)'), 'Yta': ('teach', 'SUM(y.attended)', 'SUM(y.invited)', 100, 'people invited'),
 'Ygt': ('carbon', 'SUM(y.co2e_kg)/1e3'), 'Yg1': ('carbon', 'SUM(y.co2e_kg)/1e3', None, 1, '', 'y.scope=1'), 'Ywa': ('waste', 'SUM(y.quantity_kg)'), 'Ywh': ('waste', 'SUM(y.quantity_kg)', None, 1, '', "y.hazard_class='HAZARDOUS'"), 'Ywn': ('waste', 'SUM(y.quantity_kg)', None, 1, '', "y.hazard_class<>'HAZARDOUS'"), 'Yst': ('waste_in', 'SUM(y.quantity_kg)'), 'Yct': ('task', count),
 'jon': ('sold_order', count), 'jov': ('sold_order', 'SUM(g.order_value_inr)/1e5'), 'jop': ('book', count), 'job': ('book', 'SUM(g.order_value_inr)/1e5'), 'jot': ('done_order', 'SUM(date(g.delivered_on)<=date(g.requested_date))', count, 100, 'orders delivered'), 'jen': ('asked', count), 'jer': ('answered', "SUM(g.outcome='WON')", count, 100, 'enquiries closed'), 'jgr': ('billed', 'SUM(g.gross_inr)/1e5'), 'jgs': ('billed', 'SUM(g.gst_inr)/1e5'), 'jrc': ('cash', 'SUM(g.amount_inr)/1e5'), 'jdp': ('settled', 'SUM(julianday(date(g.paid_on))-julianday(date(g.invoice_date)))', count, 1, 'invoices paid'), 'jar': ('owing', OPEN(' AND q.returned_on<:e')), 'jod': ('owing_late', OPEN('')), 'jms': ('spend', 'SUM(g.amount_inr)/1e5'),
 'packed': ('pack', 'SUM(p.packed_tablets)/1e5', None, 1, '', M.last_pack()), 'plan': ('order', 'SUM(o.order_quantity_tablets)/1e5'), 'ach': ('of', 'packed', 'plan', 100, 'lakh tablets planned'), 'bst': ('begun', count), 'bpk': ('pack', count, None, 1, '', M.last_pack()), 'wip': ('openorder', count), 'rwk': ('redo', count),
 **{f'o{i}': ('step', 'SUM(t.output_qty)' + ('/1e5' if i > 4 else ''), None, 1, '', f"t.process_stage='{a}' AND {M.LAST_STEP}") for i, a in enumerate(M.AREAS[:6], 1)}, **{f'rj{i}': bad(a, f"t.process_stage='{a}'") for i, a in ((5, 'COMPRESSION'), (6, 'COATING'), (7, 'PACKAGING'))}, 'run': ('step', 'SUM(t.run_hours)'),
 'yld': ('qa', 'SUM(b.packed_tablets)', 'SUM(CASE WHEN b.packed_tablets IS NOT NULL THEN b.theoretical_tablets END)', 100, 'tablets possible'), 'dec': ('qa', count), 'rel': ('qa', "SUM(b.batch_status='RELEASED')"), 'rej': ('qa', count, None, 1, '', "b.batch_status='REJECTED'"), 'rejp': ('qa', "SUM(b.batch_status='REJECTED')", count, 100, 'batches decided'), 'rft': ('qa', "SUM(b.batch_status='RELEASED' AND b.rework_count=0)", count, 100, 'batches decided'), 'und': ('opentest', count), 'tat': ('wait', 'SUM(julianday(b.qa_decision_at)-julianday(k.f))', count, 1, 'batches decided'),
 'qfp': ('lab', count, None, 1, '', "q.inspection_type='FINISHED PRODUCT'"), 'qrm': ('lab', count, None, 1, '', "q.inspection_type='INCOMING MATERIAL'"), 'oos': ('lab', 'SUM(q.is_oos)'), 'dev': ('dev', count), **{f'd{i}': ('dev', count, None, 1, '', f"v.severity='{n}'") for i, n in ((1, 'CRITICAL'), (2, 'MAJOR'), (3, 'MINOR'))}, 'dop': ('opendev', count), 'cap': ('capa', count), 'cop': ('opencapa', count), 'env': ('room', 'SUM(n.is_excursion)'), 'evp': ('room', 'SUM(n.is_excursion)', count, 100, 'readings'),
 'stp': ('stop', 'SUM(w.duration_minutes)/60.0'), 'chg': ('stop', 'SUM(w.duration_minutes)/60.0', None, 1, '', "w.downtime_category='CHANGEOVER AND CLEANING'"), 'sst': ('stop', 'SUM(w.duration_minutes)/60.0', None, 1, '', "w.downtime_category='SHORT STOP'"), 'brh': ('down', 'SUM(w.duration_minutes)/60.0'), 'but': ('stop', 'SUM(w.duration_minutes)/60.0', None, 1, '', "w.downtime_category='BREAKDOWN' AND e.process_stage='UTILITY'"), 'brk': ('down', count), 'mttr': ('down', 'SUM(w.duration_minutes)/60.0', count, 1, 'breakdowns'), 'mtbf': ('of', 'run', 'brk', 1, 'breakdowns'),
 'pmd': ('pm', count), 'pmt': ('pm', "SUM(k.compliance_status='ON TIME')"), 'pmc': ('pm', "SUM(k.compliance_status='ON TIME')", count, 100, 'jobs due'), 'mnt': ('job', 'SUM(k.total_cost_inr)/1e5'), 'kwh': ('util', 'SUM(u.consumption)', None, 1, '', "u.utility_type IN ('GRID ELECTRICITY','GENERATOR ELECTRICITY')"), 'ful': ('util', 'SUM(u.cost_inr)/1e5', None, 1, '', "u.utility_type<>'GRID ELECTRICITY'"),
 'pre': ('hr', "SUM(h.attendance_status='PRESENT')"), 'abs': ('hr', "SUM(h.attendance_status='ABSENT')"), 'lev': ('hr', "SUM(h.attendance_status='LEAVE')"), 'ot': ('hr', 'SUM(h.overtime_hours)'), 'abp': ('hr', "SUM(h.attendance_status='ABSENT')", "SUM(h.attendance_status IN ('ABSENT','PRESENT'))", 100, 'man-days'),
 'pon': ('buy', count), 'pov': ('buy', 'SUM(o.order_value_inr)/1e5'), 'opn': ('openbuy', count), 'opl': ('lateorder', count), 'opv': ('openbuy', 'SUM(o.order_value_inr)/1e5'), 'grv': ('got', 'SUM(o.received_qty*o.unit_price_inr)/1e5'), 'dlv': ('got', count), 'lat': ('got', 'SUM(o.days_late>0)'), 'otp': ('got', 'SUM(o.days_late<=0)', count, 100, 'deliveries'), 'ret': ('got', "SUM(o.order_status='RETURNED TO SUPPLIER')"),
 'ppv': ('got', 'SUM(o.received_qty*(o.unit_price_inr-m.base_price_inr))', 'SUM(o.received_qty*m.base_price_inr)', 100, 'INR at standard price'), 'ppl': ('got', 'SUM(o.received_qty*(o.unit_price_inr-m.base_price_inr))/1e5'), 'inv': ('bill', 'SUM(o.invoice_amount_inr)/1e5'), 'paid': ('pay', 'SUM(o.invoice_amount_inr)/1e5'), 'due': ('openbill', 'SUM(o.invoice_amount_inr)/1e5'), 'ovd': ('latebill', 'SUM(o.invoice_amount_inr)/1e5'),
 'srm': ('store', 'SUM(i.value_inr)/1e5', None, 1, '', 'i.material_id IS NOT NULL'), 'sfg': ('store', 'SUM(i.value_inr)/1e5', None, 1, '', 'i.product_id IS NOT NULL'), 'sfq': ('store', 'SUM(i.quantity)/1e3', None, 1, '', 'i.product_id IS NOT NULL'), 'wvl': ('inbatch', 'SUM(c.cost_inr)/1e5'), 'iss': ('move', '-SUM(i.value_inr)/1e5', None, 1, '', "i.movement_type='261 ISSUE TO BATCH'"), 'scr': ('move', '-SUM(i.value_inr)/1e5', None, 1, '', "i.movement_type='551 SCRAP'"),
 'rev': ('ship', 'SUM(x.revenue_inr)/1e5'), 'tab': ('ship', 'SUM(x.tablets)/1e5'), 'shp': ('ship', 'COUNT(DISTINCT x.shipment_id)'), 'prc': ('ship', 'SUM(x.revenue_inr)', 'SUM(x.tablets)', 1000, 'tablets sold'), 'dom': ('ship', 'SUM(x.revenue_inr)/1e5', None, 1, '', "c.segment<>'EXPORT'"), 'exp': ('ship', 'SUM(x.revenue_inr)/1e5', None, 1, '', "c.segment='EXPORT'"), 'exs': ('ship', "SUM(CASE WHEN c.segment='EXPORT' THEN x.revenue_inr ELSE 0 END)", 'SUM(x.revenue_inr)', 100, 'INR sold'),
 'rm': ('use', 'SUM(c.cost_inr)/1e5', None, 1, '', "m.material_type<>'PACKAGING'"), 'pm': ('use', 'SUM(c.cost_inr)/1e5', None, 1, '', "m.material_type='PACKAGING'")}
# Splits that the workbook engine already has as figures of their own
NAMES = {**F.HEADS, 'mnt': 'Repairs & Maintenance'}
READY = {
 ('oep', 'machine'): {m: 'e' + m for m in PRESS}, ('oek', 'machine'): {m: 'e' + m for m in LINE}, ('oep', 'part'): {'Availability': 'avP', 'Speed': 'spP', 'Quality': 'qlP'}, ('oek', 'part'): {'Availability': 'avK', 'Speed': 'spK', 'Quality': 'qlK'},
 ('tot', 'cost_head'): {NAMES[k]: ('L' + k if k in FIXED else k) for k in F.ORDER}, ('Lox', 'cost_head'): {NAMES[k]: ('L' + k if k in FIXED else k) for k in R.OPEX}, ('cpt', 'cost_head'): {NAMES[k]: 'U' + k for k in F.ORDER}, ('Lmt', 'cost_head'): {'Raw Material': 'rm', 'Packing Material': 'pm', 'Change in Finished Goods and WIP': 'Lch'},
 ('Win', 'stock_type'): {'Raw and Packing Material': 'srm', 'Work in Progress': 'wvl', 'Finished Goods': 'sfg'}, ('pmg', 'product'): {p: 'g' + p for p, _ in PRODUCT}, ('pmp', 'product'): {p: 'h' + p for p, _ in PRODUCT}}
EXTRA += [(f'g{p}', n, 'INR Lakh', '={r%s}-{x%s}' % (p, p), 1, 2, '') for p, n in PRODUCT] + [(f'h{p}', n, '%', '=({r%s}-{x%s})/{r%s}*100' % (p, p, p), 1, 1, '') for p, n in PRODUCT]
GOAL_OF = {('rev', 'product'): 'BR', ('tab', 'product'): 'BQ', ('packed', 'product'): 'pl', ('tot', 'cost_head'): 'BC', ('Lox', 'cost_head'): 'BC'}       # splits with a budget or plan for each item
SHARE = {'Lgm': 'Lgp', 'Leb': 'Lep', 'Lei': 'Liq', 'pmg': 'pmp', 'rej': 'rejp', 'abs': 'abp', 'env': 'evp', 'exp': 'exs', 'pmt': 'pmc', 'lat': 'otp', 'ppl': 'ppv', 'ovd': 'due', 'jod': 'jos'}          # the figure that belongs next to it
IN_PERCENT = {k: SHARE[k] for k in ('Lgm', 'Leb', 'Lei', 'pmg', 'rej', 'abs', 'env', 'exp')}
RATIO_READY = {'oep', 'oek', 'pmp'}                                             # the parts of these do not add up, by nature
NOT = {**{k: {'severity'} for k in ('Yfa', 'Ymt', 'Ylt', 'Ynm', 'Yuc', 'Ysp', 'Yfi')}, 'jer': {'reason'}, 'jdp': {'product'}, **{k: {'reason'} for k in ('yld', 'dec', 'rel', 'rejp', 'rft')}, **{f'o{i}': {'stage'} for i in range(1, 7)}, **{k: {'stage'} for k in ('rj5', 'rj6', 'rj7')}, **{k: {'stop_type'} for k in ('chg', 'sst', 'brh', 'but', 'brk', 'mttr')}, **{k: {'severity'} for k in ('d1', 'd2', 'd3')}, 'qfp': {'test_type', 'material', 'supplier'}, 'qrm': {'test_type', 'product'}, 'srm': {'product'}, 'iss': {'product'}, 'sfg': {'material', 'material_type'}, 'sfq': {'material', 'material_type'}, 'shp': {'product'}, 'dom': {'market', 'customer_type'}, 'exp': {'market', 'customer_type'}}     # splits that would say nothing
def ways(k): return sorted(({w for f, w in READY if f == k} | set(BASE[SPLIT[k][0]][3] if k in SPLIT and SPLIT[k][0] != 'of' else set(ways(SPLIT[k][1])) & set(ways(SPLIT[k][2])) if k in SPLIT else ()) | ({'cause'} if k in ('Leb', 'Lei', 'Lgm', 'Ctr') else set())) - NOT.get(k, set()))
def install(): M.ITEM.update({x[0]: x for x in EXTRA})
def add(s):
    """The extra figures for an engine that has read the master database."""
    install(); s.v.update({x[0]: s.series(x[3], x[4], x[0]) for x in EXTRA if x[3][0] != '='})

TABLES = {
 'batches': 'one row per batch: product, size, packed tablets, yield, QA decision, status', 'production_orders': 'one row per batch order: planned and real start, finish, delay reason', 'batch_steps': 'each process step of a batch: machine, start, end, output, rejects', 'packaging_operations': 'packing run of each batch', 'process_parameters': 'in-process readings with limits', 'material_consumption': 'material lots used in each batch, with cost',
 'material_lots': 'lots received: supplier, dates, status, particle size (api_d90_micron)', 'inventory_movements': 'every stock movement, quantity and value', 'purchase_orders': 'orders, promised and received dates, price, invoice, payment', 'dispatches': 'what was sent to which customer, with revenue', 'qc_inspections': 'lab inspections of lots and batches', 'qc_results': 'single test results with limits', 'deviations': 'deviations with severity and root cause', 'capas': 'corrective and preventive actions',
 'equipment_downtime': 'every machine stop with reason and minutes', 'maintenance_orders': 'maintenance jobs with cost', 'breakdown_maintenance': 'breakdown details: failure mode, cause, repair hours', 'preventive_maintenance': 'service jobs, planned and done', 'spare_parts': 'spare part list', 'spare_parts_usage': 'spare parts used in jobs', 'sensor_readings_15min': 'machine sensors every 15 minutes, newest months only. For an average use running_minutes > 0, otherwise standstill counts as zero', 'machine_readings_hourly': 'running minutes, vibration, temperature, motor current and power of each machine by the hour, the whole history. For an average use running_minutes > 0, otherwise standstill counts as zero', 'environmental_monitoring': 'room temperature, humidity, pressure',
 'utility_consumption': 'power, gas, water, steam by day', 'shift_attendance': 'attendance by department and shift, without employee numbers', 'headcount': 'number of people by department and role', 'monthly_costs': 'cost heads of closed months, budget and actual', 'cost_budget': 'cost budget by month', 'sales_budget': 'sales budget by month and product', 'production_plan': 'monthly plan by product, older months only', 'audit_trail': 'changes in batch records, without the user',
 'production_confirmations': 'quantity, scrap, machine and labour minutes confirmed for each finished step', 'capacity_daily': 'minutes each production machine was available and used, by day', 'purchase_requisitions': 'requests to buy, with approval and the purchase order they became', 'supplier_quotations': 'prices and lead times that suppliers offered, and which one was chosen',
 'sales_orders': 'customer orders: ordered, requested and delivered', 'customer_invoices': 'one row per invoice: net, GST, due day, payment day', 'invoice_lines': 'invoice lines, each from one dispatch line', 'customer_returns': 'goods that came back, with reason and credit', 'customer_receipts': 'money received from customers', 'supplier_payments': 'money paid to suppliers',
 'gl_accounts': 'ledger accounts', 'cost_centres': 'cost centres', 'journal_entries': 'ledger lines, debit and credit. Covers purchases, sales, material, energy and marketing, not wages or overhead, so it is no full profit statement', 'marketing_campaigns': 'campaigns with product, segment, dates and budget', 'marketing_spend': 'marketing spend by day and campaign', 'sales_enquiries': 'customer enquiries: won, lost with reason, or open',
 'safety_incidents': 'injuries, near misses, unsafe conditions, spills and fires, with place, danger and cause. No person is named', 'safety_actions': 'what was decided after a safety event, with owner and due day', 'work_permits': 'permits to work, each from a maintenance order', 'safety_inspections': 'weekly safety rounds by room', 'workplace_monitoring': 'dust and noise tests by room, with the plant limit', 'safety_training': 'safety training by department and topic',
 'emission_records': 'carbon by day and source: quantity, factor, kg CO2e', 'effluent_daily': 'water taken in, reused and discharged by day, with pH, COD, BOD and solids', 'waste_records': 'waste by type, way out, day it came and day it left', 'compliance_tasks': 'compliance calendar: returns, inspections, drills', 'supplier_esg_reviews': 'yearly review of each supplier: environment, labour, safety, ethics',
 'v_safety_open': 'safety actions not done yet', 'v_waste_in_store': 'hazardous waste still in the store', 'v_carbon_monthly': 'carbon by month and source',
 'v_order_book': 'customer orders not delivered yet', 'v_receivables': 'customer invoices not paid yet, after credits', 'v_ledger_balance': 'balance of each ledger account', 'v_campaign_results': 'budget, spend, enquiries and won orders of each campaign',
 'products': 'the five products', 'materials': 'raw and packing materials', 'suppliers': 'suppliers and payment days', 'customers': 'customers, region and segment', 'equipment': 'machines', 'rooms': 'rooms and their limits', 'bill_of_materials': 'recipe: material per batch', 'calendar': 'working days and holidays', 'data_quality_daily': 'score of each file that arrived', 'data_problems': 'data problems found by the checks',
 'forecast_machines': 'breakdown risk of each machine, made this morning', 'forecast_stock': 'stock, daily use, days left and order advice for each material', 'forecast_batches': 'lab risk of batches still in work', 'forecast_other': 'other forecasts, such as demand, delays and cost', 'forecast_reliability': 'which forecasts may be used, and how much better than a simple rule',
 'annual_plan': 'the Annual Operating Plan of the next year: outlook, plan and quarters for each figure, draft or approved', 'annual_plan_months': 'the same plan by month',
 'analysis_causes': 'six questions about causes, with the tested answer', 'analysis_failed_batches': 'main cause of each rejected batch', 'analysis_actions': 'what to change, and what it is worth in a year', 'analysis_lab_limits': 'how safely each lab test stays inside its limit (Ppk)'}
if __name__ == '__main__':
    d = None
    for x in FIGURES.values():
        if x['dept'] != d: d = x['dept']; print(f'\n{d.upper()}')
        print(f'  {x["name"]:36} {x["meaning"]}')
    print(f'\n{len(FIGURES)} figures, {len(PAIRS)} of them compared with Power BI')
