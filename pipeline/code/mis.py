#!/usr/bin/env python3
"""Plant MIS as two Excel files: 7_mis/Daily_MIS.xlsx (dates across) and 7_mis/Monthly_MIS.xlsx (months across).

  python3 code/mis.py run        make both files (done by every scheduled run)
  python3 code/mis.py status     when they were made, and did the checks pass

Both have a Summary and one sheet for each department, and both are made from the same daily figures in one go, so they agree.
Type another date on the Summary and every sheet follows. All visible figures are formulas over the hidden sheet Data.
It only reads 5_master/master.db. The files are replaced only when both are whole; if one is open in Excel, both wait.
"""
import argparse, calendar, datetime as dt, json, math, os, re, shutil, sqlite3, sys, time, zipfile
from pathlib import Path
HERE = Path(__file__).resolve().parent; HOME = HERE.parent
try: import xlsxwriter
except ImportError: sys.path[:0] = [str(p) for p in (HERE / 'vendor').glob('xlsxwriter-*.whl')]; import xlsxwriter
from xlsxwriter.utility import xl_col_to_name as L
FIRST = dt.date(2024, 4, 1); LAKH = 100000; TOP = 7                                         # TOP: first content row, counted from 0
AREAS = ['DISPENSING', 'GRANULATION', 'DRYING', 'BLENDING', 'COMPRESSION', 'COATING', 'PACKAGING']; PROCESS = "('" + "','".join(AREAS) + "')"
PRODUCT = [('FG-101', 'Metformin HCl 500 mg'), ('FG-102', 'Paracetamol 500 mg'), ('FG-103', 'Amlodipine 5 mg'), ('FG-104', 'Atorvastatin 20 mg'), ('FG-105', 'Losartan Potassium 50 mg')]
CUSTOMER = [('CUS-01', 'Meridian Health Distribution'), ('CUS-02', 'Sunrise Pharmacies'), ('CUS-03', 'State Medical Stores A'), ('CUS-04', 'Carewell Hospitals'), ('CUS-05', 'Northline Wholesale'), ('CUS-06', 'Generica Export GmbH'), ('CUS-07', 'Atlas Med Trading'), ('CUS-08', 'Pacific Rx Import')]
MACHINE = [('TCP-01', 'Compression TCP-01'), ('TCP-02', 'Compression TCP-02'), ('TCP-03', 'Compression TCP-03'), ('BLI-01', 'Blister Line BLI-01'), ('BLI-02', 'Blister Line BLI-02'), ('BLI-03', 'Blister Line BLI-03')]
KIND = [('API', 'API'), ('EXCIPIENT', 'Excipients'), ('COATING', 'Coating Material'), ('PACKAGING', 'Packing Material')]
DEPT = ['Production', 'Packaging', 'Quality Control', 'Quality Assurance', 'Maintenance', 'Warehouse']
PART = ['worked', 'run', 'made', 'possible', 'good']
def oee(m): return '={%s run}/{%s worked}*MIN(1,{%s made}/{%s possible})*{%s good}/{%s made}*100' % ((m,) * 6)
def plus(*ids): return '=' + '+'.join('{%s}' % i for i in ids)
def per(sql_date, what, table, where='1=1'): return f'SELECT date({sql_date}) d, {what} FROM {table} WHERE {sql_date} IS NOT NULL AND {where} GROUP BY d'
# A batch that is dried, coated or packed a second time counts once, with the result of the last run. Rejected tablets of every run count.
LAST_STEP = 'NOT EXISTS (SELECT 1 FROM batch_steps z WHERE z.batch_id=t.batch_id AND z.process_stage=t.process_stage AND z.step_no>t.step_no)'
def last_pack(a='p'): return f'NOT EXISTS (SELECT 1 FROM packaging_operations z WHERE z.batch_id={a}.batch_id AND z.started_at>{a}.started_at)'
def step(stage, what='output_qty'): return per('t.finished_at', f'SUM(t.{what})', 'batch_steps t', f"t.step_status='COMPLETED' AND t.process_stage='{stage}'" + (f' AND {LAST_STEP}' if what == 'output_qty' else ''))
def packed(p): return per('p.finished_at', 'SUM(p.packed_tablets)', 'packaging_operations p JOIN batches b USING(batch_id)', f"b.product_id='{p}' AND {last_pack()}")
def stops(what, kind, where='1=1'): return per('started_at', what, 'equipment_downtime JOIN equipment e USING(equipment_id)', f"downtime_category='{kind}' AND {where}")
def staff(what, where='1=1'): return per('work_date', what, 'shift_attendance', where)
def used(kind, what='consumption'): return per('usage_date', f'SUM({what})', 'utility_consumption', f"utility_type IN ('{kind}')")
def got(what, where='1=1'): return per('received_date', what, 'purchase_orders JOIN materials USING(material_id)', where)
def sold(what, where): return per('dispatch_date', what, 'dispatches', where)
def balance(*parts): return 'close:SELECT d, SUM(v) FROM (' + ' UNION ALL '.join(parts) + ') GROUP BY 1'
def stock(where, what='value_inr'): return f'close:SELECT date(posted_at), SUM({what}) FROM inventory_movements LEFT JOIN materials USING(material_id) WHERE {where} GROUP BY 1'
# Money owed by customers. An invoice counts from its day until the day it is paid; a credit note lowers it. Late starts the day after the due day.
OWED = "(SELECT i.*, c.segment, date(i.due_date) due, date(i.paid_on) pd, i.gross_inr-COALESCE((SELECT SUM(q.credit_gross_inr) FROM customer_returns q JOIN invoice_lines l USING(invoice_line_id) WHERE l.invoice_id=i.invoice_id),0) open FROM customer_invoices i JOIN customers c USING(customer_id))"
def owed(where='1=1'): return balance(f'SELECT date(invoice_date) d, gross_inr v FROM {OWED} WHERE {where}', f'SELECT date(q.returned_on), -q.credit_gross_inr FROM customer_returns q JOIN invoice_lines l USING(invoice_line_id) JOIN {OWED} z ON z.invoice_id=l.invoice_id WHERE {where}', f'SELECT pd, -paid_inr FROM {OWED} WHERE pd IS NOT NULL AND {where}')
def late(a, b=None):
    """Unpaid money that is a to b days past its due day."""
    out = f"date(due,'+{b + 1} day')" if b else 'NULL'; return balance(f"SELECT date(due,'+{a} day') d, open v FROM {OWED} WHERE pd IS NULL OR pd>=date(due,'+{a} day')", f"SELECT CASE WHEN pd IS NULL THEN {out} WHEN {out} IS NULL OR pd<{out} THEN pd ELSE {out} END d, -open FROM {OWED} WHERE (pd IS NULL OR pd>=date(due,'+{a} day')) AND COALESCE(pd,{out}) IS NOT NULL")
SEGMENT = [('WHOLESALER', 'Wholesalers'), ('RETAIL CHAIN', 'Retail Chains'), ('HOSPITAL', 'Hospitals'), ('GOVERNMENT', 'Government'), ('EXPORT', 'Export')]; CASH = 'Sales & Cash'
PACKED = '(SELECT batch_id, MAX(finished_at) f FROM packaging_operations GROUP BY 1 HAVING SUM(finished_at IS NULL)=0)'
COSTS = [('rm', 'Raw Material', 'RAW MATERIAL'), ('pm', 'Packing Material', 'PACKAGING MATERIAL'), ('pow', 'Electricity', 'ELECTRICITY'), ('ful', 'Fuel & Water', 'FUEL AND WATER'), ('mnt', 'Maintenance', 'MAINTENANCE'), ('lab', 'Labour', 'LABOUR'), ('qlb', 'Quality & Laboratory', 'QUALITY AND LABORATORY'), ('dep', 'Depreciation', 'DEPRECIATION'), ('ovh', 'Plant Overhead', 'PLANT OVERHEAD')]
DAILYCOST = ['rm', 'pm', 'pow', 'ful', 'mnt']; FIXED = ['lab', 'qlb', 'dep', 'ovh']; DONE = '/({me}>0)'                          # DONE: empty until the month-end file is in

SAFE, GREEN = 'Safety', 'Environment'
def hurt(kind): return per('happened_at', 'COUNT(*)', 'safety_incidents', f"severity='{kind}'")
def seen(kind): return per('happened_at', 'COUNT(*)', 'safety_incidents', f"incident_type='{kind}'")
def after_due(t, due, done): return balance(f"SELECT date({due},'+1 day') d, 1 v FROM {t} WHERE {done} IS NULL OR date({done})>date({due})", f'SELECT date({done}), -1 FROM {t} WHERE date({done})>date({due})')
def carbon(where): return per('emission_date', 'SUM(co2e_kg)/1000.0', 'emission_records', where)
def waste(where, day='generated_on'): return per(day, 'SUM(quantity_kg)', 'waste_records', where)
HAZ = "hazard_class='HAZARDOUS'"; OLD = "date(generated_on,'+91 day')"                                # hazardous waste may stay 90 days

# Sheets > sections > lines: id, name, UOM, how, divide by, decimals, look, files (D daily, M monthly).
# how: SQL = sum of days | 'close:' balance at the end | '=' worked out from other lines | 'roll:a/b' last 12 months, per million | 'since:' days since the last one | 'cost:' and 'budget:' month-end file.  look: b bold total, s red to green, h darker is worse, f red when above zero, v over is red, n minus is red, c adds up from the 1st of the month
S = [
 ('Operations', [
  ('Production Plan', [
   ('plan', 'Production Plan', 'Lakh Tab', per('planned_start', 'SUM(order_quantity_tablets)', 'production_orders'), LAKH, 2, ''), ('packed', 'Total Packed', 'Lakh Tab', plus(*[p for p, _ in PRODUCT]), 1, 2, 'b'), ('ach', 'Plan Achieved (Cum.)', '%', '={packed}/{plan}*100', 1, 1, 'sc')]),
  ('Product-wise Packing', [(p, n, 'Lakh Tab', packed(p), LAKH, 2, '') for p, n in PRODUCT]),
  ('Stage-wise Output', [
   ('o1', 'Dispensing', 'Kg', step('DISPENSING'), 1, 0, ''), ('o2', 'Granulation', 'Kg', step('GRANULATION'), 1, 0, ''), ('o3', 'Drying', 'Kg', step('DRYING'), 1, 0, ''), ('o4', 'Blending', 'Kg', step('BLENDING'), 1, 0, ''), ('o5', 'Compression', 'Lakh Tab', step('COMPRESSION'), LAKH, 2, ''), ('o6', 'Coating', 'Lakh Tab', step('COATING'), LAKH, 2, ''), ('o7', 'Packing', 'Lakh Tab', step('PACKAGING'), LAKH, 2, '')]),
  ('Batches', [
   ('bst', 'Batches Started', 'Nos', per('actual_start', 'COUNT(*)', 'production_orders'), 1, 0, ''), ('bpk', 'Batches Packed', 'Nos', per('p.finished_at', 'COUNT(*)', 'packaging_operations p', last_pack()), 1, 0, ''), ('wip', 'WIP Batches (Closing)', 'Nos', balance('SELECT date(actual_start) d, 1 v FROM production_orders WHERE actual_start IS NOT NULL', 'SELECT date(actual_finish), -1 FROM production_orders WHERE actual_finish IS NOT NULL'), 1, 0, ''), ('rwk', 'Steps Reprocessed', 'Nos', per('started_at', 'COUNT(*)', 'batch_steps', 'is_rework=1'), 1, 0, 'f')]),
  ('Yield & Rejection', [
   ('yld', 'Batch Yield', '%', '={decided}/{could}*100', 1, 2, 's'), ('rj5', 'Compression Rejection', '%', '={x5}/({o5}+{x5})*100', 1, 2, 'h'), ('rj6', 'Coating Rejection', '%', '={x6}/({o6}+{x6})*100', 1, 2, 'h'), ('rj7', 'Packing Rejection', '%', '={x7}/({o7}+{x7})*100', 1, 2, 'h')])]),
 ('Quality', [
  ('Batch Disposition', [
   ('dec', 'Batches Reviewed by QA', 'Nos', '={rel}+{rej}', 1, 0, 'b'), ('rel', 'Batches Released', 'Nos', per('qa_decision_at', "SUM(batch_status='RELEASED')", 'batches'), 1, 0, ''), ('rej', 'Batches Rejected', 'Nos', per('qa_decision_at', "SUM(batch_status='REJECTED')", 'batches'), 1, 0, 'f'), ('rejp', 'Batch Rejection', '%', '={rej}/{dec}*100', 1, 2, 'h'), ('rft', 'Right First Time', '%', '={rftn}/{dec}*100', 1, 1, 's'),
   ('und', 'Batches Under Test (Closing)', 'Nos', balance(f'SELECT date(f) d, 1 v FROM {PACKED}', f'SELECT date(qa_decision_at), -1 FROM batches JOIN {PACKED} USING(batch_id) WHERE qa_decision_at IS NOT NULL'), 1, 0, ''), ('tat', 'Packing to QA Release', 'Days', '={qad}/{qab}', 1, 1, 'h')]),
  ('Quality Control', [
   ('qfp', 'Finished Product Lots Tested', 'Nos', per('decided_at', 'COUNT(*)', 'qc_inspections', "inspection_type='FINISHED PRODUCT'"), 1, 0, ''), ('qrm', 'Incoming Material Lots Tested', 'Nos', per('decided_at', 'COUNT(*)', 'qc_inspections', "inspection_type='INCOMING MATERIAL'"), 1, 0, ''), ('oos', 'OOS', 'Nos', per('decided_at', 'SUM(is_oos)', 'qc_inspections'), 1, 0, 'f')]),
  ('Quality Assurance', [
   *[(f'd{i}', f'Deviations - {n}', 'Nos', per('raised_at', 'COUNT(*)', 'deviations', f"severity='{n.upper()}'"), 1, 0, 'f' if i == 1 else '') for i, n in ((1, 'Critical'), (2, 'Major'), (3, 'Minor'))], ('dev', 'Total Deviations', 'Nos', plus('d1', 'd2', 'd3'), 1, 0, 'b'), ('dcl', 'Deviations Closed', 'Nos', per('closed_at', 'COUNT(*)', 'deviations'), 1, 0, ''),
   ('dop', 'Open Deviations (Closing)', 'Nos', balance('SELECT date(raised_at) d, 1 v FROM deviations', 'SELECT date(closed_at), -1 FROM deviations WHERE closed_at IS NOT NULL'), 1, 0, 'h'), ('cap', 'CAPA Raised', 'Nos', per('opened_date', 'COUNT(*)', 'capas'), 1, 0, ''), ('cop', 'Open CAPA (Closing)', 'Nos', balance('SELECT date(opened_date) d, 1 v FROM capas', 'SELECT date(completed_date), -1 FROM capas WHERE completed_date IS NOT NULL'), 1, 0, 'h'), ('env', 'Room Condition Excursions', 'Nos', per('reading_at', 'SUM(is_excursion)', 'environmental_monitoring'), 1, 0, 'h')])]),
 ('Engineering', [
  ('Overall Equipment Effectiveness', [(f'e{m}', n, '%', oee(m), 1, 1, 's') for m, n in MACHINE] + [('oep', 'Compression OEE', '%', oee('Press'), 1, 1, 'bs'), ('oek', 'Packing OEE', '%', oee('Packing'), 1, 1, 'bs')]),
  ('Machine Hours', [
   ('run', 'Running Hours', 'Hrs', per('finished_at', 'SUM(run_hours)', 'batch_steps', "step_status='COMPLETED'"), 1, 1, ''), ('chg', 'Changeover & Cleaning', 'Hrs', stops('SUM(duration_minutes)/60.0', 'CHANGEOVER AND CLEANING'), 1, 1, ''), ('sst', 'Short Stops', 'Hrs', stops('SUM(duration_minutes)/60.0', 'SHORT STOP'), 1, 1, '')]),
  ('Breakdown Hours', [(f'b{a}', a.capitalize(), 'Hrs', stops('SUM(duration_minutes)/60.0', 'BREAKDOWN', f"e.process_stage='{a}'"), 1, 1, '') for a in AREAS] + [('brh', 'Breakdown Hours - Process', 'Hrs', plus(*[f'b{a}' for a in AREAS]), 1, 1, 'bh'), ('but', 'Breakdown Hours - Utility', 'Hrs', stops('SUM(duration_minutes)/60.0', 'BREAKDOWN', "e.process_stage='UTILITY'"), 1, 1, ''),
   ('brk', 'Breakdowns - Process', 'Nos', stops('COUNT(*)', 'BREAKDOWN', f'e.process_stage IN {PROCESS}'), 1, 0, ''), ('mttr', 'MTTR', 'Hrs', '={brh}/{brk}', 1, 1, ''), ('mtbf', 'MTBF', 'Hrs', '={run}/{brk}', 1, 0, '')]),
  ('Preventive Maintenance', [('pmd', 'PM Due', 'Nos', per('planned_date', 'COUNT(*)', 'preventive_maintenance'), 1, 0, ''), ('pmt', 'PM Done on Time', 'Nos', per('planned_date', "SUM(compliance_status='ON TIME')", 'preventive_maintenance'), 1, 0, ''), ('pmc', 'PM Compliance', '%', '={pmt}/{pmd}*100', 1, 1, 's')])]),
 ('Utilities', [
  ('Power', [('grd', 'Grid Power', 'kWh', used('GRID ELECTRICITY'), 1, 0, ''), ('dgp', 'DG Power', 'kWh', used('GENERATOR ELECTRICITY'), 1, 0, ''), ('kwh', 'Total Power', 'kWh', plus('grd', 'dgp'), 1, 0, 'b'), ('kpt', 'Power per 1000 Tablets', 'kWh', '={kwh}/({packed}*100)', 1, 2, 'h')]),
  ('Fuel & Steam', [('gas', 'Natural Gas', 'SCM', used('NATURAL GAS'), 1, 0, ''), ('hsd', 'Diesel (HSD)', 'Ltr', used('DIESEL'), 1, 0, ''), ('stm', 'Steam', 'Kg', used('STEAM'), 1, 0, '')]),
  ('Water & Air', [('raw', 'Raw Water', 'KL', used('RAW WATER'), 1, 0, ''), ('pw', 'Purified Water', 'KL', used('PURIFIED WATER'), 1000, 1, ''), ('air', 'Compressed Air', 'Nm3', used('COMPRESSED AIR'), 1, 0, '')])]),
 ('Manpower', [
  ('Present', [(f'm{i}', n, 'Man-days', staff("SUM(attendance_status='PRESENT')", f"department='{n}'"), 1, 0, '') for i, n in enumerate(DEPT)] + [('pre', 'Total Present', 'Man-days', plus(*[f'm{i}' for i in range(len(DEPT))]), 1, 0, 'b')]),
  ('Attendance & Productivity', [('abs', 'Absent', 'Man-days', staff("SUM(attendance_status='ABSENT')"), 1, 0, ''), ('lev', 'Leave', 'Man-days', staff("SUM(attendance_status='LEAVE')"), 1, 0, ''), ('abp', 'Absenteeism', '%', '={abs}/({abs}+{pre})*100', 1, 2, 'h'), ('ot', 'Overtime', 'Hrs', staff('SUM(overtime_hours)'), 1, 1, ''), ('tpm', 'Tablets Packed per Man-day', "'000", '={packed}*100/{pre}', 1, 1, 's')])]),
 ('Procurement', [
  ('Purchase Orders', [('pon', 'PO Released', 'Nos', per('order_date', 'COUNT(*)', 'purchase_orders'), 1, 0, ''), ('pov', 'PO Value', 'INR Lakh', per('order_date', 'SUM(order_value_inr)', 'purchase_orders'), LAKH, 2, ''), ('opn', 'Open PO (Closing)', 'Nos', balance('SELECT date(order_date) d, 1 v FROM purchase_orders', 'SELECT date(received_date), -1 FROM purchase_orders WHERE received_date IS NOT NULL'), 1, 0, ''), ('opv', 'Open PO Value (Closing)', 'INR Lakh', balance('SELECT date(order_date) d, order_value_inr v FROM purchase_orders', 'SELECT date(received_date), -order_value_inr FROM purchase_orders WHERE received_date IS NOT NULL'), LAKH, 2, '')]),
  ('Goods Received (GRN)', [(f'g{k}', n, 'INR Lakh', got('SUM(received_qty*unit_price_inr)', f"material_type='{k}'"), LAKH, 2, '') for k, n in KIND] + [('grv', 'Total GRN Value', 'INR Lakh', plus(*[f'g{k}' for k, _ in KIND]), 1, 2, 'b')]),
  ('Vendor Performance', [('dlv', 'Deliveries', 'Nos', got('COUNT(*)'), 1, 0, ''), ('ont', 'On Time', 'Nos', got('SUM(days_late<=0)'), 1, 0, ''), ('otp', 'On-Time Delivery', '%', '={ont}/{dlv}*100', 1, 1, 's'), ('ret', 'Lots Returned to Vendor', 'Nos', got("SUM(order_status='RETURNED TO SUPPLIER')"), 1, 0, 'f'), ('ppv', 'Price over Standard', '%', '=({grv}/{std}-1)*100', 1, 1, 'h')]),
  ('Vendor Payments', [('inv', 'Invoices Booked', 'INR Lakh', per('invoice_date', 'SUM(invoice_amount_inr)', 'purchase_orders'), LAKH, 2, ''), ('paid', 'Payments Made', 'INR Lakh', per('payment_date', 'SUM(invoice_amount_inr)', 'purchase_orders'), LAKH, 2, ''), ('due', 'Payables (Closing)', 'INR Lakh', balance('SELECT date(invoice_date) d, invoice_amount_inr v FROM purchase_orders WHERE invoice_date IS NOT NULL', 'SELECT date(payment_date), -invoice_amount_inr FROM purchase_orders WHERE payment_date IS NOT NULL'), LAKH, 2, 'b')])]),
 ('Stock', [
  ('Material Stock (Closing)', [(f's{k}', n, 'INR Lakh', stock(f"material_type='{k}'"), LAKH, 2, '') for k, n in KIND] + [('srm', 'Total Material Stock', 'INR Lakh', plus(*[f's{k}' for k, _ in KIND]), 1, 2, 'b')]),
  ('Finished Goods Stock (Closing)', [(f'q{p}', n, 'Lakh Tab', stock(f"product_id='{p}'", 'quantity'), 1000, 2, '') for p, n in PRODUCT] + [('sfq', 'Total Finished Goods Stock', 'Lakh Tab', plus(*[f'q{p}' for p, _ in PRODUCT]), 1, 2, 'b'), ('sfg', 'Finished Goods Value', 'INR Lakh', stock('product_id IS NOT NULL'), LAKH, 2, 'b')]),
  ('Movement', [('iss', 'Material Issued to Batches', 'INR Lakh', per('posted_at', '-SUM(value_inr)', 'inventory_movements', "movement_type='261 ISSUE TO BATCH'"), LAKH, 2, ''), ('scr', 'Goods Scrapped', 'INR Lakh', per('posted_at', '-SUM(value_inr)', 'inventory_movements', "movement_type='551 SCRAP'"), LAKH, 2, 'h')])]),
 ('Sales', [
  ('Quantity Sold', [(f't{p}', n, 'Lakh Tab', sold('SUM(tablets)', f"product_id='{p}'"), LAKH, 2, '') for p, n in PRODUCT] + [('tab', 'Total Quantity', 'Lakh Tab', plus(*[f't{p}' for p, _ in PRODUCT]), 1, 2, 'b')]),
  ('Product-wise Revenue', [(f'r{p}', n, 'INR Lakh', sold('SUM(revenue_inr)', f"product_id='{p}'"), LAKH, 2, '') for p, n in PRODUCT] + [('rev', 'Total Revenue', 'INR Lakh', plus(*[f'r{p}' for p, _ in PRODUCT]), 1, 2, 'b'), ('prc', 'Revenue per 1000 Tablets', 'INR', '={rev}/{tab}*1000', 1, 0, '')]),
  ('Customer-wise Revenue', [(f'c{k}', n, 'INR Lakh', sold('SUM(revenue_inr)', f"customer_id='{k}'"), LAKH, 2, '') for k, n in CUSTOMER]),
  ('Market', [('dom', 'Domestic', 'INR Lakh', plus(*[f'c{k}' for k, _ in CUSTOMER[:5]]), 1, 2, ''), ('exp', 'Export', 'INR Lakh', plus(*[f'c{k}' for k, _ in CUSTOMER[5:]]), 1, 2, ''), ('exs', 'Export Share', '%', '={exp}/({dom}+{exp})*100', 1, 1, '')])]),
 (CASH, [
  ('Order Book', [('jon', 'Orders Received', 'Nos', per('order_date', 'COUNT(*)', 'sales_orders'), 1, 0, ''), ('jov', 'Order Value', 'INR Lakh', per('order_date', 'SUM(order_value_inr)', 'sales_orders'), LAKH, 2, 'b'), ('jcn', 'Orders Cancelled', 'Nos', per('cancelled_on', 'COUNT(*)', 'sales_orders'), 1, 0, 'f'),
   ('jop', 'Open Orders (Closing)', 'Nos', balance('SELECT date(order_date) d, 1 v FROM sales_orders', 'SELECT date(COALESCE(delivered_on,cancelled_on)), -1 FROM sales_orders WHERE COALESCE(delivered_on,cancelled_on) IS NOT NULL'), 1, 0, ''), ('job', 'Open Order Value (Closing)', 'INR Lakh', balance('SELECT date(order_date) d, order_value_inr v FROM sales_orders', 'SELECT date(COALESCE(delivered_on,cancelled_on)), -order_value_inr FROM sales_orders WHERE COALESCE(delivered_on,cancelled_on) IS NOT NULL'), LAKH, 2, ''),
   ('jot', 'Delivered by the Asked Day', '%', '={jdt}/{jdn}*100', 1, 1, 's')]),
  ('Enquiries', [('jen', 'Enquiries Received', 'Nos', per('received_on', 'COUNT(*)', 'sales_enquiries'), 1, 0, ''), ('jew', 'Won', 'Nos', per('closed_on', "SUM(outcome='WON')", 'sales_enquiries'), 1, 0, ''), ('jel', 'Lost', 'Nos', per('closed_on', "SUM(outcome='LOST')", 'sales_enquiries'), 1, 0, ''), ('jep', 'Of which Lost on Price', 'Nos', per('closed_on', "SUM(lost_reason='PRICE')", 'sales_enquiries'), 1, 0, 'h'), ('jer', 'Win Rate', '%', '={jew}/({jew}+{jel})*100', 1, 1, 's')]),
  ('Billing', [('jin', 'Invoices Raised', 'Nos', per('invoice_date', 'COUNT(*)', 'customer_invoices'), 1, 0, ''), ('jnt', 'Billed before GST', 'INR Lakh', per('invoice_date', 'SUM(net_inr)', 'customer_invoices'), LAKH, 2, ''), ('jgs', 'GST', 'INR Lakh', per('invoice_date', 'SUM(gst_inr)', 'customer_invoices'), LAKH, 2, ''), ('jgr', 'Total Billed', 'INR Lakh', plus('jnt', 'jgs'), 1, 2, 'b'), ('jcr', 'Credit Notes for Returns', 'INR Lakh', per('returned_on', 'SUM(credit_gross_inr)', 'customer_returns'), LAKH, 2, 'h')]),
  ('Cash', [('jrc', 'Received from Customers', 'INR Lakh', per('received_on', 'SUM(amount_inr)', 'customer_receipts'), LAKH, 2, ''), ('jps', 'Paid to Suppliers', 'INR Lakh', per('paid_on', 'SUM(amount_inr)', 'supplier_payments'), LAKH, 2, ''), ('jnc', 'Received less Paid', 'INR Lakh', '={jrc}-{jps}', 1, 2, 'bn'), ('jdp', 'Average Days to Pay', 'Days', '={jpd}/{jpn}', 1, 1, 'h')]),
  ('Owed by Customers (Closing)', [(f'jo{i}', n, 'INR Lakh', owed(f"segment='{k}'"), LAKH, 2, '') for i, (k, n) in enumerate(SEGMENT)] + [('jar', 'Total Owed', 'INR Lakh', plus(*[f'jo{i}' for i in range(len(SEGMENT))]), 1, 2, 'b')]),
  ('Overdue (Closing)', [('jl1', '1 to 30 Days Late', 'INR Lakh', late(1, 30), LAKH, 2, ''), ('jl2', '31 to 60 Days Late', 'INR Lakh', late(31, 60), LAKH, 2, 'h'), ('jl3', 'Over 60 Days Late', 'INR Lakh', late(61), LAKH, 2, 'f'), ('jod', 'Total Overdue', 'INR Lakh', plus('jl1', 'jl2', 'jl3'), 1, 2, 'bh'), ('jos', 'Overdue Share', '%', '={jod}/{jar}*100', 1, 1, 'h')]),
  ('Marketing', [('jms', 'Marketing Spend', 'INR Lakh', per('spent_on', 'SUM(amount_inr)', 'marketing_spend'), LAKH, 2, ''), ('jmr', 'Spend to Revenue', '%', '={jms}/{rev}*100', 1, 2, ''), ('jme', 'Enquiries from Campaigns', 'Nos', per('received_on', 'SUM(campaign_id IS NOT NULL)', 'sales_enquiries'), 1, 0, ''), ('jmw', 'Orders Won from Campaigns', 'INR Lakh', per('e.closed_on', 'SUM(o.order_value_inr)', 'sales_enquiries e JOIN sales_orders o USING(sales_order_id)', "e.outcome='WON' AND e.campaign_id IS NOT NULL"), LAKH, 2, 'b')])]),
 (SAFE, [
  ('Injuries', [('Yfa', 'First Aid Injuries', 'Nos', hurt('FIRST AID'), 1, 0, ''), ('Ymt', 'Medical Treatment Injuries', 'Nos', hurt('MEDICAL TREATMENT'), 1, 0, 'f'), ('Ylt', 'Lost Time Injuries', 'Nos', hurt('LOST TIME'), 1, 0, 'f'), ('Yin', 'Total Injuries', 'Nos', plus('Yfa', 'Ymt', 'Ylt'), 1, 0, 'b'), ('Yld', 'Days Lost', 'Days', per('happened_at', 'SUM(lost_days)', 'safety_incidents'), 1, 0, 'f'),
   ('Yds', 'Days since the Last Lost Time Injury', 'Days', 'since:Ylt', 1, 0, ''), ('Yfr', 'LTIFR, Last 12 Months', 'per mn hrs', 'roll:Ylt/Yhr', 1, 2, 'h'), ('Yhr', 'Hours Worked', 'Hrs', staff('SUM(COALESCE(regular_hours,0)+COALESCE(overtime_hours,0))'), 1, 0, '')]),
  ('Reported before Someone Is Hurt', [('Ynm', 'Near Misses', 'Nos', seen('NEAR MISS'), 1, 0, ''), ('Yuc', 'Unsafe Conditions', 'Nos', seen('UNSAFE CONDITION'), 1, 0, ''), ('Ysp', 'Spills', 'Nos', seen('SPILL'), 1, 0, 'h'), ('Yfi', 'Fires', 'Nos', seen('FIRE'), 1, 0, 'f')]),
  ('Safety Actions', [('Yao', 'Actions Opened', 'Nos', per('opened_on', 'COUNT(*)', 'safety_actions'), 1, 0, ''), ('Yac', 'Actions Done', 'Nos', per('completed_on', 'COUNT(*)', 'safety_actions'), 1, 0, ''), ('Yop', 'Open Actions (Closing)', 'Nos', balance('SELECT date(opened_on) d, 1 v FROM safety_actions', 'SELECT date(completed_on), -1 FROM safety_actions WHERE completed_on IS NOT NULL'), 1, 0, 'h'), ('Yod', 'Overdue Actions (Closing)', 'Nos', after_due('safety_actions', 'due_date', 'completed_on'), 1, 0, 'f')]),
  ('Controls', [('Ypt', 'Work Permits Issued', 'Nos', per('issued_at', 'COUNT(*)', 'work_permits'), 1, 0, ''), ('Ypl', 'Permits Closed Late', 'Nos', per('closed_at', 'SUM(closed_at>valid_until)', 'work_permits'), 1, 0, 'f'), ('Ypi', 'Permits without Isolation Check', 'Nos', per('issued_at', 'SUM(isolation_checked=0)', 'work_permits'), 1, 0, 'f'), ('Yrs', 'Safety Round Score', '%', '={Yrg}/{Yrc}*100', 1, 1, 's'), ('Yth', 'Safety Training', 'Man-hours', per('held_on', 'SUM(attended*hours_each)', 'safety_training'), 1, 0, ''), ('Yta', 'Training Attendance', '%', '={Ytg}/{Yti}*100', 1, 1, 's'), ('Yxl', 'Dust and Noise Tests above Limit', 'Nos', per('measured_on', 'SUM(within_limit=0)', 'workplace_monitoring'), 1, 0, 'f')])]),
 (GREEN, [
  ('Carbon', [('Yg1', 'Fuel Burnt Here (Scope 1)', 'tCO2e', carbon('scope=1'), 1, 2, ''), ('Yg2', 'Bought Electricity (Scope 2)', 'tCO2e', carbon('scope=2'), 1, 2, ''), ('Ygt', 'Total Carbon', 'tCO2e', plus('Yg1', 'Yg2'), 1, 2, 'b'), ('Ygp', 'Carbon per 1000 Tablets', 'kg CO2e', '={Ygt}/{packed}*10', 1, 2, 'h')]),
  ('Water', [('Ywi', 'Water Taken In', 'KL', per('effluent_date', 'SUM(raw_water_kl)', 'effluent_daily'), 1, 1, ''), ('Ywr', 'Water Reused', 'KL', per('effluent_date', 'SUM(reused_kl)', 'effluent_daily'), 1, 1, ''), ('Ywd', 'Water Discharged', 'KL', per('effluent_date', 'SUM(discharged_kl)', 'effluent_daily'), 1, 1, ''), ('Ywp', 'Water Reused', '%', '={Ywr}/{Ywi}*100', 1, 1, 's'), ('Ywt', 'Water per 1000 Tablets', 'Ltr', '={Ywi}/{packed}*10', 1, 1, 'h'), ('Yex', 'Days Effluent out of Limit', 'Days', per('effluent_date', 'SUM(within_limits=0)', 'effluent_daily'), 1, 0, 'f')]),
  ('Waste', [('Ywh', 'Hazardous Waste', 'Kg', waste(HAZ), 1, 0, ''), ('Ywn', 'Other Waste', 'Kg', waste("hazard_class<>'HAZARDOUS'"), 1, 0, ''), ('Ywa', 'Total Waste', 'Kg', plus('Ywh', 'Ywn'), 1, 0, 'b'), ('Yrp', 'Waste Recycled', '%', '={Yrk}/{Ygo}*100', 1, 1, 's'), ('Yst', 'Hazardous Waste in Store (Closing)', 'Kg', balance(f'SELECT date(generated_on) d, quantity_kg v FROM waste_records WHERE {HAZ}', f'SELECT date(disposed_on), -quantity_kg FROM waste_records WHERE {HAZ} AND disposed_on IS NOT NULL'), 1, 0, 'h'),
   ('Yso', 'Of which over 90 Days (Closing)', 'Kg', balance(f'SELECT {OLD} d, quantity_kg v FROM waste_records WHERE {HAZ} AND (disposed_on IS NULL OR date(disposed_on)>={OLD})', f'SELECT date(disposed_on), -quantity_kg FROM waste_records WHERE {HAZ} AND date(disposed_on)>={OLD}'), 1, 0, 'f')]),
  ('Compliance Calendar', [('Yct', 'Tasks Done', 'Nos', per('done_on', 'COUNT(*)', 'compliance_tasks'), 1, 0, ''), ('Yco', 'Open Tasks (Closing)', 'Nos', balance('SELECT date(opened_on) d, 1 v FROM compliance_tasks', 'SELECT date(done_on), -1 FROM compliance_tasks WHERE done_on IS NOT NULL'), 1, 0, ''), ('Ycl', 'Overdue Tasks (Closing)', 'Nos', after_due('compliance_tasks', 'due_date', 'done_on'), 1, 0, 'f')])]),
 ('Finance', [
  ('Revenue', [('frv', 'Revenue', 'INR Lakh', '={rev}', 1, 2, 'b')]),
  ('Variable Cost', [
   ('rm', 'Raw Material', 'INR Lakh', per('issued_at', 'SUM(cost_inr)', 'material_consumption JOIN materials USING(material_id)', "material_type<>'PACKAGING'"), LAKH, 2, ''), ('pm', 'Packing Material', 'INR Lakh', per('issued_at', 'SUM(cost_inr)', 'material_consumption JOIN materials USING(material_id)', "material_type='PACKAGING'"), LAKH, 2, ''), ('pow', 'Electricity', 'INR Lakh', used('GRID ELECTRICITY', 'cost_inr'), LAKH, 2, ''), ('ful', 'Fuel & Water', 'INR Lakh', per('usage_date', 'SUM(cost_inr)', 'utility_consumption', "utility_type<>'GRID ELECTRICITY'"), LAKH, 2, ''), ('mnt', 'Maintenance', 'INR Lakh', per('finished_at', 'SUM(total_cost_inr)', 'maintenance_orders'), LAKH, 2, ''), ('var', 'Total Variable Cost', 'INR Lakh', plus(*DAILYCOST), 1, 2, 'b'),
   ('mrg', 'Revenue less Variable Cost', 'INR Lakh', '={frv}-{var}', 1, 2, 'n'), ('mcp', 'Material Cost to Revenue', '%', '=({rm}+{pm})/{frv}*100', 1, 1, ''), ('vpt', 'Variable Cost per 1000 Tablets', 'INR', '={var}/{packed}*1000', 1, 0, '')]),
  ('Fixed Cost', [(k, n, 'INR Lakh', f'={{k{k}}}{DONE}', 1, 2, '', 'M') for k, n, _ in COSTS if k in FIXED] + [('fix', 'Total Fixed Cost', 'INR Lakh', plus(*FIXED), 1, 2, 'b', 'M')]),
  ('Total Cost against Budget', [
   ('tot', 'Total Cost', 'INR Lakh', '=(' + '+'.join('{k%s}' % k for k, *_ in COSTS) + ')' + DONE, 1, 2, 'b', 'M'), ('bud', 'Budget', 'INR Lakh', '=(' + '+'.join('{z%s}' % k for k, *_ in COSTS) + ')' + DONE, 1, 2, '', 'M'), ('bvr', 'Over / (Under) Budget', 'INR Lakh', '={tot}-{bud}', 1, 2, 'v', 'M'), ('bvp', 'Over / (Under) Budget', '%', '={bvr}/{bud}*100', 1, 1, 'v', 'M'), ('cpt', 'Total Cost per 1000 Tablets', 'INR', '={tot}/{kpk}*1000', 1, 0, '', 'M'), ('net', 'Revenue less Total Cost', 'INR Lakh', '={krv}-{tot}', 1, 2, 'bn', 'M')]),
  ('Over / (Under) Budget by Cost Head', [(f'w{k}', n, 'INR Lakh', '=({k%s}-{z%s})%s' % (k, k, DONE), 1, 2, 'v', 'M') for k, n, _ in COSTS])])]
SUMMARY = [('Operations', ['plan', 'packed', 'ach', 'bpk', 'wip', 'yld']), ('Quality', ['rel', 'rej', 'rejp', 'rft', 'und', 'oos', 'dev', 'dop']), ('Engineering', ['oep', 'oek', 'brh', 'pmc']), ('Utilities', ['kwh', 'kpt']), ('Manpower', ['pre', 'abp', 'ot']), ('Procurement', ['pov', 'grv', 'otp', 'due']), ('Stock', ['srm', 'sfq', 'sfg']), ('Sales', ['tab', 'rev']), (CASH, ['jov', 'job', 'jer', 'jrc', 'jar', 'jod', 'jos']), (SAFE, ['Yin', 'Ylt', 'Yds', 'Ynm', 'Yod']), (GREEN, ['Ygt', 'Ygp', 'Ywp', 'Ywa', 'Yso', 'Ycl']), ('Finance', ['var', 'mrg', 'tot', 'bud', 'bvp', 'net'])]
ITEM = {x[0]: x for _, sec in S for _, lines in sec for x in lines}; HOME_OF = {x[0]: sh for sh, sec in S for _, lines in sec for x in lines}
def month_end(d): return d.replace(day=calendar.monthrange(d.year, d.month)[1])
def back(d, n):
    """The same day some months earlier. The last day of a month stays the last day."""
    i = d.year * 12 + d.month - 1 - n; q = dt.date(i // 12, i % 12 + 1, 1); e = month_end(q); return e if d == month_end(d) else q.replace(day=min(d.day, e.day))
def fy_start(d): return dt.date(d.year - (d.month < 4), 4, 1)
def day(v): return dt.date.fromisoformat(str(v)[:10]) if v else None
def excel(d): return dt.datetime(d.year, d.month, d.day)
def quoted(sheet): return sheet if sheet.isalnum() else f"'{sheet}'"
def approved_plan(home):
    """The approved Annual Operating Plan, by month. Empty as long as nobody approved one."""
    out = {}
    for p in sorted((Path(home) / '7_mis').glob('aop_2*.json')):
        try: j = json.loads(p.read_text(encoding='utf-8'))
        except (OSError, ValueError): continue
        if j.get('status') == 'Approved': out.update({day(m + '-01'): x for m, x in j['months'].items()})
    return out
def serial(d): return (d - dt.date(1899, 12, 30)).days
def number(dec): x = '#,##0' + ('.' + '0' * dec if dec else ''); return f'{x};-{x};"-"'
NAVY, BLUE, PALE, SOFT, EDGE = '#1F3864', '#2F5597', '#D9E2F3', '#F2F6FC', '#BFC9D9'

class Mis:
    FILES = {'D': 'Daily_MIS.xlsx', 'M': 'Monthly_MIS.xlsx'}
    def __init__(s, home=HOME, now=None): s.home = Path(home); s.fixed = now; s.dir = s.home / '7_mis'
    def now(s): return s.fixed or dt.datetime.now()
    def q(s, sql, *a): return s.db.execute(sql, a).fetchall()

    # ------------------------------------------------------------ read: one list per figure, one number per day
    def read(s):
        p = s.home / '5_master' / 'master.db'
        if not p.exists(): raise RuntimeError('5_master/master.db is missing. Run code/load.py first')
        s.db = sqlite3.connect(f'file:{p}?mode=ro', uri=True); s.db.execute('BEGIN')
        s.asof = getattr(s, 'until', None) or day(s.q('SELECT MAX(data_day) FROM data_quality_daily')[0][0]) or day(s.q('SELECT MAX(dispatch_date) FROM dispatches')[0][0])
        s.n = (s.asof - FIRST).days + 1; s.days = [FIRST + dt.timedelta(i) for i in range(s.n)]; s.v = {}; s.balance = set()
        for k, x in ITEM.items():
            if x[3][0] != '=' and not x[3].startswith(('roll:', 'since:')): s.v[k] = s.series(x[3], x[4], k)
        for k, sql, by in (('x5', step('COMPRESSION', 'rejected_tablets'), LAKH), ('x6', step('COATING', 'rejected_tablets'), LAKH), ('x7', step('PACKAGING', 'rejected_tablets'), LAKH), ('decided', per('qa_decision_at', 'SUM(packed_tablets)', 'batches'), LAKH), ('could', per('qa_decision_at', 'SUM(theoretical_tablets)', 'batches', 'packed_tablets IS NOT NULL'), LAKH),
                           ('rftn', per('qa_decision_at', "SUM(batch_status='RELEASED' AND rework_count=0)", 'batches'), 1), ('qad', per('qa_decision_at', 'SUM(julianday(qa_decision_at)-julianday(f))', f'batches JOIN {PACKED} USING(batch_id)'), 1), ('qab', per('qa_decision_at', 'COUNT(*)', f'batches JOIN {PACKED} USING(batch_id)'), 1), ('std', got('SUM(received_qty*base_price_inr)'), LAKH),
                           ('jdt', per('delivered_on', 'SUM(date(delivered_on)<=date(requested_date))', 'sales_orders'), 1), ('jdn', per('delivered_on', 'COUNT(*)', 'sales_orders'), 1), ('jpd', per('paid_on', 'SUM(julianday(date(paid_on))-julianday(date(invoice_date)))', 'customer_invoices'), 1), ('jpn', per('paid_on', 'COUNT(*)', 'customer_invoices'), 1),
                           ('Yrg', per('inspected_on', 'SUM(points_ok)', 'safety_inspections'), 1), ('Yrc', per('inspected_on', 'SUM(points_checked)', 'safety_inspections'), 1), ('Ytg', per('held_on', 'SUM(attended)', 'safety_training'), 1), ('Yti', per('held_on', 'SUM(invited)', 'safety_training'), 1), ('Yrk', waste("disposal_route='RECYCLING'", 'disposed_on'), 1), ('Ygo', waste('1=1', 'disposed_on'), 1)): s.v[k] = s.series(sql, by, k)
        s.running()
        s.machine_parts(); s.month_end_file(); off = {day(d) for d, in s.q("SELECT calendar_date FROM calendar WHERE day_type<>'WORKING'")}; s.off = [int(d in off or d.weekday() == 6) for d in s.days]
        s.load = s.q("SELECT load_id FROM _load_log WHERE result<>'FAILED' ORDER BY load_id DESC LIMIT 1")[0][0]
    def running(s):
        """Two safety figures that look back: injuries for each million hours over the last 12 months, and days since the last one. Each day holds its own value."""
        for k, x in ITEM.items():
            kind, _, what = x[3].partition(':')
            if kind == 'roll': a, b = (s.v[z] for z in what.split('/')); s.v[k] = [round(1e6 * math.fsum(a[max(0, i - 364):i + 1]) / h, 6) if (h := math.fsum(b[max(0, i - 364):i + 1])) else 0.0 for i in range(s.n)]; s.balance.add(k)
            if kind == 'since':
                n, out = 0, []
                for v in s.v[what]: n = 0 if v else n + 1; out.append(float(n))
                s.v[k] = out; s.balance.add(k)
    def series(s, sql, by, k):
        close = sql.startswith('close:'); x = [0.0] * s.n
        try: rows = s.q(sql[6:] if close else sql)
        except sqlite3.OperationalError as e:
            if k[0] not in 'jY' or 'no such table' not in str(e): raise                                       # a plant without the sales, cash or safety files still gets its MIS
            rows = []
        for d, v in rows:
            i = (day(d) - FIRST).days if d else s.n
            if i < s.n and (i >= 0 or close): x[max(i, 0)] += float(v or 0)
        if close:
            t = 0.0; s.balance.add(k)
            for i in range(s.n): t += x[i]; x[i] = t
        return [round(v / by, 6) + 0.0 for v in x]
    def machine_parts(s):
        """Parts of OEE for each press and packing line, on worked time: running, speed and good tablets. The same meaning as in ml/explore.py."""
        rate = dict(s.q("SELECT equipment_id, rated_capacity FROM equipment WHERE equipment_class='TABLET PRESS'")); O = {f'{m} {p}': [0.0] * s.n for m in [m for m, _ in MACHINE] + ['Press', 'Packing'] for p in PART}; group = lambda e: 'Press' if e.startswith('TCP') else 'Packing'
        def add(e, d, part, v):
            i = (day(d) - FIRST).days
            if 0 <= i < s.n:
                for m in (e, group(e)): O[f'{m} {part}'][i] += v or 0
        for e, a, f, run, good, bad, speed, std in s.q("""SELECT b.equipment_id, b.started_at, b.finished_at, b.run_hours, b.output_qty, b.rejected_tablets, p.standard_speed_k_tab_h, r.std_press_rate_k_tab_h FROM batch_steps b LEFT JOIN packaging_operations p USING(batch_step_id)
              JOIN batches q ON q.batch_id=b.batch_id JOIN products r ON r.product_id=q.product_id WHERE b.step_status='COMPLETED' AND b.process_stage IN ('COMPRESSION','PACKAGING')"""):
            made = (good or 0) + (bad or 0); best = (std * rate[e] / 190 if e in rate else speed or 0) * 1000 * (run or 0)
            for part, v in (('worked', (dt.datetime.fromisoformat(f) - dt.datetime.fromisoformat(a)).total_seconds() / 3600), ('run', run), ('made', made / LAKH), ('possible', best / LAKH), ('good', (good or 0) / LAKH)): add(e, f, part, v)
        for e, d, h in s.q("SELECT equipment_id, date(started_at), SUM(duration_minutes)/60.0 FROM equipment_downtime JOIN equipment USING(equipment_id) WHERE downtime_category='CHANGEOVER AND CLEANING' AND process_stage IN ('COMPRESSION','PACKAGING') GROUP BY 1, 2"): add(e, d, 'worked', h)
        s.v.update({k: [round(v, 6) for v in x] for k, x in O.items()})
    def month_end_file(s):
        """Costs and budgets that come once a month sit on the last day of their month, together with that month's variable cost, revenue and output (lines starting with k).
        So a part of a month never counts: budget is only ever compared with complete months."""
        rows = {(e, day(m)): (float(b), float(a)) for m, e, b, a in s.q('SELECT month_start, cost_element, budget_inr, actual_inr FROM monthly_costs') if month_end(day(m)) <= s.asof}; new = lambda: [0.0] * s.n; at = lambda m: (month_end(m) - FIRST).days; full = sorted(m for m in {m for _, m in rows} if all((e, m) in rows for *_, e in COSTS))      # a month counts as closed only when every cost head is in
        for k in ['me', 'krv', 'kpk'] + [x + k for k, *_ in COSTS for x in 'zk']: s.v[k] = new()
        for m in full:
            i, j = (m - FIRST).days, at(m); s.v['me'][j] = 1.0
            for k, ids in (('krv', [f'r{p}' for p, _ in PRODUCT]), ('kpk', [p for p, _ in PRODUCT])): s.v[k][j] = round(math.fsum(math.fsum(s.v[q][i:j + 1]) for q in ids), 6)
            for k, _, e in COSTS: b, a = rows.get((e, m), (0.0, 0.0)); s.v['z' + k][j] = round(b / LAKH, 6); s.v['k' + k][j] = round(a / LAKH if k in FIXED else math.fsum(s.v[k][i:j + 1]), 6)

    # ------------------------------------------------------------ one figure for any days, worked out by Python; the sheet holds a formula next to it
    def value(s, k, a, b):
        if a is None or b is None or b < FIRST: return ''
        if k in s.v: i, j = max(0, (a - FIRST).days), min(s.n, (b - FIRST).days + 1); return s.v[k][j - 1] if k in s.balance else math.fsum(s.v[k][i:j])
        try: return eval(re.sub(r'\{([^}]+)\}', lambda m: f'({s.value(m[1], a, b)!r})', ITEM[k][3][1:]), {'__builtins__': {}, 'MIN': min})
        except (ZeroDivisionError, TypeError): return ''
    def total(s, k, lo, hi):
        """Formula over the Data sheet for one figure between two dates."""
        if k in s.v: c = L(s.dc[k]); R = lambda q: f'Data!${q}$3:${q}${s.n + 2}'; return f'INDEX({R(c)},{hi}-DATE({FIRST.year},{FIRST.month},{FIRST.day})+1)' if k in s.balance else f'SUMIFS({R(c)},{R("A")},">="&{lo},{R("A")},"<="&{hi})'
        return '(' + re.sub(r'\{([^}]+)\}', lambda m: s.total(m[1], lo, hi), ITEM[k][3][1:]) + ')'

    # ------------------------------------------------------------ the columns of each file: heading, second heading, from, to (as Excel formulas and as dates)
    def periods(s, kind):
        a = s.asof; D, out = '$G$1', []; ed = lambda x, n: f'IF({x}=EOMONTH({x},0),EOMONTH({x},-{n}),EDATE({x},-{n}))'; fy = f'DATE(YEAR({D})-(MONTH({D})<4),4,1)'
        if kind == 'D':
            y = fy_start(a); lm = back(a, 1); out = [('FTD', f'={D}', a, D, D, a, a), ('MTD', f'={D}', a, f'EOMONTH({D},-1)+1', D, a.replace(day=1), a), ('LMTD', f'={ed(D, 1)}', lm, f'EOMONTH({D},-2)+1', ed(D, 1), lm.replace(day=1), lm), ('YTD', f'={D}', a, fy, D, y, a)]
            for i in range(31):
                d = a.replace(day=i + 1) if i < month_end(a).day else None; c = L(7 + i); live = d if d and d <= a else None; out.append((f'=IF(DAY(EOMONTH({D},0))>={i + 1},EOMONTH({D},-1)+{i + 1},"")', f'=IF({c}$3="","",TEXT({c}$3,"ddd"))', d, f'IF({c}$3>{D},"",{c}$3)', f'IF({c}$3>{D},"",{c}$3)', live, live))
        else:
            m = a.replace(day=1); y = fy_start(a); E = f'MIN(EOMONTH({D},0),MAX(Data!$A$3:$A${s.n + 2}))'; ly = back(a, 12)
            out = [('Month', f'={D}', m, D, E, m, a), ('Month LY', f'=EDATE({D},-12)', back(m, 12), f'EDATE({D},-12)', ed(E, 12), back(m, 12), ly), ('YTD', f'={D}', m, fy, E, y, a), ('YTD LY', f'=EDATE({D},-12)', back(m, 12), f'EDATE({fy},-12)', ed(E, 12), back(y, 12), ly)]
            for i in range(12):
                d = back(y, -i); c = L(7 + i); live = d if d <= a else None; out.append((f'=EDATE({fy},{i})', None, d, f'IF({c}$3>{D},"",{c}$3)', f'IF({c}$3>{D},"",MIN(EOMONTH({c}$3,0),MAX(Data!$A$3:$A${s.n + 2})))', live, min(month_end(d), a) if live else None))
        return out

    # ------------------------------------------------------------ write
    def F(s, **k):
        key = tuple(sorted(k.items()))
        if key not in s.f: s.f[key] = s.wb.add_format({**dict(font_name='Calibri', font_size=10, valign='vcenter', border=1, border_color=EDGE), **k})
        return s.f[key]
    def build(s, kind, path):
        s.kind = kind; s.wb = wb = xlsxwriter.Workbook(str(path)); wb.set_properties(dict(title=('Daily' if kind == 'D' else 'Monthly') + ' MIS', subject='Synthetic data, plant PH01')); s.f = {}; s.P = s.periods(kind); s.last = 6 + (31 if kind == 'D' else 12); s.row = {}; s.sheets = {}
        for sh in ['Summary'] + [x[0] for x in S]: s.sheets[sh] = wb.add_worksheet(sh)
        s.dc = {k: i + 2 for i, k in enumerate(s.v)}; d = wb.add_worksheet('Data'); d.hide()
        for sh, sec in S: s.department(s.sheets[sh], sh, [(t, [x for x in lines if kind in (x[7] if len(x) > 7 else 'DM')]) for t, lines in sec])
        s.summary(s.sheets['Summary']); s.data(d); s.sheets['Summary'].activate(); wb.close()
    def head(s, w, sh):
        """Title and date, then two heading rows with the dates across. Rows 5 to 7 hold from, to and holiday for each column; they are hidden."""
        daily = s.kind == 'D'; a = s.asof if daily else s.asof.replace(day=1); band = dict(border=0, bg_color=NAVY, font_color='#FFFFFF', bold=True); w.hide_gridlines(2); w.set_zoom(90); w.set_column(0, 0, 5); w.set_column(1, 1, 31); w.set_column(2, 2, 9.5); w.set_column(3, 6, 10.5); w.set_column(7, s.last, 8.3 if daily else 9.5)
        for r, h in ((0, 28), (1, 22), (2, 19), (3, 16)): w.set_row(r, h)
        for r in (0, 1):
            for c in range(s.last + 1): w.write_blank(r, c, None, s.F(**{**band, 'bg_color': (NAVY, BLUE)[r]}))
        w.write(0, 0, 'PLANT MIS', s.F(**band, font_size=18, indent=1)); w.write(1, 0, ('DAILY MIS' if daily else 'MONTHLY MIS') + ' - ' + sh.upper(), s.F(**{**band, 'bg_color': BLUE}, font_size=12, indent=1)); w.write(0, 5, 'Date' if daily else 'Month', s.F(**band, align='right', font_size=11, indent=1)); nf = 'dd-mmm-yyyy' if daily else 'mmm-yyyy'
        if sh == 'Summary':
            w.write_datetime(0, 6, excel(a), s.F(bold=True, bg_color='#FFF2CC', align='center', num_format=nf, font_size=11))
            w.data_validation(0, 6, 0, 6, dict(validate='date', criteria='between', minimum=FIRST, maximum=a, error_title='Date', error_message=f'{FIRST:%d-%b-%Y} to {a:%d-%b-%Y}') if daily else dict(validate='list', source=f'=Data!${L(len(s.v) + 3)}$3:${L(len(s.v) + 3)}${2 + len(s.months())}'))
        else: w.write_formula(0, 6, '=Summary!$G$1', s.F(**band, align='center', num_format=nf, font_size=11), serial(a))
        H = dict(bold=True, bg_color=PALE, font_color=NAVY, align='center'); [w.merge_range(2, c, 3, c, t, s.F(**H)) for c, t in enumerate(('S.No', 'Particulars', 'UOM'))]
        for i, (h1, h2, d, lo, hi, x, y) in enumerate(s.P):
            c = 3 + i; q = L(c); key = i < 4; f1 = s.F(**{**H, 'bg_color': '#BDD0EE' if key else PALE}, num_format='dd-mmm' if daily else 'mmm-yy'); f2 = s.F(**{**H, 'bg_color': '#BDD0EE' if key else PALE, 'bold': False}, font_size=8, num_format='dd-mmm-yy' if daily else 'mmm-yy')
            if key: w.write(2, c, h1, f1); w.write_formula(3, c, h2, f2, serial(d))
            else:
                w.write_formula(2, c, h1, f1, '' if d is None else serial(d))
                if h2: w.write_formula(3, c, h2, f2, d.strftime('%a') if d else '')
                else: w.write_blank(3, c, None, f2)
            old = y is not None and y < FIRST; first = f'DATE({FIRST.year},{FIRST.month},{FIRST.day})'; cl = lambda z: f'=IFERROR(IF(({hi})<{first},"",{z}),"")'
            w.write_formula(4, c, cl(lo), None, '' if x is None or old else serial(x)); w.write_formula(5, c, cl(hi), None, '' if y is None or old else serial(y))
            isoff = daily and not key and d is not None and (d.weekday() == 6 or (d <= s.asof and s.off[(d - FIRST).days])); w.write_formula(6, c, f'=IF({q}$3="",0,IF(OR(WEEKDAY({q}$3)=1,SUMIFS(Data!$B$3:$B${s.n + 2},Data!$A$3:$A${s.n + 2},{q}$3)>0),1,0))' if daily and not key else '=0', None, int(bool(isoff)))
        for r in (4, 5, 6): w.set_row(r, None, None, {'hidden': True})
        if daily: w.conditional_format(2, 7, 3, s.last, dict(type='formula', criteria='=H$7=1', format=s.wb.add_format(dict(font_color='#C00000', bg_color='#F2DCDB'))))
        w.freeze_panes(TOP, 3); w.set_landscape(); w.set_paper(8); w.fit_to_pages(1, 1); w.repeat_rows(0, 3); w.set_margins(.3, .3, .4, .4); w.set_footer('&L&8Synthetic data&R&8Page &P of &N')
    def band(s, w, r, letter, title):
        w.set_row(r, 18); w.write(r, 0, letter, s.F(bold=True, bg_color=PALE, font_color=NAVY, align='center')); w.write(r, 1, title, s.F(bold=True, bg_color=PALE, font_color=NAVY)); [w.write_blank(r, c, None, s.F(bg_color=PALE)) for c in range(2, s.last + 1)]
    def line(s, w, r, no, x, cellf):
        """One line of figures. cellf gives the formula for a column."""
        k, name, unit, dec, look = x[0], x[1], x[2], x[5], x[6]; b = dict(bold=True, bg_color=SOFT) if 'b' in look else {}; w.set_row(r, 16.5); w.write(r, 0, no, s.F(align='center', **b)); w.write(r, 1, name if s.kind == 'D' else name.replace(' (Cum.)', ''), s.F(**b, indent=1)); w.write(r, 2, unit, s.F(align='center', font_color='#595959', **{**b, 'bold': False}))
        for i, p in enumerate(s.P):
            c = 3 + i; lo, hi = p[5], p[6]
            if 'c' in look and i > 3 and lo and s.kind == 'D': lo = lo.replace(day=1)
            f = s.F(num_format=number(dec), align='right', **({**b, 'bold': True, 'bg_color': '#EAF0FA'} if i < 4 else b)); s.formulas += 1; w.write_formula(r, c, cellf(c, i), f, s.value(k, lo, hi))
        s.colour(w, r, look)
    def department(s, w, sh, sections):
        s.head(w, sh); r = TOP; here = {}; plan = []
        for t, lines in sections:
            if not lines: continue
            plan.append((r, t, lines)); r += 1
            for x in lines: here[x[0]] = r; r += 1
        for j, (r0, t, lines) in enumerate(plan):
            s.band(w, r0, 'ABCDEFGH'[j], t)
            for n, x in enumerate(lines):
                k, how, look = x[0], x[3], x[6]; r = r0 + 1 + n
                def form(c, i, k=k, how=how, look=look):
                    q = L(c); lo, hi = f'{q}$5', f'{q}$6'
                    if 'c' in look and i > 3 and s.kind == 'D': e = s.total(k, '$E$5', hi)
                    elif how[0] != '=': e = s.total(k, lo, hi)
                    else: e = re.sub(r'\{([^}]+)\}', lambda m: f'{q}{here[m[1]] + 1}' if m[1] in here else s.total(m[1], lo, hi), how[1:])
                    return f'=IF({hi}="","",IFERROR({e},""))'
                s.line(w, r, n + 1, x, form); s.row[k] = (sh, r)
        w.set_selection(TOP, 3, TOP, 3)
    def summary(s, w):
        s.head(w, 'Summary'); r = TOP
        for j, (sh, ids) in enumerate(SUMMARY):
            s.band(w, r, 'ABCDEFGHIJKLMN'[j], sh); w.write_url(r, 1, f"internal:'{sh}'!A1", s.F(bold=True, bg_color=PALE, font_color=NAVY), sh); r += 1
            for n, k in enumerate(k for k in ids if k in s.row):
                src = s.row[k]; s.line(w, r, n + 1, ITEM[k], lambda c, i, src=src: f"={quoted(src[0])}!{L(c)}{src[1] + 1}"); r += 1
        r += 2
        for c, t in ((1, 'Prepared by'), (4, 'Checked by'), (9, 'Approved by')): w.write(r, c, t, s.F(border=0, bold=True, font_color=NAVY))
        w.set_selection(0, 6, 0, 6)
    def colour(s, w, r, look):
        """Days or months are coloured against each other within their own line. The four total columns are left plain."""
        a = (r, 7, r, s.last); W = s.wb.add_format; q = f'H{r + 1}'
        if 's' in look: w.conditional_format(*a, dict(type='3_color_scale', min_color='#F8C1BA', mid_color='#FFF4CC', max_color='#B7DFBE', mid_type='percentile', mid_value=50))
        if 'h' in look: w.conditional_format(*a, dict(type='2_color_scale', min_color='#FFFFFF', max_color='#F5B0A8'))
        if 'f' in look: w.conditional_format(r, 3, r, s.last, dict(type='formula', criteria=f'=AND(ISNUMBER(D{r + 1}),D{r + 1}>0)', format=W(dict(bg_color='#F8C1BA', font_color='#9C0006', bold=True))))
        for t, sign in (('v', '>'), ('n', '<')):
            if t in look: w.conditional_format(r, 3, r, s.last, dict(type='formula', criteria=f'=AND(ISNUMBER(D{r + 1}),D{r + 1}{sign}0)', format=W(dict(font_color='#C00000', bold=True))))
        if s.kind == 'D' and not set(look) & set('sh'): w.conditional_format(*a, dict(type='formula', criteria='=H$7=1', format=W(dict(bg_color='#F2F2F2'))))
    def months(s): return sorted({d.replace(day=1) for d in s.days}, reverse=True)
    def data(s, w):
        names = {k: ITEM[k][1] if k in ITEM else k for k in s.v}; bold = s.F(bold=True); w.write_row(1, 0, ['Date', 'Holiday'] + [f'{HOME_OF.get(k, "Working")}: {names[k]}' for k in s.v], bold); f = s.F(num_format='dd-mmm-yy', border=0); g = s.F(border=0); w.set_column(0, len(s.v) + 3, 13)
        for i, d in enumerate(s.days):
            w.write_datetime(i + 2, 0, excel(d), f); w.write_number(i + 2, 1, s.off[i], g)
            for k, c in s.dc.items(): w.write_number(i + 2, c, s.v[k][i], g)
        m = s.F(num_format='mmm-yyyy', border=0); c = len(s.v) + 3; w.write(1, c, 'Months', bold); [w.write_datetime(i + 2, c, excel(d), m) for i, d in enumerate(s.months())]

    # ------------------------------------------------------------ proof, kept in status.json and the log, not in the workbooks
    def checks(s):
        """Totals worked out a second way, from other tables."""
        a = s.asof; d1 = (a + dt.timedelta(1)).isoformat(); one = lambda sql, *x: float(s.q(sql, *x)[0][0] or 0); T = lambda k: s.value(k, FIRST, a); s.check = []
        def add(name, x, y, tol=.01): s.check.append((name, x, y, x - y, abs(x - y) <= tol))
        add('Tablets packed against batch steps', T('packed'), T('o7')); add('Tablets packed against batch list', T('packed'), one(f'SELECT SUM(packed_tablets) FROM batches JOIN {PACKED} USING(batch_id) WHERE f<?', d1) / LAKH); add('Revenue against cartons x price', T('rev'), one('SELECT SUM(ROUND(cartons*price_inr_per_carton,2)) FROM dispatches WHERE dispatch_date<?', d1) / LAKH); add('Revenue by customer against revenue by product', T('dom') + T('exp'), T('rev'))
        add('Material used against stock movements', T('rm') + T('pm'), T('iss')); add('Closing stock against all movements', T('srm') + T('sfg'), one('SELECT SUM(value_inr) FROM inventory_movements WHERE posted_at<?', d1) / LAKH); add('Payables against open invoices', T('due'), one('SELECT SUM(invoice_amount_inr) FROM purchase_orders WHERE invoice_date<?1 AND (payment_date IS NULL OR payment_date>=?1)', d1) / LAKH); add('Invoices less payments against payables', T('inv') - T('paid'), T('due'))
        add('Breakdowns against repair orders', T('brk'), one(f"SELECT COUNT(*) FROM maintenance_orders JOIN equipment USING(equipment_id) WHERE order_type='BREAKDOWN' AND process_stage IN {PROCESS} AND started_at<?", d1)); add('QA decisions against batch list', T('dec'), one("SELECT COUNT(*) FROM batches WHERE batch_status IN ('RELEASED','REJECTED') AND qa_decision_at<?", d1)); add('Open deviations against deviation list', T('dop'), one('SELECT COUNT(*) FROM deviations WHERE raised_at<?1 AND (closed_at IS NULL OR closed_at>=?1)', d1)); add('Goods received against orders', T('grv'), one('SELECT SUM(received_qty*unit_price_inr) FROM purchase_orders WHERE received_date<?', d1) / LAKH); add('Present against attendance list', T('pre'), one("SELECT COUNT(*) FROM shift_attendance WHERE attendance_status='PRESENT' AND work_date<?", d1))
        full = [d.replace(day=1) for d, v in zip(s.days, s.v['me']) if v]
        if full:
            e = month_end(max(full)); act = lambda what, el='%': one(f'SELECT SUM(CAST({what} AS REAL)) FROM monthly_costs WHERE date(month_start)<=? AND cost_element LIKE ?', max(full).isoformat(), el) / LAKH
            for k, n, el in COSTS[:5]: add(f'{n} against month-end file', s.value(k, FIRST, e), act('actual_inr', el))
            add('Total cost against month-end file', s.value('tot', FIRST, e), act('actual_inr')); add('Budget against month-end file', s.value('bud', FIRST, e), act('budget_inr'))

        if type(s) is Mis: s.safety_checks(add); s.cash_checks(add)                                                        # once, not again in the finance workbook
    def safety_checks(s, add):
        """Safety and environment against the meters, attendance and the lists, up to the last day of those files."""
        try:
            if not s.q('SELECT 1 FROM emission_records LIMIT 1'): return
        except sqlite3.OperationalError: return
        e = min(s.asof, day(s.q('SELECT MAX(emission_date) FROM emission_records')[0][0])); d1 = (e + dt.timedelta(1)).isoformat(); one = lambda sql: float(s.q(sql, d1)[0][0] or 0); T = lambda k: s.value(k, FIRST, e)
        add('Carbon against meters x factor', T('Ygt'), one('SELECT SUM(u.consumption*r.factor_kg_co2e)/1000 FROM utility_consumption u JOIN emission_records r USING(utility_id) WHERE u.usage_date<?1'), .05); add('Water taken in against the meter', T('Ywi'), T('raw'), .5); add('Injuries against the incident list', T('Yin'), one("SELECT COUNT(*) FROM safety_incidents WHERE incident_type='INJURY' AND happened_at<?1"))
        add('Overdue actions against the action list', T('Yod'), one("SELECT COUNT(*) FROM safety_actions WHERE date(due_date)<date(?1,'-1 day') AND (completed_on IS NULL OR completed_on>=?1)")); add('Hazardous waste in store against the waste list', T('Yst'), one(f'SELECT SUM(quantity_kg) FROM waste_records WHERE {HAZ} AND generated_on<?1 AND (disposed_on IS NULL OR disposed_on>=?1)'))
    def cash_checks(s, add):
        """Sales and cash against other files, up to the last day that all of them hold, so a file that is one day late is not called a wrong total."""
        try:
            if not s.q('SELECT 1 FROM customer_invoices LIMIT 1'): return
        except sqlite3.OperationalError: return
        last = [day(d) for d, in s.q("SELECT MAX(data_day) FROM data_quality_daily WHERE source IN ('sap_billing','sap_payments','sap_ledger','sap_purchasing_sales') GROUP BY source")]; e = min([s.asof] + last); d1 = (e + dt.timedelta(1)).isoformat(); one = lambda sql: float(s.q(sql, d1)[0][0] or 0) / LAKH; T = lambda k: s.value(k, FIRST, e); acc = lambda a, what='debit_inr-credit_inr': one(f"SELECT SUM({what}) FROM journal_entries WHERE gl_account='{a}' AND posted_on<?1")
        add('Billed before GST against revenue', T('jnt'), T('rev')); add('Owed by customers against the ledger', T('jar'), acc('120000')); add('Owed by customers against the invoice list', T('jar'), one('SELECT SUM(gross_inr) FROM customer_invoices WHERE invoice_date<?1 AND (paid_on IS NULL OR paid_on>=?1)') - one('SELECT SUM(q.credit_gross_inr) FROM customer_returns q JOIN invoice_lines l USING(invoice_line_id) JOIN customer_invoices i USING(invoice_id) WHERE q.returned_on<?1 AND (i.paid_on IS NULL OR i.paid_on>=?1)'))
        add('Overdue against the invoice list', T('jod'), one(f'SELECT SUM(open) FROM {OWED} WHERE due<date(?1,\'-1 day\') AND (pd IS NULL OR pd>=?1)')); add('Received against the ledger', T('jrc'), acc('110000', 'debit_inr')); add('Paid to suppliers against purchase orders', T('jps'), T('paid'))

    # ------------------------------------------------------------ run
    def in_use(s):
        """Excel puts a small lock file next to an open workbook. One older than a day was left behind by a crash."""
        for f in s.FILES.values():
            try:
                if time.time() - (s.dir / f'~${f}').stat().st_mtime < 86400: return f
            except FileNotFoundError: pass
    def note(s, **k): (s.dir / 'status.json').write_text(json.dumps(dict(at=f'{s.now():%Y-%m-%d %H:%M:%S}', **k), indent=1), encoding='utf-8')
    def run(s):
        t = time.time(); s.dir.mkdir(exist_ok=True); busy = s.in_use(); s.formulas = 0
        if busy: s.note(result='WAITING', message=f'{busy} is open in Excel'); return f'{busy} is open in Excel, so both files were left alone. Close it and the next run makes them again'
        try:
            s.read(); s.checks(); new = {}
            for kind, f in s.FILES.items():
                new[f] = s.dir / f'building_{f}'; s.build(kind, new[f])
                with zipfile.ZipFile(new[f]) as z:
                    if z.testzip() or new[f].stat().st_size < 50000: raise RuntimeError(f'the new {f} is not whole')
            arc = s.dir / 'archive'; arc.mkdir(exist_ok=True)
            for f, p in new.items(): shutil.copyfile(p, arc / f'{f[:-5]}_{s.asof:%Y-%m}.xlsx')
            for f, p in new.items(): os.replace(p, s.dir / f)
        except Exception as e: s.note(result='FAILED', message=f'{type(e).__name__}: {e}'[:300]); raise
        finally:
            if getattr(s, 'db', None): s.db.close()
        bad = [c[0] for c in s.check if not c[4]]
        s.note(result='CHECK FAILED' if bad else 'OK', message='; '.join(bad)[:300], data_until=s.asof.isoformat(), load_id=s.load, checks=[dict(check=c[0], mis=round(c[1], 4), second_way=round(c[2], 4), passed=c[4]) for c in s.check])
        return f'Daily_MIS.xlsx and Monthly_MIS.xlsx to {s.asof:%d %b %Y}. {len(s.check) - len(bad)} of {len(s.check)} checks passed' + (f" (FAILED: {'; '.join(bad)})" if bad else '') + f', {s.formulas:,} figures, {time.time() - t:.1f} s'
    def status(s): p = s.dir / 'status.json'; return json.dumps(json.loads(p.read_text()), indent=1) if p.exists() else 'not made yet'
def main(a=None):
    p = argparse.ArgumentParser(); p.add_argument('--home', default=str(HOME)); p.add_argument('--now'); p.add_argument('cmd', choices=['run', 'status']); a = p.parse_args(a); m = Mis(a.home, dt.datetime.fromisoformat(a.now) if a.now else None)
    try: print('MIS:', m.run() if a.cmd == 'run' else m.status()); return 0
    except Exception as e: print(f'MIS FAILED ({type(e).__name__}: {e}). The old files are still there', file=sys.stderr); return 1
if __name__ == '__main__': sys.exit(main())
