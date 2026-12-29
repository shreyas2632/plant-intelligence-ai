#!/usr/bin/env python3
"""The dataset register: every table the project holds, where it comes from and how it is kept. Nothing here is typed by hand; it is read from the settings and the databases.

  python3 code/register.py run                          12_quality/Dataset_Register.xlsx
  python3 code/register.py run --catalogue list.xlsx    also compares a list of wanted datasets (xlsx, csv, txt, md or docx) with what exists

A match with the catalogue is only a suggestion, until a person confirms it.
"""
import argparse, csv, hashlib, json, os, re, sqlite3, sys
from pathlib import Path
HERE = Path(__file__).resolve().parent; sys.path.insert(0, str(HERE)); HOME = HERE.parent
import mis as M
X = M.xlsxwriter
COLS = ['Dataset_ID', 'File_Name', 'Source_System', 'Department', 'Business_Module', 'Table_Name', 'Primary_Key', 'Foreign_Keys', 'Refresh_Frequency', 'Extraction_Method', 'Schema_Version', 'Availability_Status', 'Validation_Status', 'Historical_Retention', 'ML_Use_Case', 'Rows_Now', 'What_It_Holds']
DEPT = dict(scada_equipment=('Engineering', 'SCADA equipment'), scada_rooms=('Facilities', 'SCADA rooms'), utilities=('Utilities', 'Meters'), sap_production=('Production', 'SAP PP style, with MES-type step records'), sap_materials=('Materials', 'SAP MM style'), sap_purchasing_sales=('Procurement and Sales', 'SAP MM and SD style'), sap_maintenance=('Maintenance', 'SAP PM style'), quality_lab=('Quality', 'LIMS and QMS type records'), hr_attendance=('HR', 'Attendance'), sap_master=('Master Data', 'SAP master data style'), sap_operations=('Production', 'SAP PP style, confirmations and capacity'), sap_procurement=('Procurement', 'SAP MM style, requisitions and quotations'), sap_sales_orders=('Sales', 'SAP SD style, orders'), sap_billing=('Finance', 'SAP SD style, billing'), sap_payments=('Finance', 'SAP FI style, receipts and payments'), sap_ledger=('Finance', 'SAP FI style, ledger'), sap_marketing=('Marketing', 'Campaigns and enquiries, often a CRM system'), sap_safety=('Safety', 'SAP EHS style, safety'), sap_environment=('Environment', 'SAP EHS style, environment'), sap_esg=('ESG', 'Compliance calendar and supplier reviews'), finance_budget=('Finance', 'Budget'), finance_close=('Finance', 'Month-end close'))
ML = dict(sensor_readings_15min='Breakdown risk', environmental_monitoring='Room alarm', utility_consumption='Energy use', batches='Batch rejection, release time', batch_steps='Step time, lead time', process_parameters='Dissolution, uniformity, weight variation', packaging_operations='Packing rejects', material_lots='Dissolution, lot release', material_consumption='Material use', purchase_orders='Supplier delay', dispatches='Demand', maintenance_orders='Breakdown risk', preventive_maintenance='Breakdown risk', breakdown_maintenance='Breakdown risk', spare_parts_usage='Spare parts', qc_results='Batch rejection, dissolution, assay, water', qc_inspections='Lot release', deviations='Deviations per week', shift_attendance='Absence by department', monthly_costs='Cost next month')
HOW = dict(daily='Every day', working_days='Every working day')
WORDS = dict(po='purchase order', gr='goods receipt', bom='bill of materials', qc='quality', lims='laboratory', lab='laboratory', pm='preventive maintenance', fg='finished product', rm='raw material', vendor='supplier', vendors='supplier', client='customer', energy='utility', electricity='utility', steam='utility', oos='deviation', employee='employees', staff='employees', recipe='bill materials', delivery='dispatch', shipment='dispatch', stock='inventory', warehouse='inventory', equip='equipment', machine='equipment', temperature='environmental', humidity='environmental')
SYN = dict(safety_incidents='incident accident injury near miss safety ehs hse', safety_actions='safety action corrective ehs', work_permits='permit work ptw hot isolation', safety_inspections='safety inspection walk round audit', workplace_monitoring='exposure dust noise industrial hygiene', safety_training='training safety attendance', emission_records='emission carbon ghg co2 scope climate', effluent_daily='effluent wastewater water discharge etp', waste_records='waste hazardous disposal manifest', compliance_tasks='compliance legal obligation permit calendar', supplier_esg_reviews='supplier esg assessment sustainability', production_orders='production order manufacturing', batches='batch record yield release', batch_steps='batch step process stage operation execution', batch_step_operators='operator shift assignment log', process_parameters='process parameter in-process reading', packaging_operations='packaging packing blister carton serialisation', inventory_movements='inventory movement goods issue transfer', material_lots='material lot goods receipt grn', material_consumption='material consumption dispensing issue', purchase_orders='purchase order procurement', dispatches='dispatch sales outbound customer', maintenance_orders='maintenance order work', preventive_maintenance='preventive maintenance schedule', breakdown_maintenance='breakdown failure', equipment_downtime='downtime stoppage', spare_parts_usage='spare part usage consumption', sensor_readings_15min='sensor vibration equipment current power scada', environmental_monitoring='room environmental pressure hvac cleanroom', utility_consumption='utility consumption meter water gas', qc_inspections='inspection lot sample quality', qc_results='test result laboratory assay dissolution', deviations='deviation quality event', capas='capa corrective preventive action', audit_trail='audit trail electronic record', shift_attendance='attendance shift timesheet', production_confirmations='production confirmation order yield scrap labour', capacity_daily='capacity utilisation work centre machine load', purchase_requisitions='purchase requisition request', supplier_quotations='supplier quotation rfq price offer', sales_orders='sales order customer', customer_invoices='customer invoice billing receivable', invoice_lines='invoice line item billing', customer_returns='customer return credit note complaint', customer_receipts='customer receipt payment collection incoming', supplier_payments='supplier payment outgoing payable', gl_accounts='gl account chart', cost_centres='cost centre center', journal_entries='journal entry ledger posting gl document', marketing_campaigns='marketing campaign promotion', marketing_spend='marketing spend expense campaign', sales_enquiries='sales enquiry inquiry lead opportunity', products='product master', materials='material master', bill_of_materials='bill of materials recipe formula', suppliers='supplier master', customers='customer master', equipment='equipment master asset', rooms='room area master', employees='employees master', spare_parts='spare part master', cost_budget='cost budget', sales_budget='sales budget target', monthly_costs='monthly actual cost ledger expense')
STOP = set('the a an of and for to in by with data file files table list daily report master s4hana sap scada mes lims qms csv xlsx xls ph01 log register details'.split())
def words(t):
    out = []
    for w in re.findall(r'[a-z]+', re.sub(r'([a-z])([A-Z])', r'\1 \2', str(t)).lower()): out += WORDS.get(w, w).split()
    return {re.sub(r'(ies)$', 'y', w) if w.endswith('ies') else w[:-1] if w.endswith('s') and len(w) > 3 and not w.endswith('ss') else w for w in out if w not in STOP}
def often(f):
    k, _, d = f['frequency'].partition(':'); return HOW.get(k) or ('Every week' if k == 'weekly' else 'Every month')
def master(home): p = Path(home) / '5_master/master.db'; c = sqlite3.connect(f'{p.resolve().as_uri()}?mode=ro', uri=True); return c
def rows(home):
    home = Path(home); src = {f['name']: f for f in json.loads((home / 'settings/sources.json').read_text(encoding='utf-8'))['sources']}; tab = json.loads((home / 'settings/checks.json').read_text(encoding='utf-8'))['tables']; c = master(home); have = {r[0] for r in c.execute("SELECT name FROM sqlite_master WHERE type='table'")}; out = []; first = {}
    q = {}
    for s, day, v in c.execute('SELECT source, data_day, verdict FROM data_quality_daily ORDER BY data_day'): q[s] = (day, v)
    for n, (t, d) in enumerate(tab.items(), 1):
        f = src[d['source']]; cols = d['columns']; link = [f"{k} > {v['link']}" for k, v in cols.items() if v.get('link')]; k = c.execute(f'SELECT COUNT(*) FROM {t}').fetchone()[0] if t in have else 0; day, v = q.get(d['source'], (None, None)); name = re.sub(r'\\d\{4\}-\\d\{2\}-\\d\{2\}', '[date]', f['pattern'].split('( ')[0]) + '.' + f['type']
        out.append(dict(zip(COLS, [f'DS-{n:03d}', name, f['system'] + (' style' if f['system'] == 'SAP' else ''), *DEPT.get(d['source'], (f['system'], '')), t, d['key'], ', '.join(link) or 'None', often(f), f['arrives'], hashlib.sha256('|'.join(f'{a}:{b["type"]}' for a, b in cols.items()).encode()).hexdigest()[:8], 'AVAILABLE, SYNTHETIC' if k else 'NO DATA YET', f'{v}, {day}' if v else 'NOT CHECKED YET', 'All rows kept, changes logged', ML.get(t, ''), k, f['what']])))
    c.close(); return out
def catalogue(path):
    """Rows of the wanted list as (file name, description, area). Finds the columns by their headings."""
    p = Path(path); e = p.suffix.lower(); T = []
    if e in ('.xlsx', '.xlsm'):
        import openpyxl
        for w in openpyxl.load_workbook(p, read_only=True, data_only=True): T.append((w.title, [[str(v).strip() if v is not None else '' for v in r] for r in w.iter_rows(values_only=True)]))
    elif e == '.docx':
        import docx
        d = docx.Document(str(p)); T = [('', [[z.text.strip() for z in r.cells] for r in t.rows]) for t in d.tables]
        if not T: T = [('', [[q.text] for q in d.paragraphs])]
    elif e == '.csv': T = [('', list(csv.reader(open(p, encoding='utf-8-sig'))))]
    else: T = [('', [[z.strip() for z in l.strip().strip('|').split('|')] if '|' in l else [l.strip()] for l in p.read_text(encoding='utf-8').splitlines()])]
    out = []
    for area, R in T:
        i = j = None
        for r in R:
            low = [x.lower() for x in r]
            if any(re.search(r'file.?name|dataset.?name|^file$|^dataset$', x) for x in low): i = next(k for k, x in enumerate(low) if re.search(r'file.?name|dataset.?name|^file$|^dataset$', x)); j = next((k for k, x in enumerate(low) if re.search('desc|contain|hold|purpose|detail', x)), None); continue
            if len([x for x in r if x]) == 1 and i is not None and not re.search(r'[_.]', r[0]) : area = next(x for x in r if x); continue
            if i is None:
                m = re.match(r'^(?:\d+[.)]\s*|[-*]\s*)?`?([A-Za-z][\w-]*_[\w-]+(?:\.\w{3,4})?)`?\s*[-–:]*\s*(.*)', r[0]) if r and r[0] else None
                if m: out.append((m[1], m[2], area))
                elif r and r[0] and not re.search(r'_', r[0]) and len(r[0]) < 90: area = r[0].strip('# *')
            elif len(r) > i and r[i] and not set(r[i]) <= set('-: '): out.append((r[i], r[j] if j is not None and len(r) > j else '', area))
    if not out: raise SystemExit('No dataset names were found in the catalogue. It needs a column "File Name", or one name on each line')
    return out
def compare(want, reg):
    know = {r['Table_Name']: words(r['Table_Name']) | words(SYN.get(r['Table_Name'], '')) for r in reg}; out = []; seen = {}
    for n, (name, text, area) in enumerate(want, 1):
        a, b = words(name), words(text); score = sorted(((len(a & k) * 2 + len(b & k)) / max(1, len(a) * 2 + min(len(b), 4)), t) for t, k in know.items())[::-1]; s, t = score[0]
        kind = 'SAME NAME' if re.sub(r'\.\w+$', '', name).lower().replace('ph01_', '') == t else 'LIKELY THE SAME, PLEASE CONFIRM' if s >= .6 else 'MAYBE PARTLY, PLEASE CHECK' if s >= .34 else 'NOT AVAILABLE, NEEDS A SOURCE'; key = re.sub(r'\W', '', name.lower())
        out.append([n, name, text, area, kind, t if s >= .34 else '', round(s, 2), f'Repeats line {seen[key]}' if key in seen else '', '']); seen.setdefault(key, n)
    return out
def build(home=HOME, cat=None):
    home = Path(home); reg = rows(home); out = home / '12_quality'; out.mkdir(exist_ok=True); tmp = out / 'building_register.xlsx'; wb = X.Workbook(str(tmp)); wb.set_properties(dict(title='Dataset register', subject='Synthetic data')); F = lambda **k: wb.add_format(dict(font_name='Calibri', font_size=10, valign='top', **k)); H = F(bold=True, bg_color='#1F3864', font_color='white', text_wrap=True, border=1, border_color='#BFC9DA'); B = F(text_wrap=True, border=1, border_color='#D9E1EE'); N = F(num_format='#,##0', border=1, border_color='#D9E1EE'); C = {'AVA': F(bg_color='#E2F0D9', border=1, border_color='#D9E1EE'), 'NO ': F(bg_color='#FCE4D6', border=1, border_color='#D9E1EE'), 'NOT': F(bg_color='#FCE4D6', border=1, border_color='#D9E1EE', text_wrap=True), 'MAY': F(bg_color='#FFF2CC', border=1, border_color='#D9E1EE', text_wrap=True), 'LIK': F(bg_color='#EAF4E2', border=1, border_color='#D9E1EE', text_wrap=True), 'SAM': F(bg_color='#E2F0D9', border=1, border_color='#D9E1EE')}
    def sheet(name, heads, data, widths):
        w = wb.add_worksheet(name); w.hide_gridlines(2); w.set_landscape(); w.fit_to_pages(1, 0); w.repeat_rows(0); w.freeze_panes(1, 0); w.set_row(0, 30)
        for i, (h, z) in enumerate(zip(heads, widths)): w.set_column(i, i, z); w.write(0, i, h, H)
        for y, r in enumerate(data, 1):
            for x, v in enumerate(r): w.write_number(y, x, v, N) if isinstance(v, (int, float)) else w.write_string(y, x, str(v), C.get(v[:3], B) if v[:3] in C and heads[x] in ('Availability_Status', 'Result') else B)
        if data: w.autofilter(0, 0, len(data), len(heads) - 1)
    sheet('Register', COLS, [[r[c] for c in COLS] for r in reg], [10, 32, 13, 15, 22, 24, 20, 36, 15, 30, 11, 20, 20, 20, 24, 11, 40])
    c = master(home); L = [[t, r[3], r[2], r[4]] for t in [x['Table_Name'] for x in reg] for r in c.execute(f'PRAGMA foreign_key_list({t})')]; c.close(); sheet('Relationships', ['Table', 'Column', 'Points_To_Table', 'Points_To_Column'], L, [26, 24, 26, 24]); n = None
    if cat: n = compare(catalogue(cat), reg); sheet('Catalogue', ['No', 'Wanted_File', 'Description', 'Area', 'Result', 'Closest_Table', 'Match', 'Duplicate', 'Confirmed_By'], n, [6, 34, 50, 26, 26, 26, 8, 16, 18])
    wb.close(); tmp.replace(out / 'Dataset_Register.xlsx'); return reg, L, n
def main(argv=None):
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter); p.add_argument('--home', default=str(HOME)); p.add_argument('cmd', choices=['run']); p.add_argument('--catalogue'); a = p.parse_args(argv)
    keep = Path(a.home) / 'settings/catalogue_path.txt'; cat = a.catalogue or (keep.read_text().strip() if keep.exists() else None)
    if a.catalogue: keep.write_text(str(Path(a.catalogue).resolve()))
    if cat and not a.catalogue and not Path(cat).exists(): cat = None
    try: r, l, n = build(a.home, cat)
    except (OSError, sqlite3.Error, KeyError) as e: print(f'Register FAILED: {type(e).__name__}: {e}'); return 2
    print(f'Register: {len(r)} datasets, {len(l)} links' + (f', {len(n)} catalogue lines compared' if n else '')); return 0
if __name__ == '__main__': sys.exit(main())
