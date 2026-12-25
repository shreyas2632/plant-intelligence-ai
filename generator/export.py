"""Writes CSV files, schema, dictionary, workbook and diagram. Usage: python export.py <output_folder>"""
import sys, os, pickle, subprocess
import pandas as pd, numpy as np
from fields import FIELDS
OUT = sys.argv[1]; T, META = pickle.load(open('/tmp/pharma.pkl', 'rb')); os.makedirs(OUT, exist_ok=True)
P = lambda *a: (os.makedirs(os.path.join(OUT, *a[:-1]), exist_ok=True), os.path.join(OUT, *a))[1]
isdt = lambda s: str(s.dtype).startswith('datetime'); pure = lambda s: (s.dropna() == s.dropna().dt.normalize()).all()
def typ(s, c):
    if isdt(s): return 'DATE' if pure(s) and FIELDS[c][1] == 'date' else 'TIMESTAMP'
    if pd.api.types.is_integer_dtype(s): return 'BIGINT'
    if pd.api.types.is_float_dtype(s): return 'BIGINT' if len(s.dropna()) and (s.dropna() % 1 == 0).all() and any(k in c for k in ('tablets', 'cartons', 'days_late', 'count', 'blisters', 'duration_minutes', 'batches')) else 'DOUBLE PRECISION'
    return 'VARCHAR(120)'
ints = {}; types = {}
for n, d in T.items():
    d = d.copy(); 
    for c in d.columns:
        if d[c].dtype == object:
            v = d[c].dropna()
            if len(v) and all(isinstance(x, (int, float, np.integer, np.floating)) for x in v): d[c] = pd.to_numeric(d[c])
        if isdt(d[c]): d[c] = d[c].astype('datetime64[ns]')
        types[n, c] = typ(d[c], c)
        if types[n, c] == 'BIGINT': d[c] = d[c].astype('Int64')
    T[n] = d; g = '06 Answer Key' if META[n]['group'] == 'Answer Key' else os.path.join('02 Data CSV', META[n]['group']); w = d.copy()
    for c in w.columns:
        if isdt(w[c]): w[c] = w[c].dt.strftime('%Y-%m-%d' if types[n, c] == 'DATE' else '%Y-%m-%d %H:%M:%S')
    w.to_csv(P(g, n + '.csv'), index=False)
MAIN = [n for n in T if META[n]['group'] != 'Answer Key']; order, left = [], list(MAIN)
while left:
    for n in left:
        if all(f in order or f == n for f in META[n]['fks'].values()): order.append(n); left.remove(n); break
    else: raise SystemExit('cycle ' + str(left))
ddl = ['-- Synthetic pharmaceutical tablet plant. Standard SQL types; tested in SQLite.', '-- Load tables in the order they appear.', '']
for n in order:
    L = [f"  {c} {types[n, c]}{' PRIMARY KEY' if c == META[n]['pk'] else ' NOT NULL' if not T[n][c].isna().any() else ''}" for c in T[n].columns] + [f"  FOREIGN KEY ({c}) REFERENCES {f} ({META[f]['pk']})" for c, f in META[n]['fks'].items()]
    ddl += [f"-- {META[n]['desc']}", f'CREATE TABLE {n} (', ',\n'.join(L), ');', '']
for n, c in [('batch_steps', 'batch_id'), ('batch_steps', 'equipment_id'), ('process_parameters', 'batch_id'), ('material_consumption', 'batch_id'), ('material_consumption', 'material_lot_id'), ('qc_results', 'inspection_id'), ('equipment_downtime', 'equipment_id'), ('batch_step_operators', 'batch_step_id'), ('sensor_readings_hourly', 'equipment_id, reading_at'), ('sensor_readings_15min', 'equipment_id, reading_at'), ('inventory_movements', 'material_lot_id'), ('dispatches', 'batch_id'), ('batch_traceability', 'batch_id')]:
    ddl.append(f"CREATE INDEX ix_{n}_{c.split(',')[0]} ON {n} ({c});")
open(P('04 Database', 'schema.sql'), 'w').write('\n'.join(ddl) + '\n'); open(P('04 Database', 'load_order.txt'), 'w').write('\n'.join(f"{n}\t{META[n]['group']}" for n in order) + '\n')
# dictionary
rows = []
for n in T:
    for c in T[n].columns:
        s = T[n][c]; v = s.dropna(); d, u = FIELDS[c]; fk = META[n]['fks'].get(c)
        if not len(v): rg = ''
        elif isdt(s): rg = f'{v.min():%Y-%m-%d} to {v.max():%Y-%m-%d}'
        elif pd.api.types.is_numeric_dtype(s): rg = f'{v.min():,.6g} to {v.max():,.6g}'
        else: q = v.nunique(); rg = ', '.join(sorted(map(str, v.unique()))) if q <= 9 else f'{q:,} values, e.g. {v.iloc[0]}'
        rows.append([n, META[n]['group'], c, d, types[n, c], u, 'PK, FK' if fk and c == META[n]['pk'] else 'PK' if c == META[n]['pk'] else 'FK' if fk else '', f"{fk}.{META[fk]['pk']}" if fk else '', rg, round(float(s.isna().mean()) * 100, 2)])
DD = pd.DataFrame(rows, columns=['Table', 'Group', 'Column', 'Description', 'Data type', 'Unit', 'Key', 'References', 'Range or allowed values in the data', 'Blank %'])
TL = pd.DataFrame([[n, META[n]['group'], META[n]['desc'], len(T[n]), T[n].shape[1], META[n]['pk'], ', '.join(sorted(set(META[n]['fks'].values()))), 'CSV and database only' if n.startswith('sensor') else 'Answer Key folder only' if META[n]['group'] == 'Answer Key' else 'CSV, database and workbook'] for n in T], columns=['Table', 'Group', 'What it holds', 'Rows', 'Columns', 'Primary key', 'Links to', 'Where to find it'])
def book(path, sheets, note=None):
    import xlsxwriter
    wb = xlsxwriter.Workbook(path, {'constant_memory': True, 'default_date_format': 'yyyy-mm-dd', 'nan_inf_to_errors': False}); base = {'font_name': 'Arial', 'font_size': 10}; H = wb.add_format({**base, 'bold': True, 'bg_color': '#1F3A4D', 'font_color': 'white', 'text_wrap': True, 'valign': 'top'}); X = wb.add_format(base); WR = wb.add_format({**base, 'text_wrap': True, 'valign': 'top'}); DT = wb.add_format({**base, 'num_format': 'yyyy-mm-dd'}); TS = wb.add_format({**base, 'num_format': 'yyyy-mm-dd hh:mm'}); LK = wb.add_format({**base, 'font_color': '#0B5CAD', 'underline': 1})
    if note:
        ws = wb.add_worksheet('Contents'); ws.hide_gridlines(2); ws.set_column(0, 0, 32); ws.set_column(1, 1, 27); ws.set_column(2, 2, 66); ws.set_column(3, 4, 11); ws.write(0, 0, note[0], wb.add_format({**base, 'bold': True, 'font_size': 14})); ws.write(1, 0, note[1], X)
        for j, c in enumerate(['Table', 'Group', 'What it holds', 'Rows', 'Columns']): ws.write(3, j, c, H)
        for i, q in enumerate([t for t in TL.itertuples(index=False) if t[0] in sheets or t[0].startswith('sensor')], 4):
            if q[0] in sheets: ws.write_url(i, 0, f"internal:'{q[0][:31]}'!A1", LK, q[0])
            else: ws.write(i, 0, q[0] + ' (CSV only)', X)
            for j in range(1, 5): ws.write(i, j, q[j], X)
    for n, d in sheets.items():
        ws = wb.add_worksheet(n[:31]); ws.freeze_panes(1, 1 if note else 0); ws.autofilter(0, 0, len(d), d.shape[1] - 1); wide = {'Description': 60, 'What it holds': 60, 'Range or allowed values in the data': 60, 'Links to': 45, 'Check': 70, 'Observed': 42, 'Finding': 90}
        for j, c in enumerate(d.columns): ws.set_column(j, j, wide.get(c, min(max(len(c) + 3, 14), 34)))
        for j, c in enumerate(d.columns): ws.write_string(0, j, c, H)
        cols = []
        for c in d.columns:
            s = d[c]
            if isdt(s): cols.append((DT if types.get((n, c)) == 'DATE' else TS, [x.to_pydatetime() if x is not pd.NaT else None for x in s]))
            else: cols.append((WR if c in wide else X, [None if (x is None or x is pd.NA or x != x) else x for x in s.astype(object)]))
        for i in range(len(d)):
            for j, (f, v) in enumerate(cols):
                x = v[i]
                if x is None: continue
                if f in (DT, TS): ws.write_datetime(i + 1, j, x, f)
                elif isinstance(x, str): ws.write_string(i + 1, j, x, f)
                else: ws.write_number(i + 1, j, float(x), f)
    wb.close()
if __name__ == '__main__':
    book(P('01 Documentation', 'Data Dictionary.xlsx'), {'Tables': TL, 'Fields': DD})
    book(P('03 Consolidated Workbook', 'Pharma Plant Dataset (synthetic).xlsx'), {n: T[n] for n in MAIN if not n.startswith('sensor')}, ('Pharmaceutical tablet plant: synthetic dataset', 'All records are generated. 1 April 2024 to 22 December 2026. Amounts are in INR. Sensor tables are too large for this file, so they are in CSV and the database.'))
    # diagram
    COL = {'Master Data': '#E8EEF2', 'Production and Quality': '#DCEBE3', 'Procurement and Inventory': '#F6E9D3', 'Equipment and Maintenance': '#E6E1F1', 'SCADA and Utilities': '#D9E8F5', 'Workforce': '#F5DFE0', 'Finance': '#F3F0CF', 'Sales': '#F3F0CF'}
    skip = {'employees', 'calendar'}; g = ['digraph{graph[rankdir=LR,nodesep=.22,ranksep=1.1,fontname="Helvetica",dpi=130,splines=spline];node[shape=plain,fontname="Helvetica",fontsize=11];edge[color="#7A8791",arrowsize=.6]']
    for n in MAIN:
        k = [f"<b>{META[n]['pk']}</b>  PK"] + [f'{c}  FK' for c in META[n]['fks'] if c != META[n]['pk']][:6]; g.append(f"{n}[label=<<table border='0' cellborder='1' cellspacing='0' cellpadding='5' color='#9AA5AD'><tr><td bgcolor='{COL[META[n]['group']]}'><b>{n}</b></td></tr><tr><td align='left' balign='left' bgcolor='white'>{'<br/>'.join(k)}</td></tr></table>>];")
        for f in dict.fromkeys(META[n]['fks'].values()):
            if f not in skip: g.append(f'{f}->{n};')
    g.append('}'); open('/tmp/erd.dot', 'w').write('\n'.join(g)); subprocess.run(['dot', '-Tpng', '/tmp/erd.dot', '-o', P('01 Documentation', 'Entity Relationship Diagram.png')], check=True)
    pickle.dump((TL, DD), open('/tmp/docs.pkl', 'wb')); print(len(DD), 'fields;', 'missing', set(DD.Column) - set(FIELDS)); print(DD['Data type'].value_counts().to_dict())
