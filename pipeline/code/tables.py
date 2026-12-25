#!/usr/bin/env python3
"""Writes the clean data and the master data as CSV tables that open in Excel. It only reads the databases.

  python3 code/tables.py run

3_checked/tables: the rows that passed the checks. 5_master/tables: everything, history included. Each run makes them again, so edits are lost.
"""
import argparse, csv, sqlite3, sys, time
from pathlib import Path
HOME = Path(__file__).resolve().parent.parent
def export(db, out):
    """Every table that people read; names with _ in front are for the program only. A file is replaced only when it is complete."""
    if not Path(db).exists(): raise FileNotFoundError(f'{db} was not found')
    out = Path(out); out.mkdir(parents=True, exist_ok=True); c = sqlite3.connect(f'{Path(db).resolve().as_uri()}?mode=ro', uri=True); n = rows = 0
    try:
        c.execute('BEGIN')                                                                   # one moment in time for all tables
        for (t,) in c.execute("SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE '\\_%' ESCAPE '\\' AND name NOT LIKE 'sqlite\\_%' ESCAPE '\\' ORDER BY name").fetchall():
            q = c.execute(f'SELECT * FROM "{t}"'); keep = [i for i, d in enumerate(q.description) if d[0][0] != '_']; tmp = out / f'building_{t}.csv'; k = 0
            with open(tmp, 'w', newline='', encoding='utf-8-sig') as f:
                w = csv.writer(f); w.writerow([q.description[i][0] for i in keep])
                for r in q: w.writerow([r[i] for i in keep]); k += 1
            if k: tmp.replace(out / f'{t}.csv'); n += 1; rows += k
            else: tmp.replace(out / f'{t}.csv')                                              # an empty table keeps its headings
    finally: c.close()
    return n, rows
def main(argv=None):
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter); p.add_argument('--home', default=str(HOME)); p.add_argument('cmd', choices=['run']); a = p.parse_args(argv); h = Path(a.home); t0 = time.time(); bad = 0; msg = []
    for name, db, out in (('clean data', '3_checked/checked.db', '3_checked/tables'), ('master data', '5_master/master.db', '5_master/tables')):
        try: n, r = export(h / db, h / out); msg.append(f'{name} {n} tables, {r:,} rows')
        except Exception as e: bad = 1; msg.append(f'{name} NOT written: {e}')
    print('Tables for Excel: ' + '; '.join(msg) + f', {time.time() - t0:.1f} s'); return bad
if __name__ == '__main__': sys.exit(main())
