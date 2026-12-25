"""Builds the SQLite database from the CSV files with foreign keys enforced. Usage: python build_database.py <dataset_folder>"""
import sys, os, csv, sqlite3, time
R = sys.argv[1]; db = os.path.join(R, '04 Database', 'pharma_plant.db'); tmp = sys.argv[2] if len(sys.argv) > 2 else db
if os.path.exists(tmp): raise SystemExit(f'{tmp} already exists; move it away first')
t0 = time.time(); c = sqlite3.connect(tmp); c.execute('PRAGMA journal_mode=OFF'); c.execute('PRAGMA synchronous=OFF'); c.execute('PRAGMA foreign_keys=ON')
ddl = open(os.path.join(R, '04 Database', 'schema.sql'), encoding='utf-8').read(); i = ddl.index('CREATE INDEX'); c.executescript(ddl[:i])
for line in open(os.path.join(R, '04 Database', 'load_order.txt')):
    n, g = line.rstrip('\n').split('\t')
    with open(os.path.join(R, '02 Data CSV', g, n + '.csv'), newline='', encoding='utf-8') as f:
        r = csv.reader(f); h = next(r); c.executemany(f"INSERT INTO {n} ({','.join(h)}) VALUES ({','.join('?' * len(h))})", ([x if x != '' else None for x in q] for q in r))
c.commit(); c.executescript(ddl[i:]); bad = c.execute('PRAGMA foreign_key_check').fetchall(); print('tables', c.execute("select count(*) from sqlite_master where type='table'").fetchone()[0], 'broken links', len(bad), 'integrity', c.execute('PRAGMA integrity_check').fetchone()[0], round(time.time() - t0), 's'); c.close()
