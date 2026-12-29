#!/usr/bin/env python3
"""Stage 5, master database: the one place dashboards, SQL and forecasts read from.

  python3 code/load.py build --dataset dataset    once: fill it with history, through the same checks
  python3 code/load.py run                        add what the checks passed since the last load
  python3 code/load.py extend --dataset feed      once, when new files join: bring in their history, through the same checks
  python3 code/load.py status                     what was loaded, and is the database healthy

A load is all or nothing. Before it counts, links, row counts and totals must agree with the checked data; if not, nothing changes.
Every changed value is written to _change_log. A backup is made before each load.
"""
import argparse, csv, datetime as dt, glob, json, sqlite3, sys, time
from collections import Counter, defaultdict
from pathlib import Path
import intake as I, check as C
KIND = {'number': 'REAL', 'int': 'INTEGER', 'flag': 'INTEGER'}
VIEWS = {
 'v_batches': """SELECT b.batch_id, b.product_id, p.product_name, b.manufactured_date, b.batch_status, b.rejection_reason, b.packed_tablets, b.yield_pct, b.qa_decision_at,
   (SELECT ROUND(SUM(c.cost_inr), 2) FROM material_consumption c WHERE c.batch_id = b.batch_id) AS material_cost_inr,
   (SELECT ROUND(SUM(d.revenue_inr), 2) FROM dispatches d WHERE d.batch_id = b.batch_id) AS revenue_inr FROM batches b JOIN products p USING(product_id)""",
 'v_stock_now': """SELECT COALESCE(m.material_id, m.product_id) AS item_id, COALESCE(a.material_name, p.product_name) AS item_name, MAX(m.unit) AS unit, ROUND(SUM(m.quantity), 3) AS quantity, ROUND(SUM(m.value_inr), 2) AS value_inr, MAX(m.posted_at) AS last_movement
   FROM inventory_movements m LEFT JOIN materials a ON a.material_id = m.material_id LEFT JOIN products p ON p.product_id = m.product_id GROUP BY 1, 2""",
 'v_downtime_daily': """SELECT date(started_at) AS day, equipment_id, downtime_category, is_unplanned, COUNT(*) AS stops, SUM(duration_minutes) AS minutes FROM equipment_downtime WHERE ended_at IS NOT NULL GROUP BY 1, 2, 3, 4""",
 'v_sensor_hourly': """SELECT strftime('%Y-%m-%d %H:00:00', reading_at) AS hour, equipment_id, SUM(running_minutes) AS running_minutes, ROUND(AVG(vibration_mm_s), 3) AS vibration_mm_s, ROUND(AVG(temperature_c), 2) AS temperature_c, ROUND(AVG(motor_current_a), 2) AS motor_current_a, ROUND(AVG(power_kw), 2) AS power_kw, COUNT(*) AS readings FROM sensor_readings_15min GROUP BY 1, 2""",
 'v_order_book': """SELECT o.sales_order_id, o.order_date, c.customer_name, p.product_name, o.ordered_cartons, o.order_value_inr, o.requested_date FROM sales_orders o JOIN customers c USING(customer_id) JOIN products p USING(product_id) WHERE o.sales_order_status = 'OPEN'""",
 'v_receivables': """SELECT i.invoice_id, i.invoice_date, c.customer_name, c.segment, i.due_date, i.gross_inr, ROUND(i.gross_inr - COALESCE(r.credit, 0), 2) AS open_inr FROM customer_invoices i JOIN customers c USING(customer_id)
   LEFT JOIN (SELECT l.invoice_id, SUM(q.credit_gross_inr) AS credit FROM customer_returns q JOIN invoice_lines l USING(invoice_line_id) GROUP BY 1) r USING(invoice_id) WHERE i.invoice_status = 'UNPAID'""",
 'v_ledger_balance': """SELECT a.gl_account, a.account_name, a.account_type, ROUND(SUM(j.debit_inr), 2) AS debit_inr, ROUND(SUM(j.credit_inr), 2) AS credit_inr, ROUND(SUM(j.debit_inr) - SUM(j.credit_inr), 2) AS balance_inr FROM journal_entries j JOIN gl_accounts a USING(gl_account) GROUP BY 1, 2, 3""",
 'v_campaign_results': """SELECT m.campaign_id, m.campaign_name, m.budget_inr, (SELECT ROUND(SUM(s.amount_inr), 2) FROM marketing_spend s WHERE s.campaign_id = m.campaign_id) AS spent_inr, (SELECT COUNT(*) FROM sales_enquiries e WHERE e.campaign_id = m.campaign_id) AS enquiries,
   (SELECT COUNT(*) FROM sales_enquiries e WHERE e.campaign_id = m.campaign_id AND e.outcome = 'WON') AS won, (SELECT ROUND(SUM(o.order_value_inr), 2) FROM sales_enquiries e JOIN sales_orders o USING(sales_order_id) WHERE e.campaign_id = m.campaign_id) AS order_value_inr FROM marketing_campaigns m""",
 'v_safety_open': """SELECT a.safety_action_id, a.action_text, a.owner_department, a.opened_on, a.due_date, i.incident_type, i.severity, i.hazard, r.room_name FROM safety_actions a JOIN safety_incidents i USING(incident_id) JOIN rooms r USING(room_id) WHERE a.action_status = 'OPEN'""",
 'v_waste_in_store': """SELECT waste_id, waste_type, generated_on, quantity_kg, disposal_route FROM waste_records WHERE hazard_class = 'HAZARDOUS' AND waste_status = 'IN STORE'""",
 'v_carbon_monthly': """SELECT strftime('%Y-%m', emission_date) AS month, emission_source, scope, ROUND(SUM(activity_qty), 1) AS quantity, unit, ROUND(SUM(co2e_kg) / 1000, 3) AS co2e_tonnes FROM emission_records GROUP BY 1, 2, 3, 5""",
 'v_data_quality': """SELECT data_day, source, rows, good, flagged, held, values_blanked, copies_dropped, formats_fixed, score, verdict FROM data_quality_daily"""}

class Loader:
    def __init__(s, home=I.HOME, now=None):
        s.c = C.Checker(home, now); s.home = s.c.home; s.dir = s.home / '5_master'; s.dir.mkdir(exist_ok=True); s.path = s.dir / 'master.db'; s.t = s.c.t; s.order = s.sorted_tables()
    def now(s): return I.iso(s.c.now())
    def sorted_tables(s):
        left = dict(s.t); out = []
        while left:
            ready = [t for t, d in left.items() if all(k.get('link') in (None, t) or k['link'] in out or k['link'] not in left for k in d['columns'].values())] or [next(iter(left))]
            out += ready; [left.pop(t) for t in ready]
        return out
    def open(s): s.db = sqlite3.connect(s.path, isolation_level=None); s.db.row_factory = sqlite3.Row; s.db.execute('PRAGMA journal_mode=TRUNCATE'); s.db.execute('PRAGMA foreign_keys=ON'); return s.db
    def schema(s):
        q = s.db.execute
        for t in s.order: s.create(t)
        q('CREATE TABLE _load_log(load_id INTEGER PRIMARY KEY AUTOINCREMENT, loaded_at TEXT, kind TEXT, up_to_rev INT, rows_new INT, rows_changed INT, rows_removed INT, result TEXT, message TEXT, seconds REAL)')
        q('CREATE TABLE _change_log(change_id INTEGER PRIMARY KEY AUTOINCREMENT, load_id INT, table_name TEXT, row_key TEXT, column_name TEXT, old_value TEXT, new_value TEXT, file_id INT, changed_at TEXT)'); q('CREATE INDEX ix_change ON _change_log(table_name, row_key)')
        q('CREATE TABLE data_quality_daily(source TEXT, data_day TEXT, rows INT, good INT, flagged INT, held INT, values_blanked INT, copies_dropped INT, formats_fixed INT, score REAL, verdict TEXT, PRIMARY KEY(source, data_day))')
        q('CREATE TABLE data_problems(problem_id INTEGER PRIMARY KEY, table_name TEXT, row_key TEXT, check_name TEXT, column_name TEXT, effect TEXT, value TEXT, expected TEXT, cause TEXT, owner TEXT, status TEXT, data_day TEXT, last_seen TEXT)')
        for v, x in VIEWS.items(): q(f'CREATE VIEW {v} AS {x}')

    def create(s, t):
        q = s.db.execute; d = s.t[t]; cols = []
        for c, k in d['columns'].items(): cols.append(f'"{c}" {KIND.get(k["type"], "TEXT")}' + (' PRIMARY KEY NOT NULL' if c == d['key'] else ' NOT NULL' if k.get('required') and not k.get('soft') else '') + (f' REFERENCES {k["link"]}("{s.t[k["link"]]["key"]}") DEFERRABLE INITIALLY DEFERRED' if k.get('link') else ''))
        q(f'CREATE TABLE {t}({", ".join(cols)}, _flags TEXT, _file_id INT, _loaded_at TEXT)')
        for c, k in d['columns'].items():
            if k.get('link') or c in (d.get('series', {}).get('time'),): q(f'CREATE INDEX ix_{t}_{c} ON {t}("{c}")')
    def fill(s, t, rows):
        """Rows from a plain table, given the types of the settings file."""
        cols = s.t[t]['columns']; f = lambda v, k: None if v in (None, '') else float(v) if k['type'] in ('number', 'int', 'flag') else str(v)[:10] + ' 00:00:00' if k['type'] == 'date' else v
        s.db.executemany(f'INSERT INTO {t} VALUES({",".join("?" * (len(cols) + 3))})', [[f(r[c], k) for c, k in cols.items()] + [None, 0, s.now()] for r in rows])
    def old_tables(s):
        """Tables that a newer settings file has and this database has not, or holds in an older form."""
        return [t for t in s.order if '_flags' not in [r[1] for r in s.db.execute(f'PRAGMA table_info({t})')]]
    def upgrade(s, old):
        for t in old:
            rows = [dict(r) for r in s.db.execute(f'SELECT * FROM {t}')] if s.db.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name=?", (t,)).fetchone() else None
            if rows is not None: s.db.execute(f'DROP TABLE {t}')
            s.create(t); s.fill(t, rows or [])
            if s.db.execute(f'SELECT COUNT(*) FROM {t}').fetchone()[0] != len(rows or []): raise I.Problem(f'{t} could not be brought to the new form')

    # ------------------------------------------------------------ history, once
    def build(s, dataset, before):
        import deliver_day as D
        if s.path.exists(): raise I.Problem('5_master/master.db already exists. Move it away first')
        t0 = time.time(); day = before - dt.timedelta(days=1); src = D.Source(dataset, s.home); final = s.path; s.path = s.dir / 'building.db'
        if s.path.exists(): s.path.replace(s.dir / 'building_old.db')
        s.open(); s.schema(); c = s.c; c.building = True; c.fix.reload(); tabs = {}; first = {'scada_equipment': 'sensor_readings_15min', 'scada_rooms': 'environmental_monitoring', 'utilities': 'utility_consumption', 'hr_attendance': 'shift_attendance'}; c.found, c.fixes, c.count, c.sizes = [], [], Counter(), {}; c.today = defaultdict(dict); c.today_all = defaultdict(set); c.ship_today = defaultdict(dict); c.mem = defaultdict(dict); c.shipped = defaultdict(dict); learned, c.learned = c.learned, {}; series = []
        for f in s.c.i.cfg['sources']:
            if f['frequency'].startswith('monthly'): continue
            for sh, spec in f['sheets'].items():
                t = first.get(f['name'], sh); d = s.t[t]
                if f.get('starts_on') and t not in src.files: continue
                x = src.cut(t, spec, day, 5000)[list(d['columns'])]
                if d.get('series'):
                    for q, part in x.groupby(x[d['series']['time']].str[:10]): series.append(({'file_id': 0, 'data_day': q, 'source': f['name']}, t, part.values.tolist()))
                    tabs[t] = []
                else: tabs[t] = c.parse({'file_id': 0, 'data_day': day.isoformat(), 'source': f['name']}, t, list(d['columns']), x.values.tolist())
        for t, rows in tabs.items():
            for r in rows:
                c.today_all[t].add(r['_k'])
                if not r['_held']: c.today[t][r['_k']] = r
        for r in c.today['dispatches'].values(): c.ship_today[r['batch_id']][r['_k']] = r['cartons'] or 0
        whole = {'file_id': 0, 'data_day': day.isoformat(), 'source': 'history'}
        for t, rows in tabs.items():
            if not s.t[t].get('series'): c.rules(whole, t, rows)
        c.learned = learned; last = {}
        c.day_before = lambda x, t: last.get(t, {})
        for x, t, raw in sorted(series, key=lambda q: (q[1], q[0]['data_day'])):
            rows = c.parse(x, t, list(s.t[t]['columns']), raw); z = s.t[t]['series']; nxt = defaultdict(list); [nxt[r[z['by']]].append({k: r[k] for k in z['frozen']}) for r in sorted((r for r in rows if r[z['time']]), key=lambda r: r[z['time']])]; c.series(x, t, rows, set()); c.rules(x, t, rows); last[t] = nxt; tabs[t] += rows
        c.wait_for_parents([(whole, tabs)]); s.db.execute('BEGIN'); s.db.execute("INSERT INTO _load_log(loaded_at,kind,up_to_rev,result) VALUES(?,'HISTORY',0,'RUNNING')", (s.now(),)); n = held = 0
        for t in [t for t in s.order if t in tabs]:
            cols = list(s.t[t]['columns']); good = [r for r in tabs[t] if not r['_held']]; held += len(tabs[t]) - len(good); n += len(good); s.db.executemany(f'INSERT INTO {t} VALUES({",".join("?" * (len(cols) + 3))})', [[C.out(r[k]) for k in cols] + [json.dumps(sorted(set(r['_flags']))) if r['_flags'] else None, 0, s.now()] for r in good])
        for t in ('calendar', 'production_plan'):                                                        # reference data that does not come every day
            f = src.files[t]; R = list(csv.reader(open(f, encoding='utf-8'))); m = [i for i, h in enumerate(R[0]) if h not in ('data_origin',)]; s.db.execute(f'CREATE TABLE {t}({", ".join(chr(34) + R[0][i] + chr(34) for i in m)})'); k = next((i for i, h in enumerate(R[0]) if h in ('month_start', 'cost_month', 'month')), None); this = before.isoformat()[:7]
            s.db.executemany(f'INSERT INTO {t} VALUES({",".join("?" * len(m))})', [[(None if r[i] == '' else r[i]) for i in m] for r in R[1:] if t == 'calendar' or k is None or r[k][:7] < this])
        R = list(csv.DictReader(open(src.files['monthly_costs'], encoding='utf-8'))); s.fill('monthly_costs', [r for r in R if r['month_start'][:7] < before.isoformat()[:7]])
        s.db.execute("UPDATE _load_log SET result='OK', rows_new=?, rows_changed=0, rows_removed=0, message=?, seconds=?", (n, f'{held} rows held in history', round(time.time() - t0, 1))); bad = s.db.execute('PRAGMA foreign_key_check').fetchall()
        if bad: s.db.execute('ROLLBACK'); raise I.Problem(f'{len(bad)} broken links in history')
        s.db.execute('COMMIT'); s.db.execute('ANALYZE'); s.db.close(); s.path.replace(final); s.path = final
        with open(s.c.i.logs / 'history_check.csv', 'w', newline='', encoding='utf-8') as f: w = csv.writer(f); w.writerow(['table', 'record', 'check', 'column', 'effect', 'value', 'expected']); w.writerows([[p[k] for k in ('t', 'key', 'check', 'col', 'effect', 'value', 'expected')] for p in c.found])
        return n, held, Counter(p['check'] for p in c.found)

    # ------------------------------------------------------------ new files that join later
    def extend(s, dataset):
        """History of files that joined later: every row up to the day before their first file, through the same checks. All or nothing, with a backup; a second run changes nothing."""
        import deliver_day as D
        if not s.path.exists(): raise I.Problem('Run "build" first')
        t0 = time.time(); c = s.c; c.i.lock()
        try:
            src = D.Source(dataset, s.home); s.open(); have = {r[0] for r in s.db.execute("SELECT name FROM sqlite_master WHERE type='table'")}; todo = {}
            for f in c.i.cfg['sources']:
                if f.get('starts_on'):
                    for t in f['sheets']:
                        if t not in src.files: raise I.Problem(f'{t} is not in {dataset}')
                        if t not in have or not s.db.execute(f'SELECT 1 FROM {t} LIMIT 1').fetchone(): todo[t] = f
            if not todo: return 0, 0, Counter()
            c.fix.reload(); c.building = True; c.found, c.fixes, c.count = [], [], Counter(); c.today = defaultdict(dict); c.today_all = defaultdict(set); c.ship_today = defaultdict(dict); c.memory(); tabs = {}; parents = {k['link'] for t in todo for k in s.t[t]['columns'].values() if k.get('link')} - set(todo)
            for t in parents:
                for r in s.db.execute(f'SELECT * FROM {t}'): c.today_all[t].add(str(r[s.t[t]['key']])); c.mem[t][str(r[s.t[t]['key']])] = {k: r[k] for k in s.t[t]['columns']}
            for t, f in todo.items():
                day = dt.date.fromisoformat(f['starts_on']) - dt.timedelta(days=1); x = src.cut(t, f['sheets'][t], day, 5000)[list(s.t[t]['columns'])]; w = {'file_id': 0, 'data_day': day.isoformat(), 'source': f['name']}; tabs[t] = (w, c.parse(w, t, list(x.columns), x.values.tolist()))
            for t, (w, rows) in tabs.items():
                for r in rows:
                    c.today_all[t].add(r['_k'])
                    if not r['_held']: c.today[t][r['_k']] = r
            for t in [t for t in s.order if t in tabs]: c.rules(*(tabs[t][0], t, tabs[t][1]))
            c.wait_for_parents([(w, {t: rows}) for t, (w, rows) in tabs.items()]); s.backup(); s.db.execute('BEGIN IMMEDIATE'); n = held = 0
            try:
                s.upgrade([t for t in s.old_tables() if t in todo]); since = s.db.execute("SELECT MAX(up_to_rev) FROM _load_log WHERE result='OK'").fetchone()[0] or 0; lid = s.db.execute("INSERT INTO _load_log(loaded_at,kind,up_to_rev,result) VALUES(?,'NEW FILES',?,'RUNNING')", (s.now(), since)).lastrowid
                for t in [t for t in s.order if t in tabs]:
                    cols = list(s.t[t]['columns']); good = [r for r in tabs[t][1] if not r['_held']]; held += len(tabs[t][1]) - len(good); n += len(good); s.db.executemany(f'INSERT INTO {t} VALUES({",".join("?" * (len(cols) + 3))})', [[C.out(r[k]) for k in cols] + [json.dumps(sorted(set(r['_flags']))) if r['_flags'] else None, 0, s.now()] for r in good])
                    if s.t[t].get('remember'): c.db.executemany('INSERT OR REPLACE INTO _history VALUES(?,?,?)', [(t, r['_k'], json.dumps({k: C.out(r[k]) for k in cols})) for r in good])
                old = {r[0] for r in s.db.execute("SELECT name FROM sqlite_master WHERE type='view'")}; [s.db.execute(f'CREATE VIEW {v} AS {q}') for v, q in VIEWS.items() if v not in old]
                bad = s.db.execute('PRAGMA foreign_key_check').fetchall()
                if bad: raise I.Problem(f'{len(bad)} broken links')
                c.db.commit(); s.db.execute("UPDATE _load_log SET result='OK', rows_new=?, rows_changed=0, rows_removed=0, message=?, seconds=? WHERE load_id=?", (n, f'History of {len(tabs)} new tables, {held} rows held', round(time.time() - t0, 1), lid)); s.db.execute('COMMIT')
            except BaseException:
                if s.db.in_transaction: s.db.execute('ROLLBACK')
                c.db.rollback(); raise
            return n, held, Counter((p['t'], p['check']) for p in c.found)
        finally: c.i.unlock()

    # ------------------------------------------------------------ every day
    def run(s):
        if not s.path.exists(): raise I.Problem('Run "build" first')
        t0 = time.time(); s.c.i.lock()
        try:
            s.open(); src = s.c.db; since = s.db.execute("SELECT MAX(up_to_rev) FROM _load_log WHERE result='OK'").fetchone()[0] or 0; rev = (src.execute("SELECT value FROM _state WHERE name='rev'").fetchone() or [1])[0]; todo = {t: src.execute(f'SELECT * FROM {t} WHERE _rev>?', (since,)).fetchall() for t in s.order}; gone = src.execute('SELECT * FROM _removed WHERE rev>?', (since,)).fetchall()
            n = Counter(); now = s.now()
            try:
                old = s.old_tables()
                if any(todo.values()) or gone or old: s.backup()
                s.db.execute('BEGIN IMMEDIATE'); s.upgrade(old)
                lid = s.db.execute("INSERT INTO _load_log(loaded_at,kind,up_to_rev,result) VALUES(?,'DAILY',?,'RUNNING')", (now, rev)).lastrowid
                for t in s.order:
                    d = s.t[t]; cols = list(d['columns']); key = d['key']; names = ','.join(f'"{c}"' for c in cols); log = []
                    for r in todo[t]:
                        v = [r[c] for c in cols]; old = s.db.execute(f'SELECT {names}, _flags FROM {t} WHERE "{key}"=?', (r[key],)).fetchone()
                        if old is None: s.db.execute(f'INSERT INTO {t}({names},_flags,_file_id,_loaded_at) VALUES({",".join("?" * (len(cols) + 3))})', v + [r['_flags'], r['_file_id'], now]); n['new'] += 1; continue
                        diff = [c for c in cols if old[c] != r[c]]
                        if diff or old['_flags'] != r['_flags']:
                            s.db.execute(f'UPDATE {t} SET ' + ','.join(f'"{c}"=?' for c in cols) + f',_flags=?,_file_id=?,_loaded_at=? WHERE "{key}"=?', v + [r['_flags'], r['_file_id'], now, r[key]])
                            if diff: n['changed'] += 1; log += [(lid, t, str(r[key]), c, None if old[c] is None else str(old[c]), None if r[c] is None else str(r[c]), r['_file_id'], now) for c in diff]
                    s.db.executemany('INSERT INTO _change_log(load_id,table_name,row_key,column_name,old_value,new_value,file_id,changed_at) VALUES(?,?,?,?,?,?,?,?)', log)
                for g in gone:
                    if not src.execute(f"SELECT 1 FROM {g['table_name']} WHERE \"{s.t[g['table_name']]['key']}\"=?", (g['row_key'],)).fetchone(): n['removed'] += s.db.execute(f"DELETE FROM {g['table_name']} WHERE \"{s.t[g['table_name']]['key']}\"=?", (g['row_key'],)).rowcount; s.db.execute("INSERT INTO _change_log(load_id,table_name,row_key,column_name,old_value,new_value,changed_at) VALUES(?,?,?,'(row)','present','removed by a corrected file',?)", (lid, g['table_name'], g['row_key'], now))
                s.prove(todo); s.quality(src)
                s.db.execute("UPDATE _load_log SET result='OK', rows_new=?, rows_changed=?, rows_removed=?, message=?, seconds=? WHERE load_id=?", (n['new'], n['changed'], n['removed'], 'Links, counts and totals agree', round(time.time() - t0, 1), lid)); s.db.execute('COMMIT')
            except Exception as e:
                if s.db.in_transaction: s.db.execute('ROLLBACK')
                s.db.execute("INSERT INTO _load_log(loaded_at,kind,up_to_rev,result,message,seconds) VALUES(?,'DAILY',?,'FAILED',?,?)", (now, since, f'{type(e).__name__}: {e}'[:300], round(time.time() - t0, 1))); s.c.i.event('LOAD FAILED', str(e)[:300]); s.c.i.db.commit(); raise I.Problem(f'Nothing was loaded. {e}')
            s.c.i.event('LOADED', f"{n['new']} new, {n['changed']} changed, {n['removed']} removed"); s.c.i.db.commit(); return n, round(time.time() - t0, 1)
        finally: s.c.i.unlock()
    def backup(s):
        """Copy first, then swap the copy in, so a broken copy never replaces a good one. Two copies are kept in turn."""
        part = s.dir / 'copying.db'; open(part, 'wb').close(); b = sqlite3.connect(part); b.execute('PRAGMA journal_mode=MEMORY'); s.db.backup(b); ok = b.execute('PRAGMA quick_check').fetchone()[0]; b.close()
        if ok != 'ok': raise I.Problem('The backup copy is not healthy')
        part.replace(s.dir / f'master_copy_{"ab"[s.c.now().toordinal() % 2]}.db')
    def prove(s, todo):
        """The load only counts when the master holds exactly what the checks passed."""
        bad = s.db.execute('PRAGMA foreign_key_check').fetchall()
        if bad: raise I.Problem(f'{len(bad)} records point to nothing, first in {bad[0][0]}')
        for t, rows in todo.items():
            if not rows: continue
            d = s.t[t]; key = d['key']; nums = [c for c, k in d['columns'].items() if k['type'] in ('number', 'int')]; want = [len(rows)] + [round(sum(r[c] or 0 for r in rows), 2) for c in nums]; have = [0] * len(want); keys = [r[key] for r in rows]
            for i in range(0, len(keys), 500):
                part = keys[i:i + 500]; q = s.db.execute(f'SELECT COUNT(*){"".join(f", SUM({chr(34)}{c}{chr(34)})" for c in nums)} FROM {t} WHERE "{key}" IN ({",".join("?" * len(part))})', part).fetchone(); have = [a + (b or 0) for a, b in zip(have, q)]
            for name, a, b in zip(['number of rows'] + nums, want, have):
                if abs(a - b) > max(.05, abs(a) * 1e-9): raise I.Problem(f'{t}: {name} is {b:g} in the master but {a:g} in the checked data')
    def quality(s, src):
        for r in src.execute('SELECT * FROM _files ORDER BY file_id'): s.db.execute('INSERT OR REPLACE INTO data_quality_daily VALUES(?,?,?,?,?,?,?,?,?,?,?)', [r[k] for k in ('source', 'data_day', 'rows', 'good', 'flagged', 'held', 'values_blanked', 'copies_dropped', 'formats_fixed', 'score', 'verdict')])
        s.db.execute('DELETE FROM data_problems'); s.db.executemany('INSERT INTO data_problems VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)', [tuple(r) for r in src.execute('SELECT problem_id,table_name,row_key,check_name,column_name,effect,value,expected,cause,owner,status,data_day,last_seen FROM _problems')])
    def status(s):
        if not s.path.exists(): return 'No master database yet'
        s.open(); L = ['Last loads:'] + [f"  {r['loaded_at']}  {r['kind']:<8}{r['result']:<8}{r['rows_new'] or 0:>8} new {r['rows_changed'] or 0:>6} changed  {r['message']}" for r in s.db.execute('SELECT * FROM _load_log ORDER BY load_id DESC LIMIT 5')]; L += [f"Health: {s.db.execute('PRAGMA integrity_check').fetchone()[0]}, {len(s.db.execute('PRAGMA foreign_key_check').fetchall())} broken links", f"Rows: {sum(s.db.execute(f'SELECT COUNT(*) FROM {t}').fetchone()[0] for t in s.order):,} in {len(s.order)} tables"]; return '\n'.join(L)

def main(a=None):
    p = argparse.ArgumentParser(); p.add_argument('--home', default=str(I.HOME)); p.add_argument('--now'); q = p.add_subparsers(dest='cmd', required=True); b = q.add_parser('build'); b.add_argument('--dataset', required=True); b = q.add_parser('extend'); b.add_argument('--dataset', required=True); q.add_parser('run'); q.add_parser('status'); a = p.parse_args(a); s = Loader(a.home, dt.datetime.fromisoformat(a.now) if a.now else None)
    try:
        if a.cmd == 'build': n, h, k = s.build(a.dataset, dt.date.fromisoformat(s.c.i.cfg['first_day'])); print(f'Master built: {n:,} rows of history, {h} held.', dict(k)); return 0
        if a.cmd == 'extend': n, h, k = s.extend(a.dataset); print(f'New files: {n:,} rows of history, {h} held.' if n else 'New files: their history is already there.', dict(k)); return 0
        if a.cmd == 'status': print(s.status()); return 0
        n, sec = s.run(); print(f"Master OK: {n['new']:,} new, {n['changed']:,} changed, {n['removed']} removed, {sec} s"); return 0
    except I.Problem as e: print('Master FAILED:', e); return 2
if __name__ == '__main__': sys.exit(main())
