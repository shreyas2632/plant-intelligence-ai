#!/usr/bin/env python3
"""Stage 2, Intake: receive the daily plant files safely.

  python3 code/intake.py run                      check the landing folder and take in what is good
  python3 code/intake.py status                   what arrived, what is missing, what needs a decision
  python3 code/intake.py approve 12 --by "Name" --reason "Checked with plant"
  python3 code/intake.py discard 12 --by "Name" --reason "Wrong export"
  python3 code/intake.py recheck 12               look at a rejected file again after a settings change
  python3 code/intake.py verify                   prove no raw copy was changed or lost

It never edits or deletes anything in the landing folder. It checks the FILE (is it here, whole, new, the right day?).
Checking the VALUES inside is stage 3. Needs Python 3.9 or later; openpyxl only for Excel files.
"""
import argparse, base64, csv, datetime as dt, difflib, hashlib, io, json, os, re, shutil, sqlite3, stat, statistics, subprocess, sys, time, urllib.request, uuid
from collections import Counter
from pathlib import Path

HOME = Path(__file__).resolve().parent.parent
VERSION = '1.0'
OPEN_STATES = ('MISSING', 'HELD', 'NOT USABLE', 'CHECK FAILED')
SCHEMA = '''
CREATE TABLE IF NOT EXISTS runs(run_id TEXT PRIMARY KEY, started_at TEXT, finished_at TEXT, business_day TEXT, result TEXT, accepted INT, held INT, rejected INT, duplicates INT, waiting INT, open_problems INT, message TEXT, sent_to_n8n INT DEFAULT 0);
CREATE TABLE IF NOT EXISTS files(file_id INTEGER PRIMARY KEY AUTOINCREMENT, run_id TEXT REFERENCES runs(run_id), received_at TEXT, source TEXT, file_name TEXT, size_bytes INT, file_modified_at TEXT, sha256 TEXT, content_id TEXT, data_day TEXT, version INT, row_count INT, status TEXT, reasons TEXT, notes TEXT, stored_path TEXT, next_step TEXT, decided_by TEXT, decided_at TEXT, decision_reason TEXT);
CREATE INDEX IF NOT EXISTS ix_files ON files(source, sha256);
CREATE TABLE IF NOT EXISTS source_days(source TEXT, data_day TEXT, state TEXT, file_id INT, note TEXT, updated_at TEXT, PRIMARY KEY(source, data_day));
CREATE TABLE IF NOT EXISTS events(event_id INTEGER PRIMARY KEY AUTOINCREMENT, at TEXT, run_id TEXT, file_id INT, event TEXT, detail TEXT);
CREATE TABLE IF NOT EXISTS outbox(run_id TEXT PRIMARY KEY, payload TEXT, tries INT DEFAULT 0, last_error TEXT);
CREATE TRIGGER IF NOT EXISTS events_no_change BEFORE UPDATE ON events BEGIN SELECT RAISE(ABORT, 'the event log cannot be changed'); END;
CREATE TRIGGER IF NOT EXISTS events_no_delete BEFORE DELETE ON events BEGIN SELECT RAISE(ABORT, 'the event log cannot be deleted'); END;
'''

class Problem(Exception): pass
def iso(t): return t.strftime('%Y-%m-%d %H:%M:%S')
def day_of(v):
    if isinstance(v, dt.datetime): return v.date()
    if isinstance(v, dt.date): return v
    s = str(v or '').strip()
    for f in ('%Y-%m-%d', '%d/%m/%Y', '%d.%m.%Y'):
        try: return dt.datetime.strptime(s[:10], f).date()
        except ValueError: pass
    return None
def clock_of(v):
    if isinstance(v, dt.datetime): return v.strftime('%H:%M')
    m = re.search(r'(\d{2}:\d{2})', str(v or '')); return m.group(1) if m else None
def sha(path):
    h = hashlib.sha256()
    with open(path, 'rb') as f:
        for b in iter(lambda: f.read(1 << 20), b''): h.update(b)
    return h.hexdigest()
def cell(v):
    if v is None: return ''
    if isinstance(v, dt.datetime): return iso(v)
    if isinstance(v, float) and v == int(v) and abs(v) < 1e15: return str(int(v))
    return str(v).strip()


class Intake:
    def __init__(s, home=HOME, now=None):
        s.home = Path(home); s.cfg = json.loads((s.home / 'settings' / 'sources.json').read_text(encoding='utf-8')); s.fixed_now = now; g = s.cfg['folders']
        s.landing, s.raw, s.quar, s.logs = (s.home / g[k] for k in ('landing', 'raw', 'quarantine', 'logs')); s.staging = s.raw / '.staging'
        for p in (s.landing, s.raw, s.quar, s.logs, s.staging, s.logs / 'reports'): p.mkdir(parents=True, exist_ok=True)
        s.db = sqlite3.connect(s.logs / 'intake.db'); s.db.row_factory = sqlite3.Row; s.db.execute('PRAGMA journal_mode=TRUNCATE'); s.db.executescript(SCHEMA); s.db.execute('PRAGMA foreign_keys=ON')
        s.closed = set(s.cfg.get('closed_days', [])); s.run_id = None
    def now(s): return s.fixed_now or dt.datetime.now()
    def event(s, name, detail='', file_id=None): s.db.execute('INSERT INTO events(at,run_id,file_id,event,detail) VALUES(?,?,?,?,?)', (iso(s.now()), s.run_id, file_id, name, detail))

    # ------------------------------------------------------------ one run at a time
    def lock(s):
        p = s.logs / 'intake.lock'
        try: fd = os.open(p, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
        except FileExistsError:
            age = time.time() - p.stat().st_mtime
            if age < s.cfg['lock_minutes'] * 60: raise Problem(f'Another intake run is active (started {int(age // 60)} min ago). Nothing was done.')
            os.replace(p, s.logs / 'intake.lock.old'); fd = os.open(p, os.O_CREAT | os.O_EXCL | os.O_WRONLY); s.event('OLD LOCK CLEARED', f'{int(age // 60)} min old')
        os.write(fd, str(os.getpid()).encode()); os.close(fd)
    def unlock(s):
        p = s.logs / 'intake.lock'
        try: os.unlink(p)
        except PermissionError: os.replace(p, s.logs / 'intake.lock.old')                    # some shared folders do not allow deleting
        except FileNotFoundError: pass

    # ------------------------------------------------------------ calendar
    def due(s, f, d):
        w = f['frequency']
        if f.get('starts_on') and d.isoformat() < f['starts_on']: return False                       # a file that joined later is not missing before its first day
        if w == 'daily': return True
        if w == 'working_days': return d.weekday() != 6 and d.isoformat() not in s.closed
        if w.startswith('weekly:'): return d.weekday() == ['MON', 'TUE', 'WED', 'THU', 'FRI', 'SAT', 'SUN'].index(w[7:])
        if w == 'monthly:FIRST': return d.day == 1
        if w == 'monthly:LAST': return (d + dt.timedelta(days=1)).day == 1
        raise Problem(f"Unknown frequency {w}")
    def deadline(s, f, d):
        """The last good moment for a file of day d: the next morning, or some days later for the month-end file."""
        return dt.datetime.fromisoformat(f"{d + dt.timedelta(days=1 + f.get('due_after_days', 0))}T{f['expected_by']}")

    # ------------------------------------------------------------ reading
    def read(s, f, path):
        """Returns {sheet: (header, rows)}, info, notes. Raises Problem if the file cannot be read."""
        notes = []
        if f['type'] == 'xlsx':
            try: import openpyxl
            except ImportError: raise SystemExit('openpyxl is missing. Run: python3 -m pip install openpyxl')
            try: wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            except Exception as e: raise Problem(f'Excel file cannot be opened; it may be damaged or only partly downloaded ({type(e).__name__})')
            out, info = {}, {}
            try:
                if 'export_info' in wb.sheetnames: info = {cell(r[0]): cell(r[1]) for r in wb['export_info'].iter_rows(values_only=True) if r and len(r) > 1 and r[0] is not None}
                for sh in f['sheets']:
                    if sh not in wb.sheetnames: raise Problem(f"Sheet '{sh}' is missing. Sheets found: {', '.join(wb.sheetnames)}")
                    it = wb[sh].iter_rows(values_only=True); hd = [cell(x) for x in next(it, [])]
                    while hd and hd[-1] == '': hd.pop()
                    out[sh] = (hd, [list(r[:len(hd)]) for r in it if any(x is not None for x in r)])
            finally: wb.close()
            return out, info, notes
        raw = Path(path).read_bytes()
        if b'\x00' in raw[:4096]: raise Problem('This is not a text CSV file')
        for enc in ('utf-8-sig', 'cp1252'):
            try: text = raw.decode(enc); break
            except UnicodeDecodeError: continue
        else: raise Problem('Text encoding cannot be read')
        if enc != 'utf-8-sig': notes.append('Text uses an older Windows encoding')
        first = text.split('\n', 1)[0]; sep = max(',;\t', key=first.count)
        if sep != ',': notes.append('Columns are separated by ' + {';': 'semicolons', '\t': 'tabs'}[sep])
        rows = [r for r in csv.reader(io.StringIO(text), delimiter=sep) if r]
        if not rows: raise Problem('File is empty')
        hd = [h.strip() for h in rows[0]]; bad = [i for i, r in enumerate(rows[1:], 2) if len(r) != len(hd)]
        if bad: raise Problem(f'{len(bad)} row(s) have the wrong number of columns, first at line {bad[0]}. The download may have been cut off')
        if not text.endswith(('\n', '\r')): notes.append('Last line has no line ending')
        return {'data': (hd, rows[1:])}, {}, notes

    def examine(s, f, path, name, today):
        """Returns dict(day, rows, content_id, reject[], hold[], notes[])."""
        r = dict(day=None, rows=None, content_id=None, reject=[], hold=[], notes=[])
        size = path.stat().st_size
        if size == 0: r['reject'].append('File is empty'); return r
        if size > s.cfg['max_file_mb'] * 1024 * 1024: r['reject'].append(f"File is larger than {s.cfg['max_file_mb']} MB"); return r
        try: data, info, notes = s.read(f, path)
        except Problem as e: r['reject'].append(str(e)); return r
        r['notes'] += notes; h = hashlib.sha256(); total = 0; days = []; few = []
        for sh, spec in f['sheets'].items():
            hd, rows = data[sh]; where = f"Sheet '{sh}': " if f['type'] == 'xlsx' else ''
            miss = [c for c in spec['columns'] if c not in hd]; extra = [c for c in hd if c and c not in spec['columns']]
            if len(set(hd)) != len(hd): r['reject'].append(where + 'a column name appears twice')
            if miss:
                tips = [f"{m} (maybe renamed to {t[0]})" if (t := difflib.get_close_matches(m, extra, 1, .6)) else m for m in miss]; r['reject'].append(where + 'missing column(s): ' + ', '.join(tips))
            elif extra: r['notes'].append(where + 'new column(s): ' + ', '.join(extra))
            if f"rows_{sh}" in info and info[f'rows_{sh}'] != str(len(rows)): r['reject'].append(f"{where}the export says {info[f'rows_{sh}']} rows but the file has {len(rows)}")
            if len(rows) < spec.get('min_rows', 1): few.append(f"{where}only {len(rows)} rows; at least {spec.get('min_rows', 1)} expected")
            total += len(rows); h.update((sh + '|' + '|'.join(hd)).encode())
            for q in rows: h.update(('\n' + '|'.join(cell(x) for x in q)).encode())
            c = spec.get('date_column')
            if c and c in hd:
                i = hd.index(c); v = [q[i] for q in rows if q[i] not in (None, '')]; dd = [day_of(x) for x in v]
                odd = sum(x is None for x in dd)
                if odd > len(dd) * .05: r['hold'].append(f'{where}{odd} of {len(dd)} dates in {c} cannot be read')
                elif odd: r['notes'].append(f'{where}{odd} date(s) in {c} cannot be read; stage 3 will hold those rows')
                days.append((where, c, [(d, clock_of(x)) for d, x in zip(dd, v) if d]))
        r['rows'] = total; r['content_id'] = h.hexdigest()
        how = f['day_from']
        if f['holds_days'] == 1: r['hold'] += few; few = []
        if how == 'info':
            r['day'] = day_of(info.get('export_for'))
            if not r['day']: r['reject'].append("No 'export_for' date in the export_info sheet"); return r
            if info.get('plant_id') and info['plant_id'] != s.cfg['plant_id']: r['reject'].append(f"File is for plant {info['plant_id']}, not {s.cfg['plant_id']}")
        elif how == 'name':
            m = re.search(r'(\d{4}-\d{2}-\d{2})', name); r['day'] = day_of(m.group(1)) if m else None
            if not r['day']: r['reject'].append('No valid date in the file name'); return r
        elif days and days[0][2]: r['day'] = Counter(d for d, _ in days[0][2]).most_common(1)[0][0]
        else:
            if not r['reject']: r['reject'].append('The day of the data cannot be found')
            return r
        for where, c, ok in days:                                                                       # one mistyped date is a row problem for stage 3; many wrong dates are a wrong file
            late = sorted(d for d, _ in ok if d > r['day']); other = sorted({d for d, _ in ok if d != r['day']}); n = sum(d != r['day'] for d, _ in ok)
            if len(late) > len(ok) * .05: r['reject'].append(f"{where}holds data dated {late[-1]}, after its own day {r['day']}")
            elif late: r['notes'].append(f"{where}{len(late)} row(s) dated after {r['day']}; stage 3 will hold them")
            if f['holds_days'] == 1 and how != 'data' and ok and Counter(d for d, _ in ok).most_common(1)[0][0] != r['day']: r['reject'].append(f"File name says {r['day']} but the data is for {Counter(d for d, _ in ok).most_common(1)[0][0]}")
            elif f['holds_days'] == 1 and n > len(ok) * .05 and not late: r['hold'].append(f'Should hold one day but also has {other[0]} to {other[-1]}')
            elif f['holds_days'] == 1 and n and not late: r['notes'].append(f"{n} row(s) are from days before {r['day']}")
            last = max((h for d, h in ok if d == r['day'] and h), default=None)
            if f.get('covers_to') and last and last < f['covers_to']: r['hold'].append(f"Readings stop at {last}; expected until at least {f['covers_to']}")
        if r['day'] > today + dt.timedelta(days=f.get('early_days', 0)): r['reject'].append(f"Data day {r['day']} is in the future")
        elif (today - r['day']).days > s.cfg['max_age_days']: r['hold'].append(f"Data is {(today - r['day']).days} days old")
        old = [q[0] for q in s.db.execute("SELECT row_count FROM files WHERE source=? AND status='ACCEPTED' ORDER BY data_day DESC LIMIT 7", (f['name'],))]
        span = [r['day'] - dt.timedelta(days=i) for i in range(f['holds_days'])]; usual = [d for d in span if d.weekday() != 6]; shut = [d for d in usual if d.isoformat() in s.closed]; work = 1 - len(shut) / len(usual) if f['holds_days'] > 1 and usual else 1      # in a shutdown the plant books little, so fewer rows are right
        if few and work <= .5: r['notes'] += [f'{x}; the plant was closed on {len(shut)} of these days' for x in few]
        else: r['hold'] += few
        if len(old) >= 3 and not r['hold'] and total < statistics.median(old) * f.get('min_share', .5) * work: r['hold'].append(f'Only {total} rows; recent files had about {int(statistics.median(old))}')
        return r

    def waiting_files(s):
        """Oldest first, so the newest version of a day always wins."""
        out = []
        for p in s.landing.rglob('*'):
            try: out.append((p.lstat().st_mtime_ns, p.name, p))
            except FileNotFoundError: pass
        return [x[2] for x in sorted(out, key=lambda x: x[:2])]

    # ------------------------------------------------------------ one file
    def take(s, f, path, today, count):
        st1 = path.stat(); age = (s.now() - dt.datetime.fromtimestamp(st1.st_mtime)).total_seconds()
        if 0 <= age < s.cfg['settle_seconds']: count['waiting'] += 1; s.event('WAITING', f'{path.name}: changed {int(age)} s ago, may still be downloading'); return
        tmp = s.staging / (uuid.uuid4().hex + path.suffix); shutil.copyfile(path, tmp); st2 = path.stat()
        try:
            if (st1.st_size, st1.st_mtime_ns) != (st2.st_size, st2.st_mtime_ns): count['waiting'] += 1; s.event('WAITING', f'{path.name}: changed while it was being copied'); return
            digest = sha(tmp)
            if s.db.execute('SELECT 1 FROM files WHERE source=? AND sha256=? LIMIT 1', (f['name'], digest)).fetchone(): count['seen'] += 1; return
            r = s.examine(f, tmp, path.name, today); 
            if r['day'] == today + dt.timedelta(days=1) and not f.get('early_days'): count['not_finished'] += 1; s.event('DAY NOT FINISHED', f"{path.name} is for {r['day']}; it will be taken in after midnight"); return
            status = 'REJECTED' if r['reject'] else None; notes = r['notes']; day = r['day'].isoformat() if r['day'] else None
            if not status:
                twin = s.db.execute("SELECT file_id, file_name FROM files WHERE source=? AND content_id=? AND data_day=? AND status IN ('ACCEPTED','HELD') LIMIT 1", (f['name'], r['content_id'], day)).fetchone()
                if twin: status = 'DUPLICATE'; notes = [f"Same data as file {twin['file_id']} ({twin['file_name']})"]
                else:
                    newer = s.db.execute("SELECT file_id FROM files WHERE source=? AND data_day=? AND status='ACCEPTED' AND next_step='READY FOR CHECK' AND file_modified_at>?", (f['name'], day, iso(dt.datetime.fromtimestamp(st1.st_mtime)))).fetchone()
                    if newer: r['hold'].append(f'Older than file {newer[0]}, which is already in for this day')
                    status = 'HELD' if r['hold'] else 'ACCEPTED'
            cur = s.db.execute('INSERT INTO files(run_id,received_at,source,file_name,size_bytes,file_modified_at,sha256,content_id,data_day,row_count,status,reasons,notes) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)', (s.run_id, iso(s.now()), f['name'], path.name, st1.st_size, iso(dt.datetime.fromtimestamp(st1.st_mtime)), digest, r['content_id'], day, r['rows'], status, json.dumps(r['reject'] + r['hold']), json.dumps(notes))); fid = cur.lastrowid
            if status == 'ACCEPTED': s.store(fid, tmp)
            elif status in ('HELD', 'REJECTED'):
                q = s.quar / status.lower(); q.mkdir(exist_ok=True); dst = q / f'{fid:05d}__{path.name}'; os.replace(tmp, dst); s.db.execute('UPDATE files SET stored_path=? WHERE file_id=?', (dst.relative_to(s.home).as_posix(), fid))
                (q / f'{fid:05d}__why.txt').write_text(f"File {fid}: {path.name}\nStatus: {status}\n\n" + '\n'.join('- ' + x for x in r['reject'] + r['hold']) + ('\n\nTo use it anyway: python3 code/intake.py approve %d --by "Your name" --reason "Why"\n' % fid if status == 'HELD' else '\n\nAsk the source to send it again.\n'), encoding='utf-8')
            s.event(status, f'{path.name}: ' + ('; '.join(r['reject'] + r['hold'] + notes) or 'all file checks passed'), fid); count[status.lower()] += 1; s.db.commit()
        finally:
            if tmp.exists():
                try: tmp.unlink()
                except PermissionError: pass

    def store(s, fid, tmp):
        """Copy, prove the copy, make it read-only, then record it. Never overwrites."""
        x = s.db.execute('SELECT * FROM files WHERE file_id=?', (fid,)).fetchone(); d = dt.date.fromisoformat(x['data_day']); v = 1 + s.db.execute("SELECT COALESCE(MAX(version),0) FROM files WHERE source=? AND data_day=?", (x['source'], x['data_day'])).fetchone()[0]
        folder = s.raw / x['source'] / f'{d:%Y}' / f'{d:%m}'; folder.mkdir(parents=True, exist_ok=True); dst = folder / f"{x['source']}__{d}__v{v}__{x['sha256'][:8]}{Path(x['file_name']).suffix.lower()}"
        if dst.exists():
            if sha(dst) != x['sha256']: raise RuntimeError(f'{dst} exists with other content')
        else: os.replace(tmp, dst)
        if sha(dst) != x['sha256']: raise RuntimeError('Raw copy does not match the original')
        os.chmod(dst, stat.S_IRUSR | stat.S_IRGRP | stat.S_IROTH)
        old = s.db.execute("SELECT file_id FROM files WHERE source=? AND data_day=? AND status='ACCEPTED' AND file_id<>?", (x['source'], x['data_day'], fid)).fetchall()
        note = json.loads(x['notes'] or '[]') + ([f'Correction: replaces version {v - 1}'] if old else [])
        s.db.execute("UPDATE files SET next_step='REPLACED BY NEWER VERSION' WHERE source=? AND data_day=? AND status='ACCEPTED' AND file_id<>?", (x['source'], x['data_day'], fid))
        s.db.execute("UPDATE files SET status='ACCEPTED', version=?, stored_path=?, next_step='READY FOR CHECK', notes=? WHERE file_id=?", (v, dst.relative_to(s.home).as_posix(), json.dumps(note), fid))

    # ------------------------------------------------------------ what should have come
    def account(s, today):
        out = []; first = dt.date.fromisoformat(s.cfg['first_day'])
        for f in s.cfg['sources']:
            d = first
            while d <= today:
                if s.due(f, d):
                    k = d.isoformat(); rows = s.db.execute('SELECT * FROM files WHERE source=? AND data_day=? ORDER BY file_id DESC', (f['name'], k)).fetchall(); got = {x['status']: x for x in reversed(rows)}; fid, note = None, ''
                    if 'ACCEPTED' in got: x = got['ACCEPTED']; fid = x['file_id']; late = (dt.datetime.fromisoformat(x['received_at']).date() - d).days - 1 - f.get('due_after_days', 0); state = 'RECEIVED LATE' if late > 0 else 'RECEIVED'; note = f'{late} day(s) late' if late > 0 else ''
                    elif 'HELD' in got: fid = got['HELD']['file_id']; state = 'HELD'; note = '; '.join(json.loads(got['HELD']['reasons']))
                    else:
                        cover = None if f['holds_days'] == 1 else s.db.execute("SELECT file_id, data_day FROM files WHERE source=? AND status='ACCEPTED' AND data_day>? AND data_day<=? ORDER BY data_day LIMIT 1", (f['name'], k, (d + dt.timedelta(days=f['holds_days'] - 1)).isoformat())).fetchone()
                        if cover: state = 'COVERED'; fid = cover['file_id']; note = f"File for {cover['data_day']} also holds this day"
                        elif 'REJECTED' in got: fid = got['REJECTED']['file_id']; state = 'NOT USABLE'; note = '; '.join(json.loads(got['REJECTED']['reasons']))
                        elif s.now() < s.deadline(f, d): state = 'NOT DUE YET'; note = f"Expected by {f['expected_by']}" + (f" on {s.deadline(f, d).date()}" if f.get('due_after_days') else '')
                        else:
                            state = 'MISSING'; lastf = s.db.execute("SELECT MAX(data_day) FROM files WHERE source=? AND status='ACCEPTED' AND data_day<?", (f['name'], k)).fetchone()[0]; same = r'\d{4}' not in f['pattern'] and any(re.fullmatch(f['pattern'], p.name, re.I) for p in s.landing.rglob('*')); note = f'The file was not replaced; it still holds {lastf}. The export probably did not run' if lastf and same else f'No file arrived; latest good file is for {lastf}' if lastf else 'No file arrived'
                            bad = s.db.execute("SELECT file_id, reasons FROM files WHERE source=? AND status='REJECTED' AND data_day IS NULL AND substr(received_at,1,10)=?", (f['name'], (d + dt.timedelta(days=1)).isoformat())).fetchone()
                            if bad: state = 'NOT USABLE'; fid = bad['file_id']; note = '; '.join(json.loads(bad['reasons']))
                    if 'ACCEPTED' in got and got['ACCEPTED']['next_step'] in ('CHECK FAILED', 'CHECK STOPPED'): state = 'CHECK FAILED'; note = 'The file arrived, but the data check ' + ('stopped a whole table because too many rows are wrong' if got['ACCEPTED']['next_step'] == 'CHECK STOPPED' else 'could not read it')
                    prev = s.db.execute('SELECT state FROM source_days WHERE source=? AND data_day=?', (f['name'], k)).fetchone()
                    if not prev or prev['state'] != state: s.event('DAY ' + state, f"{f['name']} {k} {note}", fid)
                    s.db.execute('INSERT INTO source_days VALUES(?,?,?,?,?,?) ON CONFLICT(source,data_day) DO UPDATE SET state=excluded.state,file_id=excluded.file_id,note=excluded.note,updated_at=excluded.updated_at', (f['name'], k, state, fid, note, iso(s.now())))
                    if state in OPEN_STATES: out.append(dict(source=f['name'], day=k, state=state, file_id=fid, critical=bool(f.get('critical')), new=not prev or prev['state'] != state, note=note, action={'MISSING': 'Ask the source to send this day again' if f['holds_days'] == 1 else 'The next file will also hold this day; check that it arrives', 'HELD': f'Check the file, then approve {fid} or discard {fid}', 'NOT USABLE': 'Ask the source to send it again', 'CHECK FAILED': 'Open logs/latest_check_report.md, then ask the source what changed'}[state]))
                d += dt.timedelta(days=1)
        return out

    # ------------------------------------------------------------ a run
    def run(s, post=True):
        s.run_id = f"{s.now():%Y%m%dT%H%M%S}-{uuid.uuid4().hex[:6]}"; today = s.now().date() - dt.timedelta(days=1); s.lock(); t0 = time.time(); c = dict(accepted=0, held=0, rejected=0, duplicate=0, waiting=0, seen=0, unknown=0, errors=0, not_finished=0)
        try:
            s.db.execute('INSERT INTO runs(run_id,started_at,business_day,result) VALUES(?,?,?,?)', (s.run_id, iso(s.now()), today.isoformat(), 'RUNNING')); s.db.commit()
            if s.db.execute("UPDATE runs SET result='INTERRUPTED', message='Stopped before it finished' WHERE result='RUNNING' AND run_id<>?", (s.run_id,)).rowcount: s.event('EARLIER RUN WAS INTERRUPTED')
            for q in s.staging.iterdir():
                try: q.unlink()
                except PermissionError: pass
            if shutil.disk_usage(s.raw).free < s.cfg['min_free_mb'] * 1024 * 1024: raise RuntimeError('Not enough free disk space')
            for p in s.waiting_files():
                if p.is_symlink() or not p.is_file() or any(re.search(x, p.name, re.I) for x in s.cfg['ignore']): continue
                f = next((f for f in s.cfg['sources'] if re.fullmatch(f['pattern'], p.name, re.I)), None)
                if not f:
                    c['unknown'] += 1
                    if not s.db.execute("SELECT 1 FROM events WHERE event='UNKNOWN FILE' AND detail=?", (p.name,)).fetchone(): s.event('UNKNOWN FILE', p.name)
                    continue
                try: s.take(f, p, today, c)
                except FileNotFoundError: s.db.rollback(); c['waiting'] += 1; s.event('WAITING', f'{p.name}: disappeared while being read')
                except Exception as e: s.db.rollback(); c['errors'] += 1; s.event('FILE ERROR', f'{p.name}: {type(e).__name__}: {e}')      # one bad file must not stop the others
                s.db.commit()
            probs = s.account(today); bad = s.db.execute("SELECT event, detail FROM events WHERE event IN ('LOADED','LOAD FAILED') ORDER BY event_id DESC LIMIT 1").fetchone()
            if bad and bad['event'] == 'LOAD FAILED': probs.append(dict(source='master_database', day=today.isoformat(), state='LOAD FAILED', file_id=None, critical=True, new=True, note=bad['detail'], action='Nothing was loaded. Open logs/schedule_output.txt'))
            slow = [f['name'] for f in s.cfg['sources'] if f.get('due_after_days')]; early = s.db.execute(f"SELECT COUNT(*) FROM source_days WHERE data_day=? AND state='NOT DUE YET' AND source NOT IN ({','.join('?' * len(slow))})", (today.isoformat(), *slow)).fetchone()[0]; result = 'FAILED' if c['errors'] else 'ATTENTION' if probs or c['waiting'] or c['unknown'] else 'WAITING' if early else 'OK'; msg = 'All expected files are in' if result == 'OK' else f'{early} file(s) not due yet, no problems so far' if result == 'WAITING' else f"{len(probs)} open problem(s)" + (f', {early} not due yet' if early else '') + (f", {c['waiting']} still downloading" if c['waiting'] else '') + (f", {c['unknown']} unknown file(s)" if c['unknown'] else '') + (f", {c['errors']} file(s) could not be handled" if c['errors'] else '')
        except Exception as e:
            s.db.rollback(); probs, result, msg = [], 'FAILED', f'{type(e).__name__}: {e}'; s.db.execute('INSERT OR IGNORE INTO runs(run_id,started_at,business_day) VALUES(?,?,?)', (s.run_id, iso(s.now()), today.isoformat())); s.event('RUN FAILED', msg)
        s.db.execute('UPDATE runs SET finished_at=?,result=?,accepted=?,held=?,rejected=?,duplicates=?,waiting=?,open_problems=?,message=? WHERE run_id=?', (iso(s.now()), result, c['accepted'], c['held'], c['rejected'], c['duplicate'], c['waiting'], len(probs), msg, s.run_id)); s.db.commit()
        due = [f['name'] for f in s.cfg['sources'] if s.due(f, today) and not f.get('due_after_days')]; good = s.db.execute(f"SELECT COUNT(*) FROM source_days WHERE data_day=? AND state IN ('RECEIVED','RECEIVED LATE','CHECK FAILED') AND source IN ({','.join('?' * len(due))})", (today.isoformat(), *due)).fetchone()[0]
        rep = dict(report_version=1, plant_id=s.cfg['plant_id'], run_id=s.run_id, run_at=iso(s.now()), business_day=today.isoformat(), result=result, message=msg, files_expected=len(due), files_received=good, **{k: c[k] for k in ('accepted', 'held', 'rejected', 'duplicate', 'waiting', 'unknown', 'errors')}, new_problems=sum(p['new'] for p in probs), problems=(probs + s.questions(today))[:50], seconds=round(time.time() - t0, 1))
        s.write_report(rep); s.db.execute('INSERT OR REPLACE INTO outbox(run_id,payload) VALUES(?,?)', (s.run_id, json.dumps(rep))); s.db.commit()
        if post: s.send()
        s.unlock(); return rep

    def questions(s, today):
        """Rows that wait for a person, and an MIS file that could not be made. The morning email reminds you of them. Only the number is sent."""
        out = []
        for f, name in (('status.json', 'MIS'), ('finance_status.json', 'FINANCE'), ('esg_status.json', 'SAFETY AND ESG'), ('dept_status.json', 'DEPARTMENT'), ('plan_status.json', 'PLANNING'), ('aop_status.json', 'ANNUAL PLAN'), ('summary_status.json', 'SUMMARY'), ('review_status.json', 'REVIEW'), ('audit_status.json', 'AUDIT'), ('powerbi_status.json', 'POWER BI'), ('ask_status.json', 'ASSISTANT')):
            try: m = json.loads((s.home / {'REVIEW': '8_reviews', 'AUDIT': '9_audit', 'POWER BI': '10_powerbi', 'ASSISTANT': '11_ask'}.get(name, '7_mis') / f).read_text(encoding='utf-8'))
            except (OSError, ValueError): continue
            if m.get('result') in ('FAILED', 'CHECK FAILED'): out.append(dict(source=name.lower() + '_workbook', day=today.isoformat(), state=name + ' ' + m['result'], file_id=None, critical=False, new=False, note=f'The {name} ' + ('data' if name == 'ASSISTANT' else 'workbook') + (' could not be made; the old one is still there' if m['result'] == 'FAILED' else ' was made, but its totals do not agree'), action='Run python3 code/' + {'MIS': 'mis.py', 'FINANCE': 'finance.py', 'SAFETY AND ESG': 'esg.py', 'PLANNING': 'plan.py', 'ANNUAL PLAN': 'aop.py', 'SUMMARY': 'summary.py', 'REVIEW': 'review.py', 'AUDIT': 'audit.py', 'POWER BI': 'powerbi.py', 'ASSISTANT': 'ask_data.py'}[name] + ' run and read the message'))
        p = s.home / '3_checked' / 'checked.db'
        if not p.exists(): return out
        try:
            q = sqlite3.connect(f'file:{p}?mode=ro', uri=True); n = q.execute("SELECT COUNT(*) FROM _problems WHERE status='OPEN' AND effect='ROW HELD'").fetchone()[0]; q.close()
        except sqlite3.Error: return out
        return out + ([dict(source='held_rows', day=today.isoformat(), state='WAITING FOR YOU', file_id=None, critical=False, new=False, note=f'{n} row(s) need your decision', action='Open 4_decisions/problems_to_decide.xlsx, fill in the yellow boxes and save it')] if n else [])

    def write_report(s, r):
        (s.logs / 'reports' / f"{r['run_id']}.json").write_text(json.dumps(r, indent=1), encoding='utf-8'); L = [f"# Intake report for {r['business_day']}", '', f"**{r['result']}**: {r['message']}", '', f"Run at {r['run_at']}. {r['files_received']} of {r['files_expected']} files due are in.", '', '| Accepted | Held | Rejected | Duplicate | Still downloading | Unknown |', '|---|---|---|---|---|---|', f"| {r['accepted']} | {r['held']} | {r['rejected']} | {r['duplicate']} | {r['waiting']} | {r['unknown']} |"]
        if r['problems']: L += ['', '## Open problems', '', '| Source | Day | State | Why | What to do |', '|---|---|---|---|---|'] + [f"| {p['source']}{' (critical)' if p['critical'] else ''} | {p['day']} | {p['state']} | {p['note']} | {p['action']} |" for p in r['problems']]
        (s.logs / 'latest_report.md').write_text('\n'.join(L) + '\n', encoding='utf-8')

    def send(s):
        """Report to n8n: counts, dates, file states and reasons only. No plant values or employee numbers. Signed on this computer, so n8n can refuse reports from anyone else. Unsent reports are kept and retried."""
        loc = s.home / 'settings' / 'local.json'; mine = json.loads(loc.read_text(encoding='utf-8')) if loc.exists() else {}; url = os.environ.get('PLANT_N8N_URL') or mine.get('n8n_url'); key = s.home / 'settings' / 'signing_key.pem'
        if not url: return
        if not key.exists(): s.event('REPORT NOT SENT', 'settings/signing_key.pem is missing'); s.db.commit(); return
        if not url.startswith('https://'): s.event('REPORT NOT SENT', 'address must start with https://'); s.db.commit(); return
        for x in s.db.execute('SELECT * FROM outbox ORDER BY run_id').fetchall():
            try:
                sig = subprocess.run(['openssl', 'dgst', '-sha256', '-sign', str(key)], input=x['payload'].encode(), capture_output=True, check=True, timeout=20).stdout
                q = urllib.request.Request(url, data=json.dumps({'payload': x['payload'], 'signature': base64.b64encode(sig).decode()}).encode(), headers={'Content-Type': 'application/json', 'User-Agent': 'plant-intake/' + VERSION}, method='POST')
                with urllib.request.urlopen(q, timeout=15) as a:
                    if a.status >= 300: raise OSError(f'status {a.status}')
                    b = json.loads(a.read(20000) or b'{}')                                  # Google answers 200 even when it refuses, so the words count
                    if b.get('saved') is not True: raise OSError('refused: ' + '; '.join(map(str, b.get('errors', ['no reason given']))))
                s.db.execute('DELETE FROM outbox WHERE run_id=?', (x['run_id'],)); s.db.execute('UPDATE runs SET sent_to_n8n=1 WHERE run_id=?', (x['run_id'],)); s.event('REPORT SENT', x['run_id'])
            except Exception as e: s.db.execute('UPDATE outbox SET tries=tries+1,last_error=? WHERE run_id=?', (str(e)[:200], x['run_id'])); s.event('REPORT NOT SENT', str(e)[:200]); break
        s.db.commit()

    # ------------------------------------------------------------ people decide on held files
    def decide(s, fid, ok, by, reason):
        if not (by or '').strip() or len((reason or '').strip()) < 5: raise Problem('A name and a real reason are needed')
        s.lock()
        try:
            x = s.db.execute('SELECT * FROM files WHERE file_id=?', (fid,)).fetchone()
            if not x or x['status'] != 'HELD': raise Problem(f'File {fid} is not waiting for a decision')
            newer = s.db.execute("SELECT file_id FROM files WHERE source=? AND data_day=? AND status='ACCEPTED' AND file_id>?", (x['source'], x['data_day'], fid)).fetchone()
            if ok and newer: raise Problem(f'File {newer[0]} arrived later for the same day and is already in. Discard this one')
            src = s.home / x['stored_path']
            if sha(src) != x['sha256']: raise Problem('The held file was changed after it arrived. Ask the source to send it again')
            if ok: tmp = s.staging / (uuid.uuid4().hex + src.suffix); shutil.copyfile(src, tmp); s.store(fid, tmp)
            else: s.db.execute("UPDATE files SET status='REJECTED' WHERE file_id=?", (fid,))
            s.db.execute('UPDATE files SET decided_by=?,decided_at=?,decision_reason=? WHERE file_id=?', (by.strip(), iso(s.now()), reason.strip(), fid)); s.event('APPROVED' if ok else 'DISCARDED', f'by {by.strip()}: {reason.strip()}', fid); s.account(s.now().date() - dt.timedelta(days=1)); s.db.commit()
        except BaseException: s.db.rollback(); raise
        finally: s.unlock()

    def recheck(s, fid):
        s.lock()
        try:
            x = s.db.execute('SELECT * FROM files WHERE file_id=?', (fid,)).fetchone()
            if not x or x['status'] != 'REJECTED' or x['decided_by']: raise Problem(f'File {fid} was not rejected by a check')
            f = next(f for f in s.cfg['sources'] if f['name'] == x['source']); src = s.home / x['stored_path']
            if sha(src) != x['sha256']: raise Problem('The kept copy was changed')
            r = s.examine(f, src, x['file_name'], s.now().date() - dt.timedelta(days=1)); why = r['reject'] + r['hold']
            if r['day'] and s.db.execute("SELECT 1 FROM files WHERE source=? AND data_day=? AND status='ACCEPTED'", (f['name'], r['day'].isoformat())).fetchone(): why.append('A good file for this day is already in')
            if why: raise Problem('Still not usable: ' + '; '.join(why))
            tmp = s.staging / (uuid.uuid4().hex + src.suffix); shutil.copyfile(src, tmp); s.db.execute('UPDATE files SET data_day=?,row_count=?,content_id=?,reasons=?,notes=? WHERE file_id=?', (r['day'].isoformat(), r['rows'], r['content_id'], '[]', json.dumps(r['notes'] + ['Accepted on a second check']), fid)); s.store(fid, tmp); s.event('ACCEPTED ON RECHECK', x['file_name'], fid); s.account(s.now().date() - dt.timedelta(days=1)); s.db.commit()
        except BaseException: s.db.rollback(); raise
        finally: s.unlock()

    def verify(s):
        bad = []; known = set(); n = 0
        for x in s.db.execute("SELECT * FROM files WHERE status='ACCEPTED'"):
            n += 1; p = s.home / x['stored_path']; known.add(p.resolve())
            if not p.exists(): bad.append(f"MISSING  {x['stored_path']}")
            elif sha(p) != x['sha256']: bad.append(f"CHANGED  {x['stored_path']}")
        bad += [f'NOT IN LOG  {p.relative_to(s.home)}' for p in s.raw.rglob('*') if p.is_file() and '.staging' not in p.parts and p.name != '.DS_Store' and p.resolve() not in known]; return n, bad

def main(a=None):
    p = argparse.ArgumentParser(description='Intake of daily plant files'); p.add_argument('--home', default=str(HOME)); p.add_argument('--now', help='pretend time, for tests: 2026-12-09T07:00'); q = p.add_subparsers(dest='cmd', required=True); r = q.add_parser('run'); r.add_argument('--no-send', action='store_true'); q.add_parser('status'); q.add_parser('verify')
    k = q.add_parser('recheck'); k.add_argument('file_id', type=int)
    for n in ('approve', 'discard'): x = q.add_parser(n); x.add_argument('file_id', type=int); x.add_argument('--by', required=True); x.add_argument('--reason', required=True)
    a = p.parse_args(a); s = Intake(a.home, dt.datetime.fromisoformat(a.now) if a.now else None)
    try:
        if a.cmd == 'run':
            r = s.run(post=not a.no_send); print(f"{r['business_day']}  {r['result']}: {r['message']}  | received {r['files_received']} of {r['files_expected']}, accepted {r['accepted']}, held {r['held']}, rejected {r['rejected']}, duplicate {r['duplicate']}")
            for x in r['problems']: print(f"  {'NEW ' if x['new'] else ''}{x['state']}: {x['source']} {x['day']}. {x['note']}")
            return {'OK': 0, 'WAITING': 0, 'ATTENTION': 1}.get(r['result'], 2)
        if a.cmd == 'status': print((s.logs / 'latest_report.md').read_text(encoding='utf-8') if (s.logs / 'latest_report.md').exists() else 'No run yet'); return 0
        if a.cmd == 'verify': n, bad = s.verify(); print(f'{n} raw files checked, {len(bad)} problem(s)'); print('\n'.join(bad)); return 2 if bad else 0
        if a.cmd == 'recheck': s.recheck(a.file_id); print('Accepted'); return 0
        s.decide(a.file_id, a.cmd == 'approve', a.by, a.reason); print('Done'); return 0
    except Problem as e: print('Stopped:', e); return 2

if __name__ == '__main__': sys.exit(main())
