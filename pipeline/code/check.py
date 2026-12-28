#!/usr/bin/env python3
"""Stage 3, Python checks: look inside every accepted file and decide which rows can be trusted. No AI, no tokens.
Stage 4 works here too: a problem with an approved fix (settings/saved_fixes.json) or a decision (decide.py) is repaired, and the repaired row must pass every check again.

  python3 code/check.py learn --dataset dataset     once: learn normal ranges and known records from history
  python3 code/check.py run                         check every file the intake marked READY FOR CHECK
  python3 code/check.py status                      show the latest report
  python3 code/check.py explain 12                  show one problem with its original row

Good rows go to 3_checked/checked.db. A bad row is held; a bad sensor value is left blank, never guessed.
Raw files are never changed. Every rule is in settings/checks.json and every known cause in settings/known_problems.json.
"""
import argparse, ast, datetime as dt, json, re, sqlite3, statistics, sys, time
from collections import Counter, defaultdict
from pathlib import Path
import intake as I, fixes as X

HOLD, VALUE, FLAG, FIXED, DROPPED, FILE, WAIT = 'ROW HELD', 'VALUE NOT TRUSTED', 'FLAGGED', 'FORMAT FIXED', 'COPY DROPPED', 'FILE PROBLEM', 'WAITING'
SCHEMA = '''
CREATE TABLE IF NOT EXISTS _files(file_id INT PRIMARY KEY, source TEXT, data_day TEXT, checked_at TEXT, rows INT, good INT, flagged INT, held INT, values_blanked INT, copies_dropped INT, formats_fixed INT, score REAL, verdict TEXT);
CREATE TABLE IF NOT EXISTS _problems(problem_id INTEGER PRIMARY KEY AUTOINCREMENT, table_name TEXT, row_key TEXT, check_name TEXT, column_name TEXT, effect TEXT, value TEXT, expected TEXT, cause TEXT, prevent TEXT, owner TEXT, known INT, status TEXT, file_id INT, data_day TEXT, first_seen TEXT, last_seen TEXT, times_seen INT DEFAULT 1, last_file INT, row_json TEXT, UNIQUE(table_name, row_key, check_name, column_name));
CREATE INDEX IF NOT EXISTS _ix_p ON _problems(status, table_name, row_key);
CREATE TABLE IF NOT EXISTS _fixes(fix_id INTEGER PRIMARY KEY AUTOINCREMENT, file_id INT, table_name TEXT, row_key TEXT, column_name TEXT, before TEXT, after TEXT, rule TEXT);
CREATE TABLE IF NOT EXISTS _state(name TEXT PRIMARY KEY, value INT);
CREATE TABLE IF NOT EXISTS _removed(table_name TEXT, row_key TEXT, rev INT, PRIMARY KEY(table_name, row_key));
CREATE TABLE IF NOT EXISTS _history(table_name TEXT, row_key TEXT, row_json TEXT, PRIMARY KEY(table_name, row_key));
'''
# ---------------------------------------------------------------- reading one cell
SPACES = re.compile(r'[\u00a0\u2007\u202f\s]+')
def as_number(s):
    """Returns (value, rule used or None). Raises ValueError when the meaning is not certain."""
    t = s.replace('\u2212', '-').replace(' ', '')
    if re.fullmatch(r'[-+]?\d+(\.\d+)?([eE][-+]?\d+)?', t): return float(t), None if t == s else 'spaces removed from a number'
    if re.fullmatch(r'[-+]?\d{1,3}(,\d{3})+\.\d+', t) or re.fullmatch(r'[-+]?\d{1,3}(,\d{2,3})*,\d{3}\.\d+', t): return float(t.replace(',', '')), 'thousands commas removed'
    if re.fullmatch(r'[-+]?\d+,\d{1,2}', t): return float(t.replace(',', '.')), 'decimal comma changed to a point'
    raise ValueError('could mean two different numbers' if re.fullmatch(r'[-+]?\d{1,3}(,\d{3})+', t) else 'not a number')
def as_time(v, day):
    if isinstance(v, dt.datetime): return v, None
    if isinstance(v, dt.date): return dt.datetime(v.year, v.month, v.day), None
    s = str(v)
    for f in ('%Y-%m-%d %H:%M:%S', '%Y-%m-%d', '%Y-%m-%dT%H:%M:%S', '%Y-%m-%d %H:%M'):
        try: return dt.datetime.strptime(s, f), None if f[2] == '-' and 'T' not in f and s.count(':') != 1 else 'date written in the standard way'
        except ValueError: pass
    m = re.fullmatch(r'(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})(?: (\d{1,2}):(\d{2})(?::(\d{2}))?)?', s)
    if m:
        a, b, y, h, mi, se = (int(x or 0) for x in m.groups())
        if a > 12 >= b or a == b: return dt.datetime(y, b, a, h, mi, se), 'day/month/year date written in the standard way'
        raise ValueError('day and month cannot be told apart' if b <= 12 else 'month first, or not a date')
    raise ValueError('not a date')

# ---------------------------------------------------------------- safe rules from the settings file
SAFE = (ast.Expression, ast.BoolOp, ast.And, ast.Or, ast.UnaryOp, ast.Not, ast.USub, ast.BinOp, ast.Add, ast.Sub, ast.Mult, ast.Div, ast.Compare, ast.Eq, ast.NotEq, ast.Lt, ast.LtE, ast.Gt, ast.GtE, ast.In, ast.NotIn, ast.Name, ast.Load, ast.Constant, ast.Call, ast.Tuple, ast.IfExp)
FUNCS = {'near', 'hours', 'days', 'blank', 'ref', 'date', 'text', 'number', 'dispatched', 'abs', 'max', 'min', 'lab_ok'}
def compile_rule(text, columns):
    tree = ast.parse(text, mode='eval')
    for n in ast.walk(tree):
        if not isinstance(n, SAFE): raise SystemExit(f'Rule not allowed: {text}')
        if isinstance(n, ast.Name) and n.id not in columns and n.id not in FUNCS: raise SystemExit(f'Unknown name {n.id} in rule: {text}')
        if isinstance(n, ast.Call) and not (isinstance(n.func, ast.Name) and n.func.id in FUNCS): raise SystemExit(f'Rule not allowed: {text}')
    return compile(tree, '<rule>', 'eval')
def out(v):
    if isinstance(v, dt.datetime): return v.strftime('%Y-%m-%d %H:%M:%S')
    if isinstance(v, float) and v == int(v) and abs(v) < 1e15: return int(v)
    return v

class Checker:
    def __init__(s, home=I.HOME, now=None):
        s.i = I.Intake(home, now); s.home = s.i.home; s.fixed_now = now; read = lambda n: json.loads((s.home / 'settings' / n).read_text(encoding='utf-8')); s.t = read('checks.json')['tables']; s.known = (read('confirmed_causes.json')['problems'] if (s.home / 'settings' / 'confirmed_causes.json').exists() else []) + read('known_problems.json')['problems']
        s.source = {f['name']: f for f in s.i.cfg['sources']}; (s.home / '3_checked').mkdir(exist_ok=True); s.db = sqlite3.connect(s.home / '3_checked' / 'checked.db'); s.db.row_factory = sqlite3.Row; s.db.execute('PRAGMA journal_mode=TRUNCATE'); s.db.executescript(SCHEMA)
        for t, d in s.t.items():
            for c, k in d['columns'].items(): k.setdefault('type', 'text')
            kind = {'number': 'REAL', 'int': 'INTEGER', 'flag': 'INTEGER'}; s.db.execute(f"CREATE TABLE IF NOT EXISTS {t}(" + ','.join(f'"{c}" {kind.get(k["type"], "TEXT")}' for c, k in d['columns'].items()) + f', _file_id INT, _data_day TEXT, _flags TEXT, PRIMARY KEY("{d["key"]}"))')
            if '_rev' not in [q[1] for q in s.db.execute(f'PRAGMA table_info({t})')]: s.db.execute(f'ALTER TABLE {t} ADD COLUMN _rev INT DEFAULT 1')
            s.db.execute(f'CREATE INDEX IF NOT EXISTS _ix_{t}_rev ON {t}(_rev)')
            d['compiled'] = [(r, compile_rule(r['test'], d['columns'])) for r in d.get('rules', [])]
        p = s.home / 'settings' / 'learned.json'; s.learned = json.loads(p.read_text(encoding='utf-8')) if p.exists() else {}
        if 'last_day' not in [q[1] for q in s.db.execute('PRAGMA table_info(_problems)')]: s.db.execute('ALTER TABLE _problems ADD COLUMN last_day TEXT'); s.db.execute('UPDATE _problems SET last_day=data_day')
        s.fix = X.Fixes(s.home, s.t); s.mem = None; s.building = False
    def now(s): return s.fixed_now or dt.datetime.now()

    # ------------------------------------------------------------ history
    def memory(s):
        """Known records: history plus every good row so far."""
        if s.mem is None:
            s.mem = defaultdict(dict)
            for r in s.db.execute('SELECT * FROM _history'): s.mem[r['table_name']][r['row_key']] = json.loads(r['row_json'])
            for t, d in s.t.items():
                if d.get('remember'):
                    for r in s.db.execute(f'SELECT * FROM {t}'): s.mem[t][str(r[d['key']])] = {c: r[c] for c in d['columns']}
            s.shipped = defaultdict(dict)
            for k, r in s.mem['dispatches'].items(): s.shipped[r['batch_id']][k] = r['cartons'] or 0
        return s.mem
    def learn(s, dataset, before):
        import deliver_day as D
        src = D.Source(dataset, s.home); day = before - dt.timedelta(days=1); s.db.execute('DELETE FROM _history'); bands = {}
        names = {'data': None}; first = {'scada_equipment': 'sensor_readings_15min', 'scada_rooms': 'environmental_monitoring', 'utilities': 'utility_consumption', 'hr_attendance': 'shift_attendance'}
        for f in s.i.cfg['sources']:
            if f['frequency'].startswith('monthly'): continue                                           # finance files have nothing to learn from
            for sh, spec in f['sheets'].items():
                t = first.get(f['name'], sh)
                if f.get('starts_on') and t not in src.files: continue                                   # joined later; load.py extend brings its history
                d = s.t[t]; x = src.cut(t, spec, day, 5000); rows = x.to_dict('records')
                if d.get('remember'):
                    ty = {c: k['type'] for c, k in d['columns'].items()}
                    s.db.executemany('INSERT OR REPLACE INTO _history VALUES(?,?,?)', [(t, r[d['key']], json.dumps({c: None if v == '' else (float(v) if ty[c] in ('number', 'int', 'flag') else v) for c, v in r.items()})) for r in rows])
                b = d.get('band')
                if b:
                    g = defaultdict(lambda: defaultdict(list))
                    for r in rows:
                        k = '|'.join(str(r[c]) for c in b['by'])
                        for c in b['columns']:
                            if r[c] != '': g[k][c].append(abs(float(r[c])))
                    bands[t] = {}
                    for k, cs in g.items():
                        bands[t][k] = {}
                        for c, v in cs.items():
                            v.sort(); n = len(v)
                            if n < b.get('least', 20): continue
                            lo, hi = v[int(n * .002)], v[min(n - 1, int(n * .998))]; w = max(hi - lo, abs(hi) * .02); bands[t][k][c] = [round(max(0, lo - w * .5), 4), round(hi + w * .5, 4), round(v[n // 2], 4)]
        (s.home / 'settings' / 'learned.json').write_text(json.dumps({'learned_up_to': day.isoformat(), 'bands': bands}, indent=1), encoding='utf-8'); s.db.commit(); s.mem = None; s.learned = {'bands': bands}
        return s.db.execute('SELECT COUNT(*) FROM _history').fetchone()[0], sum(len(b) for b in bands.values())

    # ------------------------------------------------------------ one file
    def add(s, f, t, key, check, col, effect, value='', expected='', row=None): s.found.append(dict(file=f, t=t, key=str(key), check=check, col=col or '', effect=effect, value='' if value is None else str(out(value))[:200], expected=str(expected)[:300], row=row, status='OPEN'))
    def load(s, x):
        f = s.source[x['source']]; data, _, _ = s.i.read(f, s.home / x['stored_path']); res = {}
        for sh in f['sheets']:
            hd, rows = data[sh]; t = f['sheets'][sh].get('table', sh); res[t] = s.parse(x, t, hd, rows)
        return res
    def parse(s, x, t, hd, rows):
        d = s.t[t]; key = d['key']; good = []; day = dt.date.fromisoformat(x['data_day']); idx = [(c, k, hd.index(c)) for c, k in d['columns'].items() if c in hd]; seen = {}; pairs = {}
        for n, raw in enumerate(rows, 2):
            r = {}; bad = []; fixes = []
            for c, k, i in idx:
                v = raw[i]; ty = k['type']
                if isinstance(v, str):
                    w = SPACES.sub(' ', v).strip()
                    if w != v: fixes.append((c, v, w, 'extra spaces removed'))
                    v = None if w == '' else w
                    if v is not None and v.upper() in ('NULL', 'N/A', 'NA', '#N/A', 'NONE', 'NAN', '-', '#REF!', '#VALUE!', '#DIV/0!'): bad.append(('NOT A VALUE', c, v, 'a real value or an empty cell')); v = None
                if v is None: r[c] = None; continue
                try:
                    if ty in ('number', 'int', 'flag'):
                        if isinstance(v, bool): v = int(v)
                        if isinstance(v, (dt.date, dt.datetime)): raise ValueError('Excel turned this number into a date')
                        if isinstance(v, str):
                            q, rule = as_number(v)
                            if rule: fixes.append((c, v, str(out(q)), rule))
                            v = q
                        v = float(v)
                        if v != v or abs(v) == float('inf'): raise ValueError('not a number')
                        if ty != 'number' and v != int(v): raise ValueError('must be a whole number')
                    elif ty in ('date', 'datetime'):
                        q, rule = as_time(v, day)
                        if rule: fixes.append((c, str(v), out(q), rule))
                        v = q
                    else:
                        v = str(out(v)) if isinstance(v, float) else str(v)
                        if k.get('allowed') or k.get('pattern') or k.get('link'):
                            u = v.upper(); ok = {a.upper(): a for a in k.get('allowed', [])}
                            if u != v and (u in ok or (not ok and re.fullmatch(k.get('pattern', '.*'), u))) and v not in k.get('allowed', []): fixes.append((c, v, ok.get(u, u), 'letter case corrected')); v = ok.get(u, u)
                except ValueError as e:
                    bad.append(('BAD DATE' if ty in ('date', 'datetime') else 'BAD NUMBER', c, v, str(e))); r[c] = None; continue
                r[c] = v
                if k.get('allowed') and v not in k['allowed']: bad.append(('NOT ALLOWED', c, v, 'one of: ' + ', '.join(map(str, k['allowed']))))
                elif k.get('pattern') and not re.fullmatch(k['pattern'], str(v)): bad.append(('BAD CODE', c, v, 'the form ' + k['example']))
                if ty in ('number', 'int') and not (k.get('min', -1e30) <= v <= k.get('max', 1e30)): bad.append(('OUTSIDE LIMIT', c, v, f"{k.get('min', '')} to {k.get('max', '')}"))
                if ty in ('date', 'datetime') and not k.get('future') and v.date() > day: bad.append(('FUTURE DATE', c, v, f'not after {day}'))
                if k.get('month') and (v.day != 1 or (k['month'] == 'file' and (v.year, v.month) != (day.year, day.month))): bad.append(('WRONG MONTH', c, v, f'{day:%Y-%m}-01' if k['month'] == 'file' else 'the first day of a month'))
                if ty in ('date', 'datetime') and v.year < 2015: bad.append(('OLD DATE', c, v, 'a date after 2015'))
            for c, k, _ in idx:
                if k.get('required') and r[c] is None and not any(b[1] == c for b in bad): bad.append(('BLANK', c, '', 'a value'))
            K = r.get(key); K = str(out(K)) if K is not None else f'file {x["file_id"]} line {n}'; keep = json.dumps({c: raw[i] for c, _, i in idx}, default=str)
            for c, b, a, rule in fixes: s.fixes.append((x['file_id'], t, K, c, str(b), str(a), rule))
            clean = {c: out(v) if not isinstance(v, dt.datetime) else v for c, v in r.items()}; sig = tuple(str(v) for c, v in clean.items())
            if K in seen:
                if seen[K][0] == sig: s.add(x, t, f'{K} copy at line {n}', 'SAME ROW TWICE', key, DROPPED, K, 'one row per ' + key); s.count['copy'] += 1; continue
                s.add(x, t, K, 'SAME ID, DIFFERENT DATA', key, HOLD, K, 'one row per ' + key, keep); seen[K][1]['_held'] = True; continue
            row = {'_k': K, '_raw': keep, '_held': False, '_flags': [], **clean}; seen[K] = (sig, row); dup = False
            for u in d.get('unique', []):
                if all(clean[c] is not None for c in u):
                    q = (tuple(u), tuple(str(clean[c]) for c in u)); w = {c: v for c, v in clean.items() if c != key}
                    if q in pairs:
                        dup = True
                        if pairs[q][0] == w: s.add(x, t, K, 'SENT TWICE', key, DROPPED, K, f"already sent as {pairs[q][1]}"); s.count['copy'] += 1
                        else: s.add(x, t, K, 'TWO VALUES FOR ONE TIME', key, HOLD, K, f"differs from {pairs[q][1]}; nobody knows which is right, so both are held", keep); row['_held'] = pairs[q][2]['_held'] = True; good.append(row)
                        break
                    pairs[q] = (w, K, row)
            if dup: continue
            for ck, c, v, e in bad:
                soft = d['columns'][c].get('soft'); s.add(x, t, K, ck, c, VALUE if soft else HOLD, v, e, keep)
                if soft: row[c] = None; row['_flags'].append(c)
                else: row['_held'] = True
            if row['_held'] and bad:
                new = s.repair(x, t, row, [p for p in s.found[-len(bad):]], hd)
                if new is not None: row = new; seen[K] = (sig, row)
                if new is False: continue
            good.append(row)
        return [q for q in good if q]
    def repair(s, x, t, row, problems, hd=None):
        """Try the approved fixes for every problem of one row. All must be solved and the new row must pass. Returns the new row, or None."""
        if row.get('_fixed') or not problems or any(p['effect'] not in (HOLD,) for p in problems): return None
        d = s.t[t]; cols = list(d['columns']); raw = json.loads(row['_raw']); new = dict(raw); used = []; waive = set()
        for p in problems:
            q = s.fix.find(t, p, raw, x['file_id'])
            if not q: return None
            if q['do'] == 'set': new[q['column']] = q['value']
            elif q['do'] == 'accept': waive.add((p['check'], p['col']))
            used.append((p, q))
        if any(q['do'] == 'reject' for _, q in used):
            for p, q in used: p['status'] = 'ROW REJECTED'; p['cause'] = q['label']
            row['_rejected'] = True; return None
        keep = (s.found, s.fixes, s.count); s.found, s.fixes, s.count = [], [], Counter()
        try:
            out_ = s.parse(x, t, cols, [[new[c] for c in cols]]); left = [p for p in s.found if (p['check'], p['col']) not in waive]
        finally: more = s.fixes; s.found, s.fixes, s.count = keep
        if left or not out_: return None
        z = out_[0]; z['_held'] = False; z['_fixed'] = True; z['_waive'] = waive; z['_raw'] = row['_raw']; z['_k'] = row['_k'] if z['_k'].startswith('file ') else z['_k']; z['_flags'] = sorted({('ACCEPTED: ' if q['do'] == 'accept' else 'FIXED: ') + (p['col'] or p['check']) for p, q in used}); z['_undo'] = (row, [p for p, _ in used])
        for p, q in used:
            p['status'] = q['status']; p['fixed_by'] = q['label']
            if q['do'] == 'set': s.fixes.append((x['file_id'], t, z['_k'], q['column'], str(raw[q['column']]), str(q['value']), q['label']))
        s.fixes += more; s.fix.count(x['file_id'], [q for _, q in used]); return z

    # ------------------------------------------------------------ rules that need more than one cell
    def rules(s, x, t, rows):
        d = s.t[t]; day = dt.date.fromisoformat(x['data_day']); memory = s.memory()
        def ref(table, key, col):
            if key is None: return None
            r = s.today[table].get(str(key)); r = r if r and not r.get('_held') else memory[table].get(str(key))
            if not r: raise LookupError                                                              # the parent is held or unknown: that is its own problem, not this row's
            v = r.get(col)
            if isinstance(v, str) and s.t[table]['columns'][col]['type'] in ('date', 'datetime'): v = dt.datetime.fromisoformat(v)
            return v
        env = dict(near=lambda a, b, tol=.01, share=.005: abs(a - b) <= max(tol, abs(b) * share), hours=lambda a, b: (b - a).total_seconds() / 3600, days=lambda a, b: (b.date() - a.date()).days, blank=lambda v: v is None, ref=ref, date=lambda v: v.date(), text=str, number=float, abs=abs, max=max, min=min,
                   dispatched=lambda b: sum({**s.shipped.get(b, {}), **s.ship_today.get(b, {})}.values()), lab_ok=lambda b: s.lab(b))
        def judge(r):
            for _ in (1,):
                if r['_held']: continue
                for c, k in d['columns'].items():
                    if k.get('link') and r[c] is not None:
                        v = str(r[c])
                        if v not in s.today_all[k['link']] and v not in memory[k['link']] and ('LINK NOT FOUND', c) not in r.get('_waive', ()): s.add(x, t, r['_k'], 'LINK NOT FOUND', c, HOLD, v, f"a record in {k['link']}", r['_raw']); r['_held'] = True
                if r['_held']: continue
                for rule, code in d['compiled']:
                    if any(n in d['columns'] and r.get(n) is None for n in code.co_names) and 'blank(' not in rule['test']: continue
                    try: ok = eval(code, {'__builtins__': {}, **env, **{c: r.get(c) for c in d['columns']}})
                    except (TypeError, AttributeError, ZeroDivisionError, LookupError): continue                                                              # a linked value is not known
                    if ok or (rule['name'], rule.get('column', '')) in r.get('_waive', ()): continue
                    eff = {'hold': HOLD, 'flag': FLAG}[rule.get('effect', 'hold')]; col = rule.get('column', ''); s.add(x, t, r['_k'], rule['name'], col, eff, r.get(col), rule['why'], r['_raw'])
                    if eff == HOLD: r['_held'] = True
                    else: r['_flags'].append(rule['name'])
                f = None if s.building else d.get('final')
                if f and not r['_held']:
                    old = s.db.execute(f"SELECT * FROM {t} WHERE \"{d['key']}\"=?", (out(r[d['key']]),)).fetchone()
                    if old and 'FIXED: ' not in (old['_flags'] or '') and ('CHANGED AFTER CLOSING', '') not in {(a, '') for a, _ in r.get('_waive', ())} and (f == 'always' or old[f['column']] in f['values'] or ('not_blank' in f and old[f['column']])):
                        diff = [c for c in d['columns'] if c not in r['_flags'] and c not in json.loads(old['_flags'] or '[]') and str(old[c]) != str(out(r[c])) and not (isinstance(old[c], float) and r[c] is not None and abs(old[c] - r[c]) < 1e-9)]
                        if diff: s.add(x, t, r['_k'], 'CHANGED AFTER CLOSING', ', '.join(diff), HOLD, '; '.join(f'{c}: {old[c]} -> {out(r[c])}' for c in diff), 'a closed record should not change', r['_raw']); r['_held'] = True
        for n, r in enumerate(rows):
            if r['_held']: continue
            m = len(s.found); judge(r)
            if not r['_held']: continue
            if r.get('_fixed'):                                                                         # a fixed row that breaks another rule was not fixed
                for p in r['_undo'][1]: p.update(status='OPEN'); p.pop('fixed_by', None)
                continue
            new = s.repair(x, t, r, [p for p in s.found[m:] if p['effect'] == HOLD])
            if new:
                m2 = len(s.found); judge(new)
                if new['_held']: s.found[m2:] = []; [(p.update(status='OPEN'), p.pop('fixed_by', None)) for p in s.found[m:]]; s.fixes = [q for q in s.fixes if not (q[0] == x['file_id'] and q[1] == t and q[2] == new['_k'])]
                else: rows[n] = new; s.today[t][new['_k']] = new
        z = d.get('balance')
        if z:                                                                                           # a ledger document counts only as a whole: debit and credit must be equal
            doc = defaultdict(list); [doc[r[z['by']]].append(r) for r in rows if r[z['by']] is not None]
            for k, q in doc.items():
                good = [r for r in q if not r['_held']]; a, b = (round(sum(r[z[c]] or 0 for r in good), 2) for c in ('plus', 'minus'))
                if good and (abs(a - b) > .01 or len(good) < len(q)):
                    for r in good: s.add(x, t, r['_k'], 'DOCUMENT DOES NOT BALANCE', z['plus'], HOLD, f'{k}: {a:,.2f} and {b:,.2f}', 'debit and credit are equal, and every line is good', r['_raw']); r['_held'] = True
        b = d.get('band'); L = s.learned.get('bands', {}).get(t)
        if b and L and not d.get('series'):
            for r in rows:
                q = L.get('|'.join(str(out(r[c])) for c in b['by']))
                for c in b['columns']:
                    if q and c in q and r[c] is not None and not r['_held'] and c not in r['_flags'] and not q[c][0] <= abs(r[c]) <= q[c][1]: s.add(x, t, r['_k'], 'UNUSUAL VALUE', c, FLAG, r[c], f'usually {q[c][0]:g} to {q[c][1]:g}', r['_raw']); r['_flags'].append(c)
    def lab(s, batch):
        k = 'QCI-F' + str(batch)[1:]; r = s.today['qc_inspections'].get(k) or s.memory()['qc_inspections'].get(k); return None if not r else r['decision'] == 'APPROVED'

    def units(s, x, t, rows):
        """A whole column that moved by 10, 100, 1000 or from C to F is one unit change, not hundreds of bad rows."""
        d = s.t[t]; b = d.get('band'); L = s.learned.get('bands', {}).get(t); hit = set()
        if not b or not L: return hit
        for c in b['columns']:
            g = defaultdict(list)
            for r in rows:
                if r[c] is not None: g['|'.join(str(out(r[z])) for z in b['by'])].append(abs(r[c]))
            pairs = [(statistics.median(v), L[k][c][2]) for k, v in g.items() if k in L and c in L[k] and L[k][c][2] > 0 and v]
            if len(pairs) < 4: continue
            q = statistics.median(a / m for a, m in pairs); f = next((z for z in (1000, 100, .01, .001) if .6 < q / z < 1.6), None); fahr = 'temperature' in c and sum(abs(a - (m * 1.8 + 32)) < abs(a - m) and a > m * 1.5 for a, m in pairs) > len(pairs) * .8
            if f or fahr:
                fx = s.fix.unit(t, c, f, fahr)
                if fx:
                    for r in rows:
                        if r[c] is not None: r[c] = round((r[c] - 32) / 1.8 if fahr else r[c] / f, 4); r['_flags'].append('FIXED: ' + c)
                    s.add(x, t, 'whole column', 'UNIT CHANGED', c, FILE, 'converted back', f'about {f:g} times' if f else 'Fahrenheit'); s.found[-1].update(status='FIXED BY SAVED RULE', fixed_by=fx); s.fixes.append((x['file_id'], t, 'whole column', c, 'new unit', 'usual unit', fx)); continue
                s.add(x, t, 'whole column', 'UNIT CHANGED', c, FILE, f'typical value is now {statistics.median(a for a, _ in pairs):g}', f'typical value was {statistics.median(m for _, m in pairs):g}' + ('; looks like Fahrenheit' if fahr else f'; about {f:g} times')); hit.add(c)
                for r in rows: r[c] = None; r['_flags'].append(c)
        return hit

    # ------------------------------------------------------------ sensor time series
    def series(s, x, t, rows, skip):
        d = s.t[t]; z = d['series']; who, at, step = z['by'], z['time'], z['every_minutes']; day = dt.datetime.fromisoformat(x['data_day']); slots = [day + dt.timedelta(minutes=step * i) for i in range(1440 // step)]; by = defaultdict(dict); before = s.day_before(x, t)
        for r in rows:
            if r[at] is None or r[who] is None: continue
            if r[at] not in slots: s.add(x, t, r['_k'], 'TIME OFF THE GRID', at, HOLD, r[at], f'every {step} minutes', r['_raw']); r['_held'] = True; continue
            by[r[who]][r[at]] = r
        s.gaps(x, t, by, slots, step, s.expected(d))
        L = s.learned.get('bands', {}).get(t, {})
        for m, q in by.items():
            seq = [q[a] for a in slots if a in q and not q[a]['_held']]; old = before.get(m, [])
            for c in d['band']['columns']:
                if c in skip: continue
                lim = d['columns'][c]; band = L.get(m, {}).get(c); run = [r for r in seq if r[c] is not None]
                blank = [r for r in seq if r[c] is None and c not in r['_flags']]
                if blank and lim.get('series_required', True) and c not in z.get('may_be_blank', {}).get(m, []): s.add(x, t, f'{m} {blank[0][at]:%Y-%m-%d %H:%M}', 'NO VALUE', c, VALUE, f'{len(blank)} blank, {blank[0][at]:%H:%M} to {blank[-1][at]:%H:%M}', 'a reading'); [r['_flags'].append(c) for r in blank]
                if c in z['frozen']:
                    i = 0
                    while i < len(run):
                        j = i
                        while j + 1 < len(run) and run[j + 1][c] == run[i][c]: j += 1
                        n = j - i + 1; lead = 0
                        if i == 0:
                            for v in reversed([o.get(c) for o in old]):
                                if v != run[0][c]: break
                                lead += 1
                        if n + lead >= z['frozen_after'] and (run[i][c] != 0 or c not in z.get('zero_is_normal', [])):
                            s.add(x, t, f'{m} {run[i][at]:%Y-%m-%d %H:%M}', 'FROZEN SENSOR', c, VALUE, f'{run[i][c]:g} for {(n + lead) * step / 60:g} hours' + (' (began the day before)' if lead else ''), 'small changes between readings')
                            for r in run[i:j + 1]: r['_stuck'] = r.get('_stuck', set()) | {c}
                        i = j + 1
                # one or two strange readings are a sensor fault; a longer rise may be a real machine fault and is kept
                odd = lambda v: band and not band[0] <= v <= band[1]; i = 0
                while i < len(run):
                    if not odd(run[i][c]): i += 1; continue
                    j = i
                    while j + 1 < len(run) and odd(run[j + 1][c]): j += 1
                    part = run[i:j + 1]; w = max(part, key=lambda r: abs(r[c] - band[2])); wild = [r for r in part if not z['physical'][c][0] <= r[c] <= z['physical'][c][1]]; near = [r[c] for r in run[max(0, i - 2):i] + run[j + 1:j + 3]]; jump = near and len(part) <= 2 and abs(w[c] - statistics.median(near)) > (band[1] - band[0]) * .6
                    if wild or jump:
                        for r in (wild or part): s.add(x, t, r['_k'], 'SPIKE', c, VALUE, r[c], f'usually {band[0]:g} to {band[1]:g}', r['_raw']); r[c] = None; r['_flags'].append(c)
                    if not wild and not jump: s.add(x, t, f'{m} {part[0][at]:%Y-%m-%d %H:%M}', 'REAL CHANGE?', c, FLAG, f'{w[c]:g} at worst, for {len(part) * step} minutes', f'usually {band[0]:g} to {band[1]:g}. Kept, because it may be a real machine problem'); [r['_flags'].append(c) for r in part]
                    i = j + 1
            for r in seq:
                for c in r.pop('_stuck', ()):
                    if r[c] is not None: r[c] = None; r['_flags'].append(c)
    def expected(s, d):
        q = d['series']['expect']; m = s.memory(); r = {**m[q['table']], **s.today[q['table']]}; return sorted(k for k, v in r.items() if v.get(q['column']) is not None and q.get('value', v[q['column']]) == v[q['column']])
    def gaps(s, x, t, by, slots, step, want):
        lost = {m: [a for a in slots if a not in by.get(m, {})] for m in want}; allgone = [a for a in slots if want and all(a in lost[m] for m in want)]
        def spans(v):
            o = []
            for a in v:
                if o and a - o[-1][1] == dt.timedelta(minutes=step): o[-1][1] = a
                else: o.append([a, a])
            return o
        for a, b in spans(allgone): s.add(x, t, f'all {a:%Y-%m-%d %H:%M}', 'NO READINGS, ALL MACHINES', '', FILE, f"{a:%H:%M} to {b + dt.timedelta(minutes=step):%H:%M}", f'a reading every {step} minutes')
        for m in want:
            for a, b in spans([q for q in lost[m] if q not in allgone]): s.add(x, t, f'{m} {a:%Y-%m-%d %H:%M}', 'NO READINGS, ONE MACHINE', '', FILE, f"{m} {a:%H:%M} to {b + dt.timedelta(minutes=step):%H:%M}", f'a reading every {step} minutes')
        for m in sorted(set(by) - set(want)): s.add(x, t, m, 'UNEXPECTED MACHINE', '', FLAG, m, 'a machine or room on the master list')
    def day_before(s, x, t):
        d = s.t[t]; z = d['series']; y = (dt.date.fromisoformat(x['data_day']) - dt.timedelta(days=1)).isoformat(); p = s.i.db.execute("SELECT * FROM files WHERE source=? AND data_day=? AND status='ACCEPTED' ORDER BY version DESC LIMIT 1", (x['source'], y)).fetchone(); res = defaultdict(list)
        if p and (s.home / p['stored_path']).exists():
            hd, rows = s.i.read(s.source[x['source']], s.home / p['stored_path'])[0]['data']; w, a = hd.index(z['by']), hd.index(z['time']); cs = [(c, hd.index(c)) for c in z['frozen'] if c in hd]; seen = set()
            for r in sorted(rows, key=lambda r: r[a]):
                if (r[w], r[a]) in seen: continue
                seen.add((r[w], r[a])); q = {}
                for c, i in cs:
                    try: q[c] = float(r[i])
                    except ValueError: q[c] = None
                res[r[w]].append(q)
        return res

    # ------------------------------------------------------------ one source against another
    def compare(s, x, rows):
        """Two systems describe the same event. When they disagree, one of them is wrong."""
        if 'material_consumption' in rows:
            a, b = Counter(), Counter(); info = {}
            for r in rows['inventory_movements']:
                if str(r['movement_type']).startswith('261') and r['quantity'] is not None: a[(r['batch_id'], r['material_lot_id'])] -= r['quantity']
            for r in rows['material_consumption']:
                if r['quantity'] is not None: b[(r['batch_id'], r['material_lot_id'])] += r['quantity']
            for k in sorted(set(a) | set(b), key=str):
                if abs(a[k] - b[k]) > max(.01, abs(b[k]) * .0005): s.add(x, 'material_consumption', f'{k[0]} {k[1]}', 'STOCK AND BATCH DISAGREE', 'quantity', FLAG, f'batch used {b[k]:g}', f'stock shows {a[k]:g} issued')
        if 'batch_steps' in rows:
            packed = {r['batch_step_id'] for r in rows['packaging_operations']}; start = dt.date.fromisoformat(x['data_day']) - dt.timedelta(days=6)
            for r in rows['batch_steps']:
                if r['process_stage'] == 'PACKAGING' and r['step_status'] == 'COMPLETED' and not r['_held'] and r['started_at'].date() >= start and r['batch_step_id'] not in packed: s.add(x, 'packaging_operations', r['batch_step_id'], 'RELATED RECORD MISSING', '', FLAG, r['batch_step_id'], 'a packaging record for a finished packaging step')
            here = s.present()
            for r in rows['batch_step_operators']:
                q = r['work_date'] and here.get(r['work_date'].date().isoformat())
                if q and r['operator_id'] in q and not q[r['operator_id']]: s.add(x, 'batch_step_operators', r['_k'], 'PERSON WAS NOT AT WORK', 'operator_id', FLAG, r['operator_id'], f"HR shows this person absent on {r['work_date']:%Y-%m-%d}", r['_raw'])
            s.steps_against_sensors(x, rows['batch_steps'])
        if 'maintenance_orders' in rows:
            have = {r['order_id'] for r in rows['breakdown_maintenance']}; start = dt.date.fromisoformat(x['data_day']) - dt.timedelta(days=6)
            for r in rows['maintenance_orders']:
                if r['order_type'] == 'BREAKDOWN' and r['status'] == 'CLOSED' and not r['_held'] and r['created_at'].date() >= start and r['order_id'] not in have: s.add(x, 'breakdown_maintenance', r['order_id'], 'RELATED RECORD MISSING', '', FLAG, r['order_id'], 'a breakdown record for a breakdown order')
    def present(s):
        q = defaultdict(dict)
        for r in s.db.execute('SELECT work_date, employee_id, attendance_status FROM shift_attendance'): e = q[r[0][:10]]; e[r[1]] = e.get(r[1], False) or r[2] in ('PRESENT', 'CALL-OUT')
        for r in s.today['shift_attendance'].values(): e = q[str(r['work_date'])[:10]]; e[r['employee_id']] = e.get(r['employee_id'], False) or r['attendance_status'] in ('PRESENT', 'CALL-OUT')
        return q
    def steps_against_sensors(s, x, steps):
        """SAP says a machine worked. Did SCADA see it run?"""
        for r in steps:
            if r['_held'] or r['step_status'] != 'COMPLETED' or not r['run_hours'] or r['run_hours'] < 1: continue
            a, b = r['started_at'], r['finished_at']; q = s.db.execute('SELECT COUNT(*), SUM(running_minutes) FROM sensor_readings_15min WHERE equipment_id=? AND reading_at>=? AND reading_at<?', (r['equipment_id'], out(a - dt.timedelta(minutes=14)), out(b))).fetchone()
            if q[0] and q[0] >= (b - a).total_seconds() / 900 * .95 and (q[1] or 0) < r['run_hours'] * 60 * .5: s.add(x, 'batch_steps', r['_k'], 'SAP AND SCADA DISAGREE', 'run_hours', FLAG, f"SAP: {r['run_hours']:g} h on {r['equipment_id']}", f'SCADA saw {(q[1] or 0) / 60:.1f} h', r['_raw']); r['_flags'].append('run_hours')

    # ------------------------------------------------------------ why did it happen
    def reasons(s, files):
        tot = Counter((p['t'], p['check'], p['col'], p['file']['file_id']) for p in s.found); size = s.sizes
        for p in s.found:
            k = next((k for k in s.known if all(re.fullmatch(k['match'].get(a, '.*'), p[b]) for a, b in (('check', 'check'), ('table', 't'), ('column', 'col')))), None); n = tot[(p['t'], p['check'], p['col'], p['file']['file_id'])]; rows = size.get((p['file']['file_id'], p['t']), 0)
            p['known'] = bool(k); p['cause'] = k['cause'] if k else 'Not seen before'; p['prevent'] = k['prevent'] if k else 'Needs a person, or the AI step, to find the cause'; p['owner'] = k['owner'] if k else 'Data owner'
            if rows >= 20 and n > rows * .2 and p['effect'] in (HOLD, VALUE) and p['check'] not in ('FROZEN SENSOR', 'NO VALUE'): p['cause'] = f'{n} of {rows} rows have the same problem in this file, so the export itself changed. ' + p['cause']; p['prevent'] = 'Ask the source team what changed in the export, then check the column mapping'; p['mass'] = True

    # ------------------------------------------------------------ a run
    def run(s):
        s.i.run_id = None; s.i.lock(); t0 = time.time()
        try:
            s.rev = (s.db.execute("SELECT value FROM _state WHERE name='rev'").fetchone() or [1])[0] + 1; s.db.execute("INSERT OR REPLACE INTO _state VALUES('rev',?)", (s.rev,)); s.fix.reload()
            if not s.learned or not s.db.execute('SELECT 1 FROM _history LIMIT 1').fetchone(): raise I.Problem('Run "learn" first')
            files = [dict(r) for r in s.i.db.execute("SELECT * FROM files WHERE status='ACCEPTED' AND next_step='READY FOR CHECK' ORDER BY data_day, file_id")]; totals = Counter(); done = []; failed = []
            for day in sorted({f['data_day'] for f in files}):
                part = [f for f in files if f['data_day'] == day]; a, b = s.one_day(part); done += a; failed += b
            return s.report(done, failed, round(time.time() - t0, 1))
        finally: s.i.unlock()
    def one_day(s, files):
        s.found, s.fixes, s.count, s.sizes = [], [], Counter(), {}; s.today = defaultdict(dict); s.today_all = defaultdict(set); s.ship_today = defaultdict(dict); s.memory(); loaded = []; failed = []
        for x in files:
            mark = (len(s.found), len(s.fixes))
            try: loaded.append((x, s.load(x)))
            except Exception as e: del s.found[mark[0]:]; del s.fixes[mark[1]:]; failed.append((x, f'{type(e).__name__}: {e}'))
        for x, tabs in loaded:                                                                          # first know every record of the day, then judge links
            for t, rows in tabs.items():
                s.sizes[(x['file_id'], t)] = len(rows)
                for r in rows:
                    s.today_all[t].add(r['_k'])
                    if not r['_held']: s.today[t][r['_k']] = r
        for r in s.today['dispatches'].values(): s.ship_today[r['batch_id']][r['_k']] = r['cartons'] or 0
        order = {n: i for i, n in enumerate(['hr_attendance', 'scada_equipment', 'scada_rooms', 'utilities', 'sap_master'])}
        def guard(x, work):
            if x.get('_bad'): return
            try: work()
            except Exception as e: failed.append((x, f'{type(e).__name__}: {e}')); x['_bad'] = True
        def judge(x, tabs):
            for t, rows in tabs.items():
                hit = s.units(x, t, rows)
                if s.t[t].get('series'): s.series(x, t, rows, hit)
                s.rules(x, t, rows)
                if s.t[t].get('one_per_day'): s.complete(x, t, rows)
        ranked = sorted(loaded, key=lambda q: order.get(q[0]['source'], 9))
        for x, tabs in ranked: guard(x, lambda: judge(x, tabs))
        s.wait_for_parents([q for q in ranked if not q[0].get('_bad')])
        for x, tabs in ranked:                                                                          # sensors and attendance are stored first, then production is compared with them
            def finish():
                s.db.execute('SAVEPOINT one')
                try: s.save_rows(x, tabs); s.compare(x, tabs); s.mark(x, tabs); x['_tabs'] = tabs; s.db.execute('RELEASE one')
                except BaseException: s.db.execute('ROLLBACK TO one'); s.db.execute('RELEASE one'); raise
            guard(x, finish)
        s.found = [p for p in s.found if not p['file'].get('_bad')]; s.reasons(files); s.save_problems([x for x, _ in loaded if not x.get('_bad')]); s.mem = None
        for x, why in failed: s.i.db.execute("UPDATE files SET next_step='CHECK FAILED' WHERE file_id=?", (x['file_id'],)); s.i.event('CHECK FAILED', why, x['file_id'])
        s.i.db.commit(); return [x for x, _ in loaded if not x.get('_bad')], failed
    def wait_for_parents(s, loaded):
        """A good row whose parent row is held must wait too, or it would point at nothing. This is one problem with followers, not many problems."""
        good = defaultdict(set); mem = s.memory()
        for _, tabs in loaded:
            for t, rows in tabs.items(): good[t] |= {r['_k'] for r in rows if not r['_held']}
        again = True
        while again:
            again = False
            for x, tabs in loaded:
                for t, rows in tabs.items():
                    links = [(c, k['link']) for c, k in s.t[t]['columns'].items() if k.get('link')]
                    if not links: continue
                    for r in rows:
                        if r['_held']: continue
                        for c, to in links:
                            v = r[c]
                            if v is not None and str(v) not in good[to] and str(v) not in mem[to]:
                                s.add(x, t, r['_k'], 'ITS PARENT IS HELD', c, WAIT, v, f'{to} {v} to be solved first', r['_raw']); r['_held'] = r['_wait'] = True; good[t].discard(r['_k']); again = True; break
    def mark(s, x, tabs):
        """Marks added by the comparison of two sources reach the stored rows too."""
        for p in s.found:
            if p['file'] is x and p['check'] in ('SAP AND SCADA DISAGREE', 'PERSON WAS NOT AT WORK'):
                d = s.t[p['t']]; q = s.db.execute(f"SELECT _flags FROM {p['t']} WHERE \"{d['key']}\"=? AND _file_id=?", (p['key'], x['file_id'])).fetchone()
                if q: s.db.execute(f"UPDATE {p['t']} SET _flags=?, _rev=? WHERE \"{d['key']}\"=?", (json.dumps(sorted(set(json.loads(q[0] or '[]')) | {p['col']})), s.rev, p['key']))
    def complete(s, x, t, rows):
        q = s.t[t]['one_per_day']; want = q.get('values') or [k for k in {**s.memory()[q['table']], **s.today[q['table']]}]; have = Counter(r[q['column']] for r in rows)
        for k in sorted(set(want) - set(have)): s.add(x, t, f"{x['data_day']} {k}", 'EXPECTED ROW MISSING', q['column'], FILE, k, f"one row for each {q['column']} every day")
    def save_rows(s, x, tabs):
        x['_n'] = Counter()
        for t, rows in tabs.items():
            d = s.t[t]; cols = list(d['columns']); held = sum(r['_held'] and not r.get('_wait') and not r.get('_rejected') for r in rows); stop = len(rows) >= 20 and held > len(rows) * .2
            if stop: s.add(x, t, 'whole table', 'TOO MANY BAD ROWS', '', FILE, f'{held} of {len(rows)} rows held', 'less than 20%. Nothing from this table was passed on'); x['_stop'] = True
            names = ','.join(f'"{c}"' for c in cols) + ',_file_id,_data_day,_flags,_rev'; same = ' OR '.join(f'{t}."{c}" IS NOT excluded."{c}"' for c in cols + ['_flags'])
            if s.source[x['source']]['holds_days'] == 1 and x.get('version', 1) and x['version'] > 1 and not stop:
                new = {str(out(r[d['key']])) for r in rows}
                for (k,) in s.db.execute(f"SELECT \"{d['key']}\" FROM {t} WHERE _data_day=? AND _file_id<>?", (x['data_day'], x['file_id'])).fetchall():
                    if str(k) not in new: s.db.execute(f"DELETE FROM {t} WHERE \"{d['key']}\"=?", (k,)); s.db.execute('INSERT OR REPLACE INTO _removed VALUES(?,?,?)', (t, str(k), s.rev))
            q = f'INSERT INTO {t}({names}) VALUES({",".join("?" * (len(cols) + 4))}) ON CONFLICT("{d["key"]}") DO UPDATE SET ' + ','.join(f'"{c}"=excluded."{c}"' for c in cols + ['_file_id', '_data_day', '_flags']) + f', _rev=CASE WHEN {same} THEN excluded._rev ELSE {t}._rev END WHERE excluded._data_day>={t}._data_day'
            for r in rows:
                x['_n']['rows'] += 1
                if r['_held'] or stop: x['_n']['waiting' if r.get('_wait') else 'held'] += 1; continue
                fl = sorted(set(r['_flags'])); x['_n']['flagged' if fl else 'good'] += 1; s.db.execute(q, [out(r[c]) for c in cols] + [x['file_id'], x['data_day'], json.dumps(fl) if fl else None, s.rev])
    def save_problems(s, files):
        now = I.iso(s.now()); ids = {x['file_id'] for x in files}
        for p in s.found:
            f = p['file']
            s.db.execute("""INSERT INTO _problems(table_name,row_key,check_name,column_name,effect,value,expected,cause,prevent,owner,known,status,file_id,data_day,first_seen,last_seen,last_file,row_json,last_day) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
              ON CONFLICT(table_name,row_key,check_name,column_name) DO UPDATE SET times_seen=times_seen+(last_file<>excluded.last_file),last_seen=excluded.last_seen,last_file=excluded.last_file,value=excluded.value,expected=excluded.expected,effect=excluded.effect,cause=excluded.cause,prevent=excluded.prevent,row_json=excluded.row_json,last_day=excluded.last_day,status=excluded.status WHERE excluded.last_day>=last_day""",
                (p['t'], p['key'], p['check'], p['col'], p['effect'], p['value'], p['expected'], p['cause'] + (f" ({p['fixed_by']})" if p.get('fixed_by') else ''), p['prevent'], p['owner'], int(p['known']), p['status'], f['file_id'], f['data_day'], now, now, f['file_id'], p['row'], f['data_day']))
        s.db.executemany('INSERT INTO _fixes(file_id,table_name,row_key,column_name,before,after,rule) VALUES(?,?,?,?,?,?,?)', [q for q in s.fixes if q[0] in ids])
        for x in files:                                                                                 # the source sent the row again and it is right now
            for t, rows in x['_tabs'].items():
                seen = {r['_k'] for r in rows}; bad = {(p['key'], p['check'], p['col']) for p in s.found if p['t'] == t and p['file']['file_id'] == x['file_id']}
                for q in s.db.execute("SELECT problem_id,row_key,check_name,column_name,last_file FROM _problems WHERE table_name=? AND status='OPEN' AND last_day<=?", (t, x['data_day'])).fetchall():
                    if q['row_key'] in seen and (q['row_key'], q['check_name'], q['column_name']) not in bad: s.db.execute("UPDATE _problems SET status=?, last_seen=? WHERE problem_id=?", ('SOLVED BY SOURCE' if q['last_file'] != x['file_id'] else 'SOLVED', now, q['problem_id']))
            n = x['_n']; mine = [p for p in s.found if p['file']['file_id'] == x['file_id']]; copies = sum(p['effect'] == DROPPED for p in mine); blank = sum(p['effect'] == VALUE for p in mine); mended = len({(p['t'], p['key']) for p in mine if p['status'] in ('FIXED BY SAVED RULE', 'CORRECTED BY A PERSON', 'ACCEPTED BY A PERSON')}); x['_mended'] = mended; fx = sum(q[0] == x['file_id'] for q in s.fixes)
            x['_sum'] = dict(rows=n['rows'] + copies, good=n['good'], flagged=n['flagged'], held=n['held'] + n['waiting'], values_blanked=blank, copies_dropped=copies, formats_fixed=fx, score=round(100 * (n['good'] + n['flagged']) / max(1, n['rows']), 2), verdict='STOPPED' if x.get('_stop') else 'PASSED' if not mine else 'PASSED, SEE NOTES'); u = x['_sum']
            s.db.execute('INSERT OR REPLACE INTO _files VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)', (x['file_id'], x['source'], x['data_day'], now, *u.values())); s.i.db.execute("UPDATE files SET next_step=? WHERE file_id=?", ('CHECK STOPPED' if x.get('_stop') else 'CHECKED', x['file_id'])); s.i.event('CHECKED', f"{x['file_name']}: {u['verdict']}, {u['held']} of {u['rows']} rows held", x['file_id'])
        s.db.commit()

    def report(s, done, failed, sec):
        T = Counter(); mended = sum(x.get('_mended', 0) for x in done); [T.update({k: v for k, v in x['_sum'].items() if isinstance(v, int)}) for x in done]; open_ = [dict(r) for r in s.db.execute("SELECT check_name,table_name,column_name,effect,cause,prevent,owner,known,COUNT(*) n,MIN(value) v,MIN(expected) e,MIN(row_key) k,MAX(data_day) d FROM _problems WHERE status='OPEN' AND effect NOT IN (?,?) AND (effect='ROW HELD' OR data_day>=(SELECT date(MAX(data_day),'-6 days') FROM _files)) GROUP BY check_name,table_name,column_name,effect ORDER BY known, CASE effect WHEN 'FILE PROBLEM' THEN 0 WHEN 'ROW HELD' THEN 1 WHEN 'VALUE NOT TRUSTED' THEN 2 ELSE 3 END, n DESC", (DROPPED, WAIT))]
        res = 'FAILED' if failed else 'STOPPED' if any(x['_sum']['verdict'] == 'STOPPED' for x in done) else 'OK'
        r = dict(checked_at=I.iso(s.now()), result=res, files=len(done), failed=[(x['file_name'], w) for x, w in failed], seconds=sec, **T, repaired=mended, waiting=s.db.execute("SELECT COUNT(*) FROM _problems WHERE status='OPEN' AND effect=?", (WAIT,)).fetchone()[0], new_problem_types=sum(not o['known'] for o in open_), open_problems=sum(o['n'] for o in open_))
        L = ['# Check report', '', 'Held rows stay here until they are solved. Other notes are from the last 7 days; older ones are kept in 3_checked/checked.db.', '', f"**{res}**: {len(done)} file(s) checked in {sec} seconds, at {r['checked_at']}.", '']
        if done: L += [f"{T['rows']:,} rows. {T['good'] + T['flagged']:,} passed ({100 * (T['good'] + T['flagged']) / max(1, T['good'] + T['flagged'] + T['held']):.2f}%), of which {T['flagged']:,} carry a flag. {T['held']:,} held. {T['copies_dropped']:,} copies dropped. {T['formats_fixed']:,} formats fixed. {mended:,} rows repaired by an approved fix or decision." + (f" {r['waiting']} good rows wait because the record they belong to is held." if r['waiting'] else ''), '']
        for w in s.fix.warn: L += [f'- {w}']
        for n, w in r['failed']: L += [f'- Could not check {n}: {w}']
        new = [o for o in open_ if not o['known']]; old = [o for o in open_ if o['known']]
        for title, part in (('New problems: cause not known yet', new), ('Known problems', old)):
            if part: L += ['## ' + title, '', '| What | Where | How many | Example | Should be | Likely cause | Stop it happening again | Who |', '|---|---|---|---|---|---|---|---|'] + [f"| {o['check_name']} ({o['effect'].lower()}) | {o['table_name']}{'.' + o['column_name'] if o['column_name'] else ''} | {o['n']} | {o['k']}: {o['v']} | {o['e']} | {o['cause']} | {o['prevent']} | {o['owner']} |".replace('\n', ' ') for o in part] + ['']
        if not open_: L += ['No open problems.', '']
        if done or failed or not (s.i.logs / 'latest_check_report.md').exists(): (s.i.logs / 'latest_check_report.md').write_text('\n'.join(L), encoding='utf-8')
        return r

def main(a=None):
    p = argparse.ArgumentParser(description='Check the values inside accepted files'); p.add_argument('--home', default=str(I.HOME)); p.add_argument('--now'); q = p.add_subparsers(dest='cmd', required=True); q.add_parser('run'); q.add_parser('status'); l = q.add_parser('learn'); l.add_argument('--dataset', required=True); l.add_argument('--before', help='learn only from days before this date; default is the first day in sources.json'); e = q.add_parser('explain'); e.add_argument('problem_id', type=int)
    a = p.parse_args(a); s = Checker(a.home, dt.datetime.fromisoformat(a.now) if a.now else None)
    try:
        if a.cmd == 'learn': n, b = s.learn(a.dataset, dt.date.fromisoformat(a.before or s.i.cfg['first_day'])); print(f'Learned {n:,} known records and normal ranges for {b} groups'); return 0
        if a.cmd == 'status': f = s.i.logs / 'latest_check_report.md'; print(f.read_text(encoding='utf-8') if f.exists() else 'No check yet'); return 0
        if a.cmd == 'explain':
            r = s.db.execute('SELECT * FROM _problems WHERE problem_id=?', (a.problem_id,)).fetchone(); print('\n'.join(f'{k}: {r[k]}' for k in r.keys()) if r else 'No such problem'); return 0
        r = s.run(); print(f"Checks {r['result']}: {r['files']} file(s), {r.get('rows', 0):,} rows, {r.get('held', 0)} held, {r.get('flagged', 0)} flagged, {r['open_problems']} open problem(s), {r['new_problem_types']} new kind(s), {r['seconds']} s"); [print('  could not check', *f) for f in r['failed']]; return {'OK': 0, 'STOPPED': 1}.get(r['result'], 2)
    except I.Problem as e: print('Stopped:', e); return 2
if __name__ == '__main__': sys.exit(main())
