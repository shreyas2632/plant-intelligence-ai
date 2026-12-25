#!/usr/bin/env python3
"""Stage 4, the AI step. AI looks only at problems that no rule and no person has solved. It suggests a cause and, when it can, a value. It never changes anything.

  python3 code/ai.py ask         ask about new problems (done by every scheduled run)
  python3 code/ai.py ask --dry   show what would be sent, send nothing
  python3 code/ai.py status      questions, cost and how often people agreed

What leaves this computer: the check that failed, the column, the odd value and a few plain fields of that row. Never sent: names or numbers of people, attendance, and quality evidence values.
A suggested value is tried against every check first. One that fails is thrown away. A person then decides in 4_decisions/problems_to_decide.xlsx.
Limits are in settings/ai.json. If AI is off, slow or wrong, everything else works as before.
"""
import argparse, base64, datetime as dt, hashlib, json, os, re, sqlite3, subprocess, sys, urllib.error, urllib.request, uuid
from collections import Counter, defaultdict
from pathlib import Path
import intake as I, check as C
VERSION = 1
PEOPLE = re.compile(r'employee|operator|analyst|user|technician|verified_by|raised_by|reviewer|_by$', re.I)
WHO = re.compile(r'\b(?:EMP|USR|OP|TEC|ANL)-?\d+\b', re.I)
PRIVATE = {'shift_attendance', 'employees', 'batch_step_operators', 'audit_trail'}
SAME = ('NOT ALLOWED', 'BAD CODE', 'LINK NOT FOUND', 'NOT A VALUE', 'BAD NUMBER', 'BAD DATE')
NO_ANSWER = ('SAME ID, DIFFERENT DATA', 'TWO VALUES FOR ONE TIME')
ACTIONS = ('SET_VALUE', 'ASK_SOURCE', 'ACCEPT_IF_TRUE', 'LEAVE_OUT'); SURE = ('HIGH', 'MEDIUM', 'LOW')
SCHEMA = '''CREATE TABLE IF NOT EXISTS answers(fp TEXT PRIMARY KEY, table_name TEXT, check_name TEXT, column_name TEXT, value TEXT, cause TEXT, prevent TEXT, action TEXT, ai_value TEXT, sure TEXT, look_first TEXT, note TEXT, model TEXT, request_id TEXT, asked_at TEXT);
CREATE TABLE IF NOT EXISTS calls(request_id TEXT PRIMARY KEY, day TEXT, sent_at TEXT, questions INT, answered INT, tokens_in INT, tokens_out INT, model TEXT, result TEXT);
CREATE TABLE IF NOT EXISTS outcomes(fp TEXT PRIMARY KEY, action TEXT, ai_value TEXT, sure TEXT, decision TEXT, value TEXT, agreed INT, by_whom TEXT, at TEXT);'''
DEFAULT = {'on': True, 'most_questions_per_run': 8, 'most_questions_per_kind': 3, 'most_calls_per_day': 6, 'wait_seconds': 90}

def short(v, n=80): return None if v is None else re.sub(r'[\x00-\x1f\x7f\u200b-\u200f\u2028-\u202e]', ' ', str(v))[:n]
def fingerprint(t, check, col, value, key=''): return hashlib.sha256('|'.join([str(VERSION), t, check, col or '', str(value or ''), '' if check in SAME else str(key)]).encode()).hexdigest()[:24]

def mark(r): return fingerprint(r['table_name'], r['check_name'], r['column_name'], r['value'], r['row_key']) if r['effect'] == 'ROW HELD' else fingerprint(r['table_name'], r['check_name'], r['column_name'], '', 'every row')      # a note about a kind of problem is asked once, not every day
class Helper:
    def __init__(s, home=I.HOME, now=None, send=None):
        s.home = Path(home); s.fixed = now; s.c = C.Checker(home, now); s.db = s.c.db; (s.home / '4_decisions').mkdir(exist_ok=True); s.ai = sqlite3.connect(s.home / '4_decisions' / 'ai.db'); s.ai.row_factory = sqlite3.Row; s.ai.execute('PRAGMA journal_mode=TRUNCATE'); s.ai.executescript(SCHEMA); s.ai.commit(); p = s.home / 'settings' / 'ai.json'; s.set = {**DEFAULT, **(json.loads(p.read_text(encoding='utf-8')) if p.exists() else {})}; s.send = send or s.post
    def now(s): return s.fixed or dt.datetime.now()

    # ------------------------------------------------------------ which problems need help
    def questions(s):
        """Groups of open problems without an answer: new kinds first, then held rows for which no rule has a suggestion."""
        import decide as Z
        desk = Z.Desk(s.home, s.fixed); out = []; seen = set(); per = Counter(); cells = set(); done = {r[0] for r in s.ai.execute('SELECT fp FROM answers')}; old = set(done)
        new = [dict(r) for r in s.db.execute("SELECT *, COUNT(*) n FROM _problems WHERE status='OPEN' AND known=0 AND effect IN ('ROW HELD','FLAGGED','FILE PROBLEM','VALUE NOT TRUSTED') AND data_day>=(SELECT date(MAX(data_day),'-6 days') FROM _files) GROUP BY table_name,check_name,column_name ORDER BY CASE effect WHEN 'ROW HELD' THEN 0 WHEN 'FILE PROBLEM' THEN 1 ELSE 2 END, problem_id")]
        held = [dict(g[0], n=len(g)) for g in desk.groups() if g[0]['check_name'] not in NO_ANSWER and not s.c.fix.protected(g[0]['table_name'], g[0]['column_name']) and (desk.suggestion(g[0]) is None or s.tenfold(g[0], desk.suggestion(g[0])))]
        for r in new + held:
            kind = (r['table_name'], r['check_name'], r['column_name']); fp = mark(r)
            if fp in old and r['effect'] == 'ROW HELD': cells.add((r['table_name'], r['row_key'], r['column_name']))
            if fp in done or r['problem_id'] in seen or per[kind] >= s.set['most_questions_per_kind']: continue
            if r['effect'] == 'ROW HELD' and (cell := (r['table_name'], r['row_key'], r['column_name'])) in cells: continue             # two checks on one cell are one question
            cells.add((r['table_name'], r['row_key'], r['column_name'])); seen.add(r['problem_id']); per[kind] += 1; done.add(fp); out.append(dict(r, fp=fp))
        return out
    def tenfold(s, r, v):
        """Ten, a hundred or a thousand times off: a slipped point, but maybe in another field than the rule thinks. That deserves a second opinion."""
        import fixes as X
        a, b = X.as_float(r['value']), X.as_float(v); f = s.c.t[r['table_name']].get('formulas', {}).get(r['column_name']); return bool(f and a and b and any(abs(max(a, b) / min(a, b) / z - 1) < .02 for z in (10, 100, 1000))) if a and b and a > 0 and b > 0 else False
    def typical(s, t, formula, raw):
        """Usual value of each field in the formula, for the same product or material."""
        import ast
        cols = [n.id for n in ast.walk(ast.parse(formula, mode='eval')) if isinstance(n, ast.Name) and n.id in s.c.t[t]['columns'] and not s.c.fix.protected(t, n.id)]; by = next((x for x in ('product_id', 'material_id', 'utility_type', 'spare_part_id') if raw.get(x)), None); out = {}
        for c in cols:
            v = sorted(x[0] for x in s.db.execute(f'SELECT "{c}" FROM {t} WHERE "{c}" IS NOT NULL' + (f' AND "{by}"=?' if by else '') + ' ORDER BY rowid DESC LIMIT 200', (raw[by],) if by else ()))
            if len(v) >= 3: out[c] = v[len(v) // 2]
        return out
    def describe(s, r, n):
        """One question, with everything private taken out."""
        t, c = r['table_name'], r['column_name'] or ''; d = s.c.t[t]; k = d['columns'].get(c, {}); raw = json.loads(r['row_json']) if r['row_json'] else {}; secret = s.c.fix.protected(t, c) or t in PRIVATE; q = dict(id=n, check=r['check_name'], table=t, column=c, rows=r['n'], effect=r['effect'], should_be=short(r['expected'], 240), known_general_cause=short(r['cause'], 240) if r['known'] else None)
        if secret: q.update(value='(not sent: quality evidence or personal)', may_set_value=False); q['should_be'] = WHO.sub('PERSON', re.sub(r'\d+(\.\d+)?', '#', q['should_be'] or '')); return q
        q.update(value=WHO.sub('PERSON', short(r['value']) or ''), may_set_value=bool(c in d['columns'] and r['effect'] == 'ROW HELD' and not PEOPLE.search(c)), type=k.get('type', 'text'), form=k.get('example'), limits=[k.get('min'), k.get('max')] if 'min' in k or 'max' in k else None)
        if PEOPLE.search(c): q['value'] = '(not sent: about a person)'
        prot = d.get('protected', []); hide = lambda x: PEOPLE.search(x) or prot == 'all' or x in prot
        q['row'] = {x: WHO.sub('PERSON', short(v, 60)) for x, v in list(raw.items()) if v not in (None, '') and not hide(x)}; q['row'] = dict(list(q['row'].items())[:18]); q['formula'] = d.get('formulas', {}).get(c); q['usual_values'] = s.typical(t, q['formula'], raw) if q['formula'] else None; q['not_sent'] = [x for x, v in raw.items() if v not in (None, '') and hide(x) and x in d['columns'] and not PEOPLE.search(x)]
        q['linked_records_say'] = s.linked(t, c, raw); q['records_that_fit'] = s.fits(t, c, raw)
        if k.get('allowed'): q['choices'] = [str(v) for v in k['allowed'][:40]]
        elif k.get('link') and not PEOPLE.search(c): q['choices'] = s.near(k['link'], r['value'], raw, t, c)
        elif c in d['columns'] and k.get('type') in ('number', 'int'):
            v = sorted(x[0] for x in s.db.execute(f'SELECT "{c}" FROM {t} WHERE "{c}" IS NOT NULL ORDER BY rowid DESC LIMIT 400'))
            if len(v) > 10: q['usual'] = dict(low=v[len(v) // 20], middle=v[len(v) // 2], high=v[-1 - len(v) // 20])
        return {a: b for a, b in q.items() if b not in (None, [], {})}
    def linked(s, t, c, raw):
        """What the records it points to say about the same fields. The best evidence there is, and it costs nothing."""
        out = {}
        for x, k in s.c.t[t]['columns'].items():
            m = s.c.memory()[k['link']].get(str(raw.get(x))) if k.get('link') and raw.get(x) and not PEOPLE.search(x) and k['link'] not in PRIVATE else None
            if not m: continue
            hide = s.c.t.get(k['link'], {}).get('protected', []); f = {a: WHO.sub('PERSON', short(v, 60)) for a, v in m.items() if a in s.c.t[t]['columns'] and a != x and v not in (None, '') and str(v) != str(raw.get(a)) and not PEOPLE.search(a) and hide != 'all' and a not in hide and not s.c.fix.protected(t, a)}
            if f: out[f'{x} {raw[x]}'] = dict(list(f.items())[:6])
        return out
    def fits(s, t, c, raw):
        """Records the empty or broken link could mean: same machine, batch or material at the same time (30 minutes)."""
        cols = s.c.t[t]['columns']; L = cols.get(c, {}).get('link'); par = s.c.t.get(L, {}).get('columns', {}); ids = [x for x in par if x != c and x in cols and par[x].get('link') and raw.get(x) and not PEOPLE.search(x)]; times = [x for x in par if x in cols and par[x].get('type') == 'datetime' and raw.get(x)]; out = []
        if L in PRIVATE or not ids or not times: return out
        def when(v):
            try: return dt.datetime.fromisoformat(str(v))
            except ValueError: return None
        for key, m in s.c.memory()[L].items():
            if any(str(m.get(x)) != str(raw[x]) for x in ids): continue
            a = [(when(m.get(x)), when(raw[x])) for x in times]
            if all(u and v and abs((u - v).total_seconds()) <= 1800 for u, v in a): out.append(dict({'record': key}, **{x: m[x] for x in ids + times}))
        return out[:4]
    def near(s, table, value, raw, t, c):
        """Up to 12 real codes: the ones spelled most alike, then the ones used most with similar rows."""
        import difflib
        pool = [str(x) for x in s.c.memory()[table]]; v = str(value or '').upper(); a = difflib.get_close_matches(v, pool[:60000], 8, .45); return list(dict.fromkeys(a + (pool if len(pool) <= 12 else [])))[:12]

    # ------------------------------------------------------------ is the suggested value possible at all?
    def trial(s, r, value):
        """Puts the value in a copy of the row and runs every check on it. Nothing is stored. Returns None when it passes, else the reason."""
        t, c = r['table_name'], r['column_name']; d = s.c.t[t]; cols = list(d['columns']); raw = json.loads(r['row_json'] or '{}')
        if c not in cols or s.c.fix.protected(t, c) or PEOPLE.search(c) or r['effect'] != 'ROW HELD': return 'this column cannot be set here'
        if str(value).strip().upper() == str(r['value'] or '').strip().upper(): return 'it is the same value'
        k = s.c; x = s.c.i.db.execute('SELECT * FROM files WHERE file_id=?', (r['last_file'],)).fetchone()
        if not x: return 'the file is not known'
        x = dict(x); names = ('found', 'fixes', 'count', 'sizes', 'today', 'today_all', 'ship_today', 'building'); old = {n: getattr(k, n, None) for n in names}; rules, once = k.fix.rules, k.fix.once; k.found, k.fixes, k.count, k.sizes = [], [], Counter(), {}; k.today = defaultdict(dict); k.today_all = defaultdict(set); k.ship_today = defaultdict(dict); k.fix.rules, k.fix.once = [], {}; k.memory()
        try:
            rows = k.parse(x, t, cols, [[value if n == c else raw.get(n) for n in cols]])
            if rows and not rows[0]['_held']: k.rules(x, t, rows)
            bad = [p for p in k.found if p['effect'] == C.HOLD]; return None if rows and not rows[0]['_held'] and not bad else f"{bad[0]['check'].lower()}: {bad[0]['expected']}" if bad else 'the row still fails'
        except Exception as e: return f'could not be tried ({type(e).__name__})'
        finally: [setattr(k, n, v) for n, v in old.items()]; k.fix.rules, k.fix.once = rules, once
    def judge(s, r, a, asked):
        """Turns one AI answer into a safe record. Anything outside the agreed form is dropped."""
        text = lambda k, n: WHO.sub('a person', short(a.get(k), n) or '').strip() if isinstance(a.get(k), (str, int, float)) else ''; act = str(a.get('action', '')).upper(); sure = str(a.get('sure', '')).upper(); note = ''; v = None; cause = text('cause', 300)
        if len(cause) < 8 or act not in ACTIONS: return None
        if sure not in SURE: sure = 'LOW'
        if act == 'SET_VALUE':
            v = a.get('value'); v = None if v is None or isinstance(v, (dict, list, bool)) or str(v).strip() == '' else short(v, 100).strip()
            if v is not None and 'choices' in asked and v not in asked['choices']: note, v = 'The AI value is not a real code, so it was thrown away', None
            elif v is not None:
                why = s.trial(r, v)
                if why: note, v = f'The AI value was thrown away: {why}'[:240], None
            if v is None: act, sure = 'ASK_SOURCE', 'LOW'; note = note or 'AI gave no usable value'
        return dict(cause=cause, prevent=text('prevent', 260), action=act, ai_value=v, sure=sure, look_first=text('look_first', 260), note=note)

    # ------------------------------------------------------------ the call
    def address(s):
        p = s.home / 'settings' / 'local.json'; mine = json.loads(p.read_text(encoding='utf-8')) if p.exists() else {}; u = os.environ.get('PLANT_AI_URL') or mine.get('ai_url') or (mine['n8n_url'].rsplit('/', 1)[0] + '/plant-new-problem' if mine.get('n8n_url') else None)
        if u and not u.startswith('https://'): raise ValueError('the address must start with https://')
        return u
    def pack(s, items, rid): return json.dumps(dict(purpose='new_problems', version=VERSION, plant_id=s.c.i.cfg['plant_id'], request_id=rid, sent_at=dt.datetime.now(dt.timezone.utc).strftime('%Y-%m-%dT%H:%M:%SZ'), questions=items), ensure_ascii=True, separators=(',', ':'))
    def post(s, payload):
        u = s.address(); key = s.home / 'settings' / 'signing_key.pem'
        if not u: raise ValueError('no n8n address in settings/local.json')
        if not key.exists(): raise ValueError('settings/signing_key.pem is missing')
        sig = subprocess.run(['openssl', 'dgst', '-sha256', '-sign', str(key)], input=payload.encode(), capture_output=True, check=True, timeout=20).stdout; q = urllib.request.Request(u, data=json.dumps({'payload': payload, 'signature': base64.b64encode(sig).decode()}).encode(), headers={'Content-Type': 'application/json', 'User-Agent': 'plant-intake/' + I.VERSION}, method='POST')
        try:
            with urllib.request.urlopen(q, timeout=s.set['wait_seconds']) as a: b = json.loads(a.read(200000))
            if isinstance(b, dict) and b.get('ok') is False and b.get('errors'): raise OSError('; '.join(map(str, b['errors']))[:160])
            return b
        except urllib.error.HTTPError as e:
            try: why = '; '.join(map(str, json.loads(e.read(5000)).get('errors', [])))
            except Exception: why = ''
            raise OSError(f'n8n answered {e.code}' + (f': {why[:160]}' if why else ''))
    def ask(s, dry=False):
        if not s.set['on']: return 'AI is switched off in settings/ai.json'
        todo = s.questions()
        if not todo: return 'nothing new, no AI used'
        part = todo[:s.set['most_questions_per_run']]; items = [s.describe(r, i) for i, r in enumerate(part, 1)]
        if dry: return json.dumps(items, indent=1)
        day = s.now().date().isoformat(); used = s.ai.execute('SELECT COUNT(*) FROM calls WHERE day=?', (day,)).fetchone()[0]
        if used >= s.set['most_calls_per_day']: return f"{len(todo)} question(s) wait. The limit of {s.set['most_calls_per_day']} calls a day is reached"
        rid = f"{s.now():%Y%m%dT%H%M%S}-{uuid.uuid4().hex[:8]}"; s.ai.execute('INSERT INTO calls VALUES(?,?,?,?,0,0,0,NULL,?)', (rid, day, I.iso(s.now()), len(items), 'SENT')); s.ai.commit()                     # counted before it is sent, so a crash cannot cause endless calls
        try:
            a = s.send(s.pack(items, rid)); got = a.get('answers') if isinstance(a, dict) else None
            if not isinstance(got, list): raise ValueError('the answer has the wrong form')
        except Exception as e:
            s.ai.execute('UPDATE calls SET result=? WHERE request_id=?', (f'FAILED: {type(e).__name__}: {e}'[:300], rid)); s.ai.commit(); s.log('AI NOT REACHED', str(e)[:200]); return f'not reached ({str(e)[:160]}). The questions stay in the form for you'
        by = {}; n = 0
        for q in got:
            if isinstance(q, dict) and isinstance(q.get('id'), int) and 1 <= q['id'] <= len(part) and q['id'] not in by: by[q['id']] = q
        for i, r in enumerate(part, 1):
            z = s.judge(r, by[i], items[i - 1]) if i in by else None
            if not z: continue
            s.ai.execute('INSERT OR REPLACE INTO answers VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)', (r['fp'], r['table_name'], r['check_name'], r['column_name'], r['value'], z['cause'], z['prevent'], z['action'], z['ai_value'], z['sure'], z['look_first'], z['note'], short(a.get('model'), 60), rid, I.iso(s.now()))); n += 1
        num = lambda k: int(a[k]) if isinstance(a.get(k), (int, float)) and 0 <= a[k] < 1e7 else 0
        s.ai.execute('UPDATE calls SET answered=?,tokens_in=?,tokens_out=?,model=?,result=? WHERE request_id=?', (n, num('tokens_in'), num('tokens_out'), short(a.get('model'), 60), 'OK' if n == len(part) else 'PARTLY', rid)); s.ai.commit(); s.log('AI ASKED', f"{n} of {len(part)} answered, {num('tokens_in') + num('tokens_out')} tokens"); return f"{n} of {len(part)} new problem(s) explained, {num('tokens_in') + num('tokens_out'):,} tokens" + (f'. {len(todo) - len(part)} more next run' if len(todo) > len(part) else '')
    def log(s, what, text): s.c.i.event(what, text); s.c.i.db.commit()

    # ------------------------------------------------------------ used by the form
    def answer(s, r): q = s.ai.execute('SELECT * FROM answers WHERE fp=?', (mark(r),)).fetchone(); return dict(q) if q else None
    def result(s, r, decision, value, by):
        """Keeps score: did the person agree? This is the only proof that AI helps."""
        a = s.answer(r)
        if not a: return
        if decision == 'CORRECT': ok = int(a['ai_value'] is not None and str(a['ai_value']).strip().upper() == str(value).strip().upper())
        elif decision == 'ACCEPT': ok = int(a['action'] == 'ACCEPT_IF_TRUE')
        elif decision == 'REJECT': ok = int(a['action'] == 'LEAVE_OUT')
        else: return
        s.ai.execute('INSERT OR REPLACE INTO outcomes VALUES(?,?,?,?,?,?,?,?,?)', (a['fp'], a['action'], a['ai_value'], a['sure'], decision, value, ok, by, I.iso(s.now()))); s.ai.commit()
    def status(s):
        c = s.ai.execute("SELECT COUNT(*), SUM(questions), SUM(answered), SUM(tokens_in), SUM(tokens_out), SUM(result LIKE 'FAILED%') FROM calls").fetchone(); o = s.ai.execute("SELECT COUNT(*), SUM(agreed), SUM(action='SET_VALUE'), SUM(action='SET_VALUE' AND agreed) FROM outcomes").fetchone(); t = [f"{c[0]} call(s), {c[5] or 0} failed. {c[2] or 0} of {c[1] or 0} questions answered. {(c[3] or 0) + (c[4] or 0):,} tokens in total"]
        t.append(f"People agreed {o[1] or 0} of {o[0]} times; with a suggested value {o[3] or 0} of {o[2] or 0} times" if o[0] else 'No decisions on AI suggestions yet')
        if o[0] >= 10 and (o[1] or 0) < o[0] * .5: t.append('WARNING: people disagree more than half of the time. Switch AI off in settings/ai.json or improve it')
        return '\n'.join(t)
def main(a=None):
    p = argparse.ArgumentParser(); p.add_argument('--home', default=str(I.HOME)); p.add_argument('--now'); q = p.add_subparsers(dest='cmd', required=True); e = q.add_parser('ask'); e.add_argument('--dry', action='store_true'); q.add_parser('status'); a = p.parse_args(a)
    try: h = Helper(a.home, dt.datetime.fromisoformat(a.now) if a.now else None); print('AI:', h.ask(a.dry) if a.cmd == 'ask' else h.status()); return 0
    except Exception as e: print(f'AI: skipped ({type(e).__name__}: {e}). Nothing else is affected', file=sys.stderr); return 0
if __name__ == '__main__': sys.exit(main())
