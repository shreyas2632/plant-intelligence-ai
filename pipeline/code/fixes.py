"""Stage 4, approved fixes. A fix is used only when a named person has approved it.

Two kinds:  a saved rule in settings/saved_fixes.json (status ACTIVE), used every time,
            a decision for one record in 4_decisions/decisions.db, made in the Excel form.
Quality evidence (settings/checks.json, "protected") is never changed here. It must be corrected in the source system.
"""
import ast, datetime as dt, json, re, sqlite3
from collections import Counter
from pathlib import Path

SCHEMA = '''CREATE TABLE IF NOT EXISTS decisions(decision_id INTEGER PRIMARY KEY AUTOINCREMENT, table_name TEXT, row_key TEXT, check_name TEXT, column_name TEXT, old_value TEXT, decision TEXT, new_value TEXT, decided_by TEXT, reason TEXT, decided_at TEXT, form_file TEXT, UNIQUE(table_name,row_key,check_name,column_name,old_value));
CREATE TABLE IF NOT EXISTS rule_use(rule_id TEXT, file_id INT, rows INT, PRIMARY KEY(rule_id, file_id));
CREATE TRIGGER IF NOT EXISTS no_change BEFORE UPDATE ON decisions BEGIN SELECT RAISE(ABORT, 'a decision cannot be changed; make a new one'); END;
CREATE TRIGGER IF NOT EXISTS no_delete BEFORE DELETE ON decisions BEGIN SELECT RAISE(ABORT, 'a decision cannot be deleted'); END;'''
ACTIONS = ('map_value', 'replace_text', 'read_number', 'read_date', 'calculate', 'change_sign', 'convert_unit', 'accept')
RULE_NEEDS = ('id', 'status', 'match', 'action', 'approved_by', 'approved_on', 'reason')

def read_number(v, style):
    s = str(v).strip()
    if style == 'comma_is_thousands' and re.fullmatch(r'-?\d{1,3}(,\d{2,3})+(\.\d+)?', s): return s.replace(',', '')
    if style == 'comma_is_decimal' and re.fullmatch(r'-?\d+,\d+', s): return s.replace(',', '.')
def read_date(v, style):
    m = re.fullmatch(r'(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})(?: (\d{1,2}):(\d{2})(?::(\d{2}))?)?', str(v).strip())
    if not m: return None
    a, b, y, h, mi, se = (int(x or 0) for x in m.groups()); d, mo = (a, b) if style == 'day_first' else (b, a)
    try: q = dt.datetime(y, mo, d, h, mi, se)
    except ValueError: return None
    return q.strftime('%Y-%m-%d %H:%M:%S') if m.group(4) else q.strftime('%Y-%m-%d')
def work_out(formula, raw):
    """Only plus, minus, times and divide on columns of the same row."""
    def go(n):
        if isinstance(n, ast.Expression): return go(n.body)
        if isinstance(n, ast.Constant): return float(n.value)
        if isinstance(n, ast.Name): return float(raw[n.id])
        if isinstance(n, ast.BinOp):
            a, b = go(n.left), go(n.right); return {ast.Add: lambda: a + b, ast.Sub: lambda: a - b, ast.Mult: lambda: a * b, ast.Div: lambda: a / b}[type(n.op)]()
        if isinstance(n, ast.Call) and n.func.id == 'round': return round(go(n.args[0]), n.args[1].value)
        raise ValueError('formula not allowed')
    try: return go(ast.parse(formula, mode='eval'))
    except (ValueError, TypeError, KeyError, ZeroDivisionError): return None

class Fixes:
    def __init__(s, home, tables):
        s.home = Path(home); s.tables = tables; (s.home / '4_decisions').mkdir(exist_ok=True); s.db = sqlite3.connect(s.home / '4_decisions' / 'decisions.db'); s.db.row_factory = sqlite3.Row; s.db.execute('PRAGMA journal_mode=TRUNCATE'); s.db.executescript(SCHEMA); s.db.commit(); s.path = s.home / 'settings' / 'saved_fixes.json'; s.rules = []; s.once = {}; s.warn = []; s.used = Counter()
    def protected(s, t, c): p = s.tables[t].get('protected', []); return p == 'all' or any(x in p for x in str(c).split(', '))
    def reload(s):
        s.warn = []; s.rules = []; s.used = Counter(); data = json.loads(s.path.read_text(encoding='utf-8')) if s.path.exists() else {'fixes': []}; ids = Counter(f.get('id') for f in data['fixes'])
        for f in data['fixes']:
            if f.get('status') != 'ACTIVE': continue
            bad = [k for k in RULE_NEEDS if not f.get(k)]; m, a = f.get('match', {}), f.get('action', {})
            if ids[f.get('id')] > 1: bad.append('a unique id')
            if a.get('type') not in ACTIONS: bad.append('a known action')
            if m.get('table') not in s.tables or not m.get('check'): bad.append('a table and a check')
            elif s.protected(m['table'], m.get('column', '')): bad.append('a column that is not quality evidence')
            if bad: s.warn.append(f"Saved fix {f.get('id')} was not used. It needs: {', '.join(bad)}"); continue
            s.rules.append(f)
        s.once = {(r['table_name'], r['row_key'], r['check_name'], r['column_name'], r['old_value']): dict(r) for r in s.db.execute('SELECT * FROM decisions ORDER BY decision_id')}
    def find(s, t, p, raw, file_id):
        """The approved way to solve one problem of one row, or None."""
        d = s.once.get((t, p['key'], p['check'], p['col'], p['value']))
        if d and d['decision'] != 'LEAVE':
            label = f"decision {d['decision_id']} by {d['decided_by']}"
            if d['decision'] == 'REJECT': return dict(do='reject', label=label, status='ROW REJECTED')
            if d['decision'] == 'ACCEPT': return dict(do='accept', label=label, status='ACCEPTED BY A PERSON')
            if d['decision'] == 'CORRECT' and not s.protected(t, p['col']): return dict(do='set', column=p['col'], value=d['new_value'], label=label, status='CORRECTED BY A PERSON')
        c = p['col']; v = raw.get(c) if c in raw else None
        for f in s.rules:
            m, a = f['match'], f['action']
            if m['table'] != t or m['check'] != p['check'] or m.get('column', c) != c: continue
            if s.used[(f['id'], file_id)] >= f.get('most_rows_per_file', 1000): continue
            new = None; k = a['type']
            if k == 'map_value': new = a['to'] if str(v).strip().upper() == str(a['from']).strip().upper() else None
            elif k == 'replace_text': new = str(v).replace(a['find'], a['with'], 1) if v is not None and str(v).startswith(a['find']) else None
            elif k == 'read_number': new = read_number(v, a['style'])
            elif k == 'read_date': new = read_date(v, a['style'])
            elif k == 'change_sign': new = -float(v) if v not in (None, '') else None
            elif k == 'calculate': new = work_out(s.tables[t].get('formulas', {}).get(c, ''), raw) if s.tables[t].get('formulas', {}).get(c) else None
            elif k == 'accept': return dict(do='accept', rule=f['id'], label=f"saved fix {f['id']}, approved by {f['approved_by']}", status='FIXED BY SAVED RULE')
            if new is not None: return dict(do='set', column=c, value=new, rule=f['id'], label=f"saved fix {f['id']}, approved by {f['approved_by']}", status='FIXED BY SAVED RULE')
        return None
    def unit(s, t, c, factor, fahrenheit):
        for f in s.rules:
            m, a = f['match'], f['action']
            if m['table'] == t and m['check'] == 'UNIT CHANGED' and m.get('column') == c and a['type'] == 'convert_unit' and (a.get('from') == 'fahrenheit' if fahrenheit else a.get('times_too_big') == factor): return f"saved fix {f['id']}, approved by {f['approved_by']}"
    def count(s, file_id, used):
        for q in used:
            if q.get('rule'): s.used[(q['rule'], file_id)] += 1; s.db.execute('INSERT INTO rule_use VALUES(?,?,?) ON CONFLICT(rule_id,file_id) DO UPDATE SET rows=excluded.rows', (q['rule'], file_id, s.used[(q['rule'], file_id)])); s.db.commit()

    # ------------------------------------------------------------ learning a rule from one correction
    def general_rule(s, t, check, col, old, new):
        """Can this one correction become a rule? Returns an action, or None when it only makes sense once."""
        if s.protected(t, col): return None
        for st in ('comma_is_thousands', 'comma_is_decimal'):
            q = read_number(old, st)
            if check == 'BAD NUMBER' and q is not None and str(new).strip() != '' and as_float(new) == float(q): return {'type': 'read_number', 'style': st}
        for st in ('day_first', 'month_first'):
            q = read_date(old, st)
            if check == 'BAD DATE' and q and str(new).strip()[:10] == q[:10]: return {'type': 'read_date', 'style': st}
        if check in ('NOT ALLOWED', 'BAD CODE', 'LINK NOT FOUND') and old: return {'type': 'map_value', 'from': old, 'to': new}
        if check == 'WRONG SIGN' and as_float(old) is not None and as_float(new) == -as_float(old): return {'type': 'change_sign'}
        if s.tables[t].get('formulas', {}).get(col) and check.endswith(('IS WRONG', 'ARE WRONG', 'ADD UP')): return {'type': 'calculate'}
        return None
    def save_rule(s, t, check, col, action, by, reason, when):
        data = json.loads(s.path.read_text(encoding='utf-8')) if s.path.exists() else {'fixes': []}
        for f in data['fixes']:
            if f['match'] == {'table': t, 'check': check, 'column': col} and f['action'] == action and f['status'] == 'ACTIVE': return f['id']
        i = 'F-%03d' % (max([int(f['id'][2:]) for f in data['fixes'] if re.fullmatch(r'F-\d+', f['id'])] or [0]) + 1); data['fixes'].append(dict(id=i, status='ACTIVE', match={'table': t, 'check': check, 'column': col}, action=action, most_rows_per_file=200, approved_by=by, approved_on=when[:10], reason=reason)); s.path.write_text(json.dumps(data, indent=1), encoding='utf-8'); return i
def as_float(v):
    try: return float(str(v).replace(' ', ''))
    except ValueError: return None
