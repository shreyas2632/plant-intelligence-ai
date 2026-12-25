#!/usr/bin/env python3
"""Stage 4, a person decides. Held rows are written to an Excel form; the answers are read back at the next run.

  python3 code/decide.py apply      read the answers in 4_decisions/problems_to_decide.xlsx
  python3 code/decide.py form       write a fresh form with everything still open
  python3 code/decide.py set 12 CORRECT --value CUS-01 --by "Name" --reason "Old code" [--every-time]

USE SUGGESTION, USE AI VALUE or CORRECT changes the value, ACCEPT keeps it as it is, REJECT leaves the row out for good, LEAVE does nothing.
Every answer needs a name and a reason, is kept for ever, and the row must pass every check again.
"""
import argparse, datetime as dt, json, shutil, sys
import intake as I, check as C, fixes as X, ai as A
CHOICES = ['USE SUGGESTION', 'USE AI VALUE', 'CORRECT', 'ACCEPT', 'REJECT', 'LEAVE']
HEAD = ['No.', 'What is wrong', 'Table', 'Column', 'Record', 'Rows', 'Value now', 'Should be', 'Likely cause', 'Suggestion', 'Your decision', 'Correct value', 'Every time? (yes)', 'Your name', 'Reason', 'Message']
AI_HEAD = ['AI value', 'AI thinks', 'How sure is AI', 'Check this first']
CAUSE_HEAD = ['No.', 'What is wrong', 'Table', 'Column', 'Example', 'AI thinks the cause is', 'How to stop it', 'How sure is AI', 'Is this right? (yes)', 'Better cause, if not', 'Your name', 'Message']
THINKS = {'SET_VALUE': '', 'ASK_SOURCE': 'Ask the source. ', 'ACCEPT_IF_TRUE': 'Accept it if it is true. ', 'LEAVE_OUT': 'Leave the row out. '}
SAME = ('NOT ALLOWED', 'BAD CODE', 'LINK NOT FOUND', 'NOT A VALUE', 'BAD NUMBER', 'BAD DATE')
NO_ANSWER = ('SAME ID, DIFFERENT DATA', 'TWO VALUES FOR ONE TIME')

class Desk:
    def __init__(s, home=I.HOME, now=None): s.c = C.Checker(home, now); s.home = s.c.home; s.dir = s.home / '4_decisions'; s.path = s.dir / 'problems_to_decide.xlsx'; s.db = s.c.db; s.fix = s.c.fix; s._ai = None
    def ai(s, r):
        """The stored AI answer for one problem, or None. The form works without it."""
        try:
            if s._ai is None: s._ai = A.Helper(s.home, s.c.fixed_now)
            return s._ai.answer(r)
        except Exception: return None
    def now(s): return I.iso(s.c.now())
    def groups(s):
        g = {}
        for r in s.db.execute("SELECT * FROM _problems WHERE status='OPEN' AND effect='ROW HELD' ORDER BY known, table_name, problem_id"):
            k = (r['table_name'], r['check_name'], r['column_name'], r['value']) if r['check_name'] in SAME and r['value'] else r['problem_id']; g.setdefault(k, []).append(dict(r))
        return list(g.values())
    def suggestion(s, r):
        t, c, raw = r['table_name'], r['column_name'], json.loads(r['row_json']) if r['row_json'] else {}; d = s.c.t[t]
        if s.fix.protected(t, c) or r['check_name'] in NO_ANSWER: return None
        if d.get('formulas', {}).get(c) and r['check_name'].endswith(('IS WRONG', 'ADD UP', 'FINISHED')): v = X.work_out(d['formulas'][c], raw); return None if v is None else (f'{v:g}' if abs(v) < 1e5 else str(v))
        if r['check_name'] == 'WRONG SIGN' and X.as_float(r['value']) is not None: return f"{-X.as_float(r['value']):g}"
        if r['check_name'] in ('NOT ALLOWED', 'BAD CODE', 'LINK NOT FOUND') and r['value']:
            import difflib; k = d['columns'].get(c, {}); pool = k.get('allowed') or (list(s.c.memory()[k['link']]) if k.get('link') else []); q = difflib.get_close_matches(str(r['value']).upper(), [str(z) for z in pool][:60000], 2, .8); return q[0] if len(q) == 1 else None
    def form(s, keep=None):
        import openpyxl
        from openpyxl.styles import Alignment, Font, PatternFill, Protection
        from openpyxl.worksheet.datavalidation import DataValidation
        if (s.dir / ('~$' + s.path.name)).exists(): return 'The form is open in Excel, so it was not renewed'
        keep = keep or {}; g = s.groups(); wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Decide'; ws.append(HEAD + AI_HEAD); blue = PatternFill('solid', fgColor='10263A'); yellow = PatternFill('solid', fgColor='FFF4D6'); lilac = PatternFill('solid', fgColor='EFEAFB')
        for q in g[:500]:
            r = q[0]; k = keep.get(r['problem_id'], {}); locked = s.fix.protected(r['table_name'], r['column_name']); msg = k.get('msg') or ('Quality evidence: it cannot be changed here. Correct it in the source system, or choose ACCEPT if it is true' if locked else 'Ask the source which record is right' if r['check_name'] in NO_ANSWER else '')
            row = [r['problem_id'], r['check_name'], r['table_name'], r['column_name'], r['row_key'] if len(q) == 1 else f"{r['row_key']} and {len(q) - 1} more", len(q), r['value'], r['expected'], r['cause'], s.suggestion(r), k.get('decision'), k.get('value'), k.get('every'), k.get('name'), k.get('reason'), msg]; z = s.ai(r) or {}; row += [z.get('ai_value'), (THINKS.get(z['action'], '') + z['cause'] + (f" ({z['note']})" if z['note'] else '')) if z else None, z.get('sure'), z.get('look_first')]; ws.append([None] * len(row)); n = ws.max_row
            for i, v in enumerate(row, 1):
                e = ws.cell(n, i, v)
                if isinstance(v, str): e.data_type = 's'                                                # text from a file must never run as a formula
                e.alignment = Alignment(wrap_text=True, vertical='top'); e.font = Font(name='Arial', size=10)
                if 17 <= i <= 20: e.fill = lilac
                if 11 <= i <= 15: e.fill = yellow; e.protection = Protection(locked=False); e.number_format = '@'
        for e in ws[1]: e.font = Font(name='Arial', size=10, bold=True, color='FFFFFF'); e.fill = blue; e.alignment = Alignment(wrap_text=True, vertical='center')
        for i, w in enumerate([6, 24, 22, 20, 24, 7, 24, 28, 40, 20, 18, 20, 12, 18, 30, 44, 20, 50, 12, 40]): ws.column_dimensions[openpyxl.utils.get_column_letter(i + 1)].width = w
        ws.freeze_panes = 'C2'; ws.auto_filter.ref = f'A1:T{max(2, ws.max_row)}'; v = DataValidation(type='list', formula1='"' + ','.join(CHOICES) + '"', allow_blank=True); y = DataValidation(type='list', formula1='"yes"', allow_blank=True); ws.add_data_validation(v); ws.add_data_validation(y); v.add('K2:K600'); y.add('M2:M600')
        s.cause_sheet(wb, yellow, lilac, blue); h = wb.create_sheet('How to use')
        for line in ['Fill in the yellow boxes only, then save and close the file. The next run reads it.', '', 'USE SUGGESTION: take the value in the Suggestion column. It comes from a fixed rule.', 'USE AI VALUE: take the value in the purple AI value column. AI can be wrong, so do the check in the last column first.', 'CORRECT: write the right value under Correct value.', 'ACCEPT: the value looks odd but it is true. The row passes with a mark.', 'REJECT: leave this row out for good.', 'LEAVE: do nothing yet.', '', 'Every time? yes: the same problem is fixed by itself next time. Your name stays on the rule in settings/saved_fixes.json.', 'A name and a reason are always needed. Answers are kept for ever in 4_decisions/decisions.db.', 'Sheet New causes: AI explains kinds of problem nobody has explained yet. Write yes if it is right, or write a better cause, with your name. After that it costs no AI again.', 'Example: NOT ALLOWED, customer_id, value C01. Decision CORRECT, Correct value CUS-01, Every time yes, your name, "Old customer code".']: h.append([line])
        h.column_dimensions['A'].width = 120; tmp = s.dir / '.new_form.xlsx'; wb.save(tmp); tmp.replace(s.path); return f'{len(g)} question(s) in {s.path.name}' + (' (first 500 shown)' if len(g) > 500 else '')
    def decide(s, q, decision, value, by, reason, every, form=''):
        """One answer for one or more rows with the same problem. Returns (error or None, message)."""
        decision = str(decision or '').strip().upper(); by, reason = str(by or '').strip(), str(reason or '').strip(); r = q[0]; t, c, k = r['table_name'], r['column_name'], r['check_name']
        if decision not in CHOICES: return 'Unknown decision', ''
        if decision == 'LEAVE': return None, ''
        if len(by) < 2 or len(reason) < 5: return 'A name and a real reason are needed', ''
        if k in NO_ANSWER and decision != 'REJECT': return 'Ask the source which record is right', ''
        if decision == 'USE SUGGESTION':
            value = s.suggestion(r); decision = 'CORRECT'
            if value is None: return 'There is no suggestion for this one', ''
        if decision == 'USE AI VALUE':
            z = s.ai(r); value = z and z['ai_value']; decision = 'CORRECT'
            if not value: return 'There is no AI value for this one', ''
        if decision == 'CORRECT':
            if s.fix.protected(t, c): return 'Quality evidence cannot be changed here. Correct it in the source system', ''
            if c not in s.c.t[t]['columns']: return 'This problem is about more than one column. Correct it in the source system', ''
            if value is None or str(value).strip() == '': return 'Write the correct value', ''
            value = value.strftime('%Y-%m-%d %H:%M:%S' if value.hour or value.minute else '%Y-%m-%d') if isinstance(value, dt.datetime) else str(C.out(value)).strip()
        now = s.now()
        for p in q:
            s.fix.db.execute('INSERT INTO decisions(table_name,row_key,check_name,column_name,old_value,decision,new_value,decided_by,reason,decided_at,form_file) VALUES(?,?,?,?,?,?,?,?,?,?,?) ON CONFLICT DO NOTHING', (t, p['row_key'], k, c, p['value'], decision, value if decision == 'CORRECT' else None, by, reason, now, form))
            s.c.i.db.execute("UPDATE files SET next_step='READY FOR CHECK' WHERE file_id=? AND status='ACCEPTED'", (p['last_file'],))
        try:
            if s.ai(r): s._ai.result(r, decision, value, by)
        except Exception: pass                                                                      # keeping score must never stop a decision
        msg = ''
        if every and str(every).strip().lower() in ('yes', 'y', 'true', '1'):
            a = s.fix.general_rule(t, k, c, r['value'], value) if decision == 'CORRECT' else None; msg = f'Saved as {s.fix.save_rule(t, k, c, a, by, reason, now)}' if a else 'Used once. This cannot become a rule'
        s.fix.db.commit(); s.c.i.event('DECISION', f"{decision} by {by}: {t}.{c} {r['row_key']} ({len(q)} row(s)). {reason}. {msg}"); s.c.i.db.commit(); return None, msg
    def apply(s):
        import openpyxl
        if not s.path.exists(): return 'No form yet', {}
        if (s.dir / ('~$' + s.path.name)).exists(): return 'The form is open in Excel. Save and close it, then run again', {}
        try: book = openpyxl.load_workbook(s.path, data_only=True); ws = book['Decide']
        except Exception as e: return f'The form cannot be read ({type(e).__name__})', {}
        hd = [str(x.value or '') for x in ws[1]]; miss = [h for h in HEAD if h not in hd]
        if miss: return 'The form was changed. Missing column(s): ' + ', '.join(miss), {}
        open_ = {q[0]['problem_id']: q for q in s.groups()}; done = 0; left = {}; stamp = s.c.now().strftime('%Y%m%dT%H%M%S'); used = s.dir / 'used'; name = f'answers_{stamp}.xlsx'
        for v in ws.iter_rows(min_row=2, values_only=True):
            r = dict(zip(hd, v))
            if not r['Your decision'] or str(r['Your decision']).strip().upper() == 'LEAVE' or not r['No.']: continue
            q = open_.get(int(r['No.']))
            if not q: continue                                                                          # already solved by the source
            if q[0]['value'] != str(r['Value now'] or ''): left[q[0]['problem_id']] = dict(msg='The value changed after you decided. Please look again'); continue
            e, _ = s.decide(q, r['Your decision'], r['Correct value'], r['Your name'], r['Reason'], r['Every time? (yes)'], name)
            if e: left[q[0]['problem_id']] = dict(decision=r['Your decision'], value=r['Correct value'], every=r['Every time? (yes)'], name=r['Your name'], reason=r['Reason'], msg=e)
            else: done += 1
        causes = s.read_causes(book)
        if done or causes: used.mkdir(exist_ok=True); shutil.copyfile(s.path, used / name)
        return f'{done} decision(s) used' + (f', {causes} cause(s) confirmed' if causes else '') + (f', {len(left)} need another look' if left else ''), left

    # ------------------------------------------------------------ causes that AI found and a person confirms
    def open_causes(s):
        out = {}
        for r in s.db.execute("SELECT * FROM _problems WHERE status='OPEN' AND known=0 AND effect NOT IN ('WAITING','COPY DROPPED') ORDER BY problem_id"):
            r = dict(r); k = (r['table_name'], r['check_name'], r['column_name']); z = None if k in out else s.ai(r)
            if z: out[k] = (r, z)
        return out
    def cause_sheet(s, wb, yellow, lilac, blue):
        from openpyxl.styles import Alignment, Font
        w = wb.create_sheet('New causes'); w.append(CAUSE_HEAD)
        for r, z in s.open_causes().values():
            row = [r['problem_id'], r['check_name'], r['table_name'], r['column_name'], r['value'], z['cause'], z['prevent'], z['sure'], None, None, None, None]; w.append([None] * len(row)); n = w.max_row
            for i, v in enumerate(row, 1):
                e = w.cell(n, i, v); e.alignment = Alignment(wrap_text=True, vertical='top'); e.font = Font(name='Arial', size=10)
                if isinstance(v, str): e.data_type = 's'
                if 6 <= i <= 8: e.fill = lilac
                if 9 <= i <= 11: e.fill = yellow; e.number_format = '@'
        for e in w[1]: e.font = Font(name='Arial', size=10, bold=True, color='FFFFFF'); e.fill = blue; e.alignment = Alignment(wrap_text=True, vertical='center')
        for i, c in enumerate([6, 26, 22, 20, 24, 50, 40, 12, 14, 40, 18, 30]): w.column_dimensions[chr(65 + i)].width = c
        w.freeze_panes = 'C2'
    def read_causes(s, book):
        if 'New causes' not in book.sheetnames: return 0
        w = book['New causes']; hd = [str(x.value or '') for x in w[1]]; n = 0; have = {r['problem_id']: (r, z) for r, z in s.open_causes().values()}
        if any(h not in hd for h in CAUSE_HEAD[:11]): return 0
        for v in w.iter_rows(min_row=2, values_only=True):
            q = dict(zip(hd, v)); yes = str(q['Is this right? (yes)'] or '').strip().lower() in ('yes', 'y'); better = str(q['Better cause, if not'] or '').strip(); by = str(q['Your name'] or '').strip()
            if not (yes or len(better) >= 8) or len(by) < 2 or not str(q['No.'] or '').isdigit() or int(q['No.']) not in have: continue
            r, z = have[int(q['No.'])]; s.save_cause(r, better if len(better) >= 8 else z['cause'], z['prevent'], by); n += 1
        return n
    def save_cause(s, r, cause, prevent, by):
        p = s.home / 'settings' / 'confirmed_causes.json'; d = json.loads(p.read_text(encoding='utf-8')) if p.exists() else {'about': 'Causes that a person confirmed. They come before known_problems.json and cost no AI.', 'problems': []}; import re
        d['problems'].append(dict(match={'check': re.escape(r['check_name']), 'table': re.escape(r['table_name']), 'column': re.escape(r['column_name'] or '')}, cause=cause, prevent=prevent or 'Ask the data owner', owner=r['owner'], confirmed_by=by, confirmed_on=s.now()[:10])); t = p.with_suffix('.part'); t.write_text(json.dumps(d, indent=1, ensure_ascii=False), encoding='utf-8'); t.replace(p)
        s.db.execute("UPDATE _problems SET known=1, cause=?, prevent=? WHERE status='OPEN' AND table_name=? AND check_name=? AND column_name=?", (cause, prevent, r['table_name'], r['check_name'], r['column_name'])); s.db.commit(); s.c.i.event('CAUSE CONFIRMED', f"{r['check_name']} in {r['table_name']} by {by}"); s.c.i.db.commit()

def main(a=None):
    p = argparse.ArgumentParser(); p.add_argument('--home', default=str(I.HOME)); p.add_argument('--now'); q = p.add_subparsers(dest='cmd', required=True); q.add_parser('apply'); q.add_parser('form'); e = q.add_parser('set'); e.add_argument('problem_id', type=int); e.add_argument('decision', type=lambda v: v.upper()); e.add_argument('--value'); e.add_argument('--by', required=True); e.add_argument('--reason', required=True); e.add_argument('--every-time', action='store_true')
    a = p.parse_args(a); s = Desk(a.home, dt.datetime.fromisoformat(a.now) if a.now else None)
    if a.cmd == 'apply':
        m, left = s.apply(); print('Decisions:', m)
        if left: print('Decisions:', s.form(left))
        return 0
    if a.cmd == 'form': print('Decisions:', s.form()); return 0
    g = next((g for g in s.groups() if any(r['problem_id'] == a.problem_id for r in g)), None)
    if not g: print('No open problem with that number'); return 2
    e, m = s.decide(g, a.decision, a.value, a.by, a.reason, a.every_time); print(e or ('Done. ' + m)); return 2 if e else 0
if __name__ == '__main__': sys.exit(main())
