#!/usr/bin/env python3
"""Daily summary, 7_mis/Daily_Summary.pptx: what happened yesterday, and what to do today. Last step of every scheduled run.

  python3 code/summary.py run           make it, once for each new data day
  python3 code/summary.py run --again   make it again for the same day
  python3 code/summary.py facts         show the facts, send nothing
  python3 code/summary.py status

Python works out every figure and every action. AI only writes the headline and a short story from those facts.
A sentence with a number that is not in the facts is thrown away. Without AI, Python's own sentences are used, so the deck always comes. Every day's deck is also kept in 7_mis/archive.
"""
import argparse, base64, datetime as dt, json, os, re, shutil, subprocess, sys, time, urllib.error, urllib.request, uuid, zipfile
from pathlib import Path
import intake as I, mis as M, finance as F, deck
from mis import PRODUCT, day, fy_start, month_end
VERSION = 1; NAME = dict(PRODUCT); NUM = re.compile(r'\d+(?:,\d{2,3})*(?:\.\d+)?'); BANNED = re.compile(r'complian|certif|GMP|FDA|regulat|guarante|https?:|@|<|>', re.I)
MANY = 'two three four five six seven eight nine ten eleven twelve twenty thirty forty fifty hundred thousand half double twice triple quarter'.split()
f1 = lambda v: f'{v:,.1f}'; f2 = lambda v: f'{v:,.2f}'; f0 = lambda v: f'{v:,.0f}'
URGENT = ['safety', 'batch', 'stock', 'machine', 'quality', 'cost', 'data', 'sales', 'payables', 'output', 'breakdown']                       # what cannot wait comes first
urgent = lambda x: (-x['bad'], URGENT.index(x['id']))
def plural(n, one, many=None): return f'{n:,.0f} ' + (one if round(n) == 1 else many or one + 's')

def check_text(text, facts, limit):
    """Returns why a sentence cannot be used, or None. Every number must stand in the facts it is based on."""
    if not isinstance(text, str) or not 5 <= len(text.strip()) <= limit: return 'wrong length'
    if BANNED.search(text): return 'a word or sign that is not allowed'
    if any(re.search(rf'\b{w}\b', text, re.I) and not re.search(rf'\b{w}\b', facts, re.I) for w in MANY): return 'a number written as a word'
    have = {float(x.replace(',', '')) for x in NUM.findall(facts)}; bad = [x for x in NUM.findall(text) if float(x.replace(',', '')) not in have]
    return f'the number {bad[0]} is not in the facts' if bad else None

class Taken(Exception): pass                                                                              # the other side has this message already
TRIES = 4
class Summary:
    def __init__(s, home=M.HOME, now=None): s.home = Path(home); s.fixed = now; s.out = s.home / '7_mis' / 'Daily_Summary.pptx'; s.today = {}; s.note = s.home / '7_mis' / 'summary_status.json'; s.wait = s.home / '7_mis' / 'summary_sending.json'
    def now(s): return s.fixed or dt.datetime.now()

    # ------------------------------------------------------------ facts: Python only
    def facts(s):
        """List of dict(id, area, text, bad, do). bad: 0 fine, 1 watch, 2 act today. do: the action, or None."""
        m = s.m = F.Finance(s.home); m.read(); d = s.day = m.asof; a = d.replace(day=1); v = lambda k, x=d, y=d: m.value(k, x, y) or 0; mtd = lambda k: v(k, a, d); out = []; days, full = d.day, month_end(d).day
        def add(i, area, text, bad=0, do=None): out.append(dict(id=i, area=area, text=text, bad=bad, do=do))
        pk, plan, ach = v('packed'), mtd('plan'), mtd('ach'); add('output', 'Production', f'{f1(pk)} lakh tablets were packed. The month stands at {f1(mtd("packed"))} lakh against {f1(plan)} lakh planned so far, which is {f1(ach)}%.' if plan else f'{f1(pk)} lakh tablets were packed.', 1 if plan and ach < 90 else 0)
        rel, rej = v('rel'), v('rej'); add('quality', 'Quality', f'{plural(rel, "batch", "batches")} released and {f0(rej)} rejected. {plural(mtd("rej"), "batch", "batches")} rejected this month, {f1(mtd("rejp"))}% of all decisions.', 2 if rej else 0, f'Review the {plural(rej, "rejected batch", "rejected batches")} with QA' if rej else None)
        hurt, lost, fire = v('Yin'), v('Ylt'), v('Yfi')                                                      # only numbers: who was hurt stays in the plant
        if hurt or fire: add('safety', 'Safety', ' '.join(([f'{plural(hurt, "injury", "injuries")} on this day' + (f', {f0(lost)} with lost time.' if lost else ', none with lost time.')] if hurt else []) + ([f'{plural(fire, "fire")} on this day.'] if fire else [])), 2, 'Go through the event with the shift and agree the safety action')
        w = s.m.q("SELECT equipment_id, SUM(duration_minutes)/60.0 h FROM equipment_downtime WHERE downtime_category='BREAKDOWN' AND date(started_at)=? AND ended_at IS NOT NULL GROUP BY 1 ORDER BY 2 DESC LIMIT 1", d.isoformat()); h = v('brh') + v('but'); add('breakdown', 'Engineering', f'Breakdowns took {f1(h)} hours.' + (f' The longest was {f1(w[0][1])} hours on {w[0][0]}.' if w else ''), 1 if h >= 8 else 0)
        rev = mtd('rev'); bud = sum(v(f'Br{p}', a, d) for p, _ in PRODUCT)
        if bud:
            rate, need = rev / days, max(0, bud - rev) / (full - days) if full > days else 0; low = rev < bud * days / full; worst = min(PRODUCT, key=lambda q: mtd(f'r{q[0]}') - v(f'Br{q[0]}', a, d) * days / full); gap = v(f'Br{worst[0]}', a, d) * days / full - mtd(f'r{worst[0]}')
            add('sales', 'Sales', f'Sales this month are {f1(rev)} lakh rupees against a full-month budget of {f1(bud)}.' + (f' The run rate is {f1(rate)} a day and the days left need {f1(need)} a day.' if full > days else '') + (f' {worst[1]} is furthest behind, by {f1(gap)} lakh.' if gap > 0 else ''), 1 if low else 0, f'Push {worst[1]} orders; it is {f1(gap)} lakh behind budget to date' if low and gap > 0 else None)
        else: add('sales', 'Sales', f'Sales this month are {f1(rev)} lakh rupees.')
        over = sorted(((mtd(k) > v(f'Y{k}', a, d), mtd(k) - v(f'Y{k}', a, d) * days / full, k) for k in F.PLANT if v(f'Y{k}', a, d)), reverse=True)              # a cost that has used its whole month comes first
        if over and over[0][1] > .5: _, g, k = over[0]; b = v(f'Y{k}', a, d); add('cost', 'Cost', f'{F.HEADS[k]} ' + ('has already used its budget for the whole month' if mtd(k) > b else 'is the cost furthest over budget') + f': {f1(mtd(k))} lakh so far against {f1(b)}' + ('.' if mtd(k) > b else ' for the whole month.'), 2 if mtd(k) > b else 1, f'Ask for the reason behind {F.HEADS[k].lower()} cost; ' + ('the full-month budget is already used' if mtd(k) > b else f'it is {f1(g)} lakh over budget to date'))
        due, ov = v('due'), v('ovd'); add('payables', 'Finance', f'Suppliers are owed {f1(due)} lakh, of which {f1(ov)} lakh is overdue.', 1 if ov >= 5 else 0, f'Clear or explain {f1(ov)} lakh of overdue supplier invoices' if ov >= 5 else None)
        out += s.forecast(d); out += s.data(d); m.db.close(); return out
    def forecast(s, d):
        """The day's results of the analysis step, only when they are for the same data day."""
        try: t = json.loads((s.home / '6_analysis' / 'today.json').read_text(encoding='utf-8'))
        except (OSError, ValueError): return []
        if day(t.get('data_until')) != d + dt.timedelta(days=1): return []
        s.today = t
        out = []; q = sorted((x for x in t.get('machines', []) if x['risk_7d'] >= 40 and x['risk_7d'] >= x['usual_7d'] * 1.2), key=lambda x: -x['risk_7d'])
        if q: x = q[0]; out.append(dict(id='machine', area='Forecast', text=f"{x['machine']} ({x['name']}) has a {f0(x['risk_7d'])}% chance of a wear breakdown in the next 7 days; its usual level is {f0(x['usual_7d'])}%.", bad=2, do=f"Inspect {x['machine']} at the next changeover"))
        q = [x for x in t.get('lab', []) if x['fail_pct'] >= 50]
        if q: x = q[0]; out.append(dict(id='batch', area='Forecast', text=f"Batch {x['batch']} ({NAME.get(x['product'], x['product'])}) has a {f0(x['fail_pct'])}% chance of failing dissolution; {f1(x['dissolution'])}% is expected.", bad=2, do=f"Test batch {x['batch']} first in the laboratory"))
        q = sorted((x for x in t.get('stock', []) if x['risk_pct'] >= 25), key=lambda x: x['days_left'])
        if q:
            x = q[0]; todo = str(x['action']); name = x['name']
            if todo.startswith('TEST'): also, do = f"{f0(x['in_test'])} {x['unit']} waiting in the laboratory", f'Test the waiting lots of {name} first'
            elif todo.startswith('CHASE'): also, do = f"{f0(x['on_order'])} {x['unit']} on order", f"Chase the open order for {name} with {x['supplier']}"
            else: also, do = f"{f0(x['on_order'])} {x['unit']} on order", f'Order {name}'
            out.append(dict(id='stock', area='Stock', text=f"{name} covers {f1(x['days_left'])} days at normal use, with {also}.", bad=2 if x['days_left'] < 7 else 1, do=do))
        return out
    def data(s, d):
        import sqlite3
        p = s.home / 'logs' / 'intake.db'
        if not p.exists(): return []
        c = sqlite3.connect(f'file:{p}?mode=ro', uri=True); q = c.execute("SELECT source, data_day FROM source_days WHERE state IN ('MISSING','HELD','NOT USABLE','CHECK FAILED') ORDER BY data_day DESC").fetchall(); c.close(); new = [x for x in q if x[1] == d.isoformat()]
        if not q: return [dict(id='data', area='Data', text='All expected files are in.', bad=0, do=None)]
        return [dict(id='data', area='Data', text=f'{plural(len(q), "daily file")} still missing or not usable, {f0(len(new))} of them for this day.', bad=2 if new else 1, do='Ask for ' + ', '.join(f'{a} of {day(b):%d %b}' for a, b in q[:3]))]

    # ------------------------------------------------------------ words
    def plain(s, facts):
        """Python's own words, used when AI is off, cannot be reached or got something wrong."""
        top = sorted(facts, key=urgent); act = [x for x in top if x['bad'] == 2]
        return dict(headline=f'{plural(len(act), "matter")} to act on today' if act else 'A normal day, nothing urgent', story=[x['text'] for x in top[:4]], by='Python')
    def request(s, facts): return dict(purpose='daily_summary', version=VERSION, plant_id='PH01', request_id=f'{s.now():%Y%m%dT%H%M%S}-{uuid.uuid4().hex[:8]}', sent_at=dt.datetime.now(dt.timezone.utc).strftime('%Y-%m-%dT%H:%M:%SZ'), data_day=s.day.isoformat(), facts=[{k: x[k] for k in ('id', 'area', 'text', 'bad')} for x in facts], actions=s.actions(facts), plain=s.plain(facts))
    def actions(s, facts): return [x['do'] for x in sorted(facts, key=urgent) if x['do']][:5]
    def judge(s, a, facts):
        """Keeps the AI text only if all of it passes. Half a story is worse than a plain one."""
        if not isinstance(a, dict): return None, 'no answer'
        by = {x['id']: x['text'] for x in facts}; everything = ' '.join(by.values()); why = check_text(a.get('headline'), everything, 110); story = a.get('story')
        if why: return None, f'headline: {why}'
        if not isinstance(story, list) or not 2 <= len(story) <= 5: return None, 'the story has the wrong form'
        for q in story:
            ids = q.get('facts') if isinstance(q, dict) else None
            if not isinstance(ids, list) or not ids or any(i not in by for i in ids): return None, 'a sentence names no fact'
            why = check_text(q.get('text'), ' '.join(by[i] for i in ids), 260)
            if why: return None, why
        return dict(headline=a['headline'].strip(), story=[q['text'].strip() for q in story], by='AI'), ''
    def address(s):
        p = s.home / 'settings' / 'local.json'; mine = json.loads(p.read_text(encoding='utf-8')) if p.exists() else {}; u = os.environ.get('PLANT_SUMMARY_URL') or mine.get('summary_url')
        if u and not u.startswith('https://'): raise ValueError('the address must start with https://')
        return u
    def send(s, r):
        key = s.home / 'settings' / 'signing_key.pem'; u = s.address()
        if not u: raise ValueError('no summary_url in settings/local.json')
        if not key.exists(): raise ValueError('settings/signing_key.pem is missing')
        p = json.dumps(r, ensure_ascii=True, separators=(',', ':')); sig = subprocess.run(['openssl', 'dgst', '-sha256', '-sign', str(key)], input=p.encode(), capture_output=True, check=True, timeout=20).stdout
        q = urllib.request.Request(u, data=json.dumps({'payload': p, 'signature': base64.b64encode(sig).decode()}).encode(), headers={'Content-Type': 'application/json', 'User-Agent': 'plant-intake/' + I.VERSION}, method='POST')
        try:
            with urllib.request.urlopen(q, timeout=90) as a: b = json.loads(a.read(100000))
        except urllib.error.HTTPError as e:
            if e.code >= 500: raise                                                                       # a fault over there; asked again later
            try: b = json.loads(e.read(100000))
            except ValueError: raise ValueError(f'refused with code {e.code}')
            if not isinstance(b, dict) or b.get('ok') is not False: raise ValueError(f'refused with code {e.code}')
        if 'already sent' in ' '.join(map(str, b.get('errors') or [])): raise Taken()
        if b.get('ok') is False: raise ValueError('refused: ' + '; '.join(map(str, b.get('errors', [])))[:160])
        return b

    def sending(s):
        """The message that got no answer yet. It goes out again with the same number, so the other side can refuse it if it came through, and nobody gets the email twice."""
        try: d = json.loads(s.wait.read_text(encoding='utf-8')); return d if d['data_day'] == s.day.isoformat() and re.fullmatch(r'\d{8}T\d{6}-[0-9a-f]{8}', d['request_id']) else None
        except (OSError, ValueError, KeyError, TypeError): return None
    def hold(s, request_id, tries, open_): s.wait.parent.mkdir(exist_ok=True); s.wait.write_text(json.dumps(dict(data_day=s.day.isoformat(), request_id=request_id, tries=tries, open=open_)), encoding='utf-8')

    # ------------------------------------------------------------ the deck
    def run(s, again=False):
        old = {}
        if s.note.exists():
            try: old = json.loads(s.note.read_text(encoding='utf-8'))
            except ValueError: pass
        facts = s.facts()
        before = None if again else s.sending(); same = old.get('data_day') == s.day.isoformat() and old.get('result') == 'OK' and s.out.exists() and not again
        if same and not (before and before.get('open') and before.get('tries', 0) < TRIES): return f'nothing new since {s.day:%d %b}, no AI used'
        for x in ('~$' + s.out.name, '~$' + s.out.name[2:]):
            if (s.out.parent / x).exists() and time.time() - (s.out.parent / x).stat().st_mtime < 86400: s.save('WAITING', 'the deck is open in PowerPoint'); return 'Daily_Summary.pptx is open in PowerPoint, so it was left alone. Close it and the next run makes it again'
        words, why, used, mailed = s.plain(facts), 'AI is switched off in settings/ai.json', 0, False; p = s.home / 'settings' / 'ai.json'; on = json.loads(p.read_text(encoding='utf-8')).get('on', True) if p.exists() else True
        if on:
            try:
                q = s.request(facts); k = 1
                if before and before.get('open'): q['request_id'], k = before['request_id'], before.get('tries', 0) + 1
                s.hold(q['request_id'], k, True); r = s.send(q); s.hold(q['request_id'], k, False); n = lambda k: int(r[k]) if isinstance(r.get(k), (int, float)) and 0 <= r[k] < 1e7 else 0; used = n('tokens_in') + n('tokens_out'); mailed = r.get('mailed') is True; good, why = s.judge(r.get('answer'), facts); words = good or words; why = why or str(r.get('note', ''))[:200] if not good else ''
            except Taken:
                s.hold(q['request_id'], k, False); mailed = 'earlier'; why = 'the message came through earlier, but its answer was lost; it was not sent twice'
                if same: old.update(message=why, emailed='earlier'); s.note.write_text(json.dumps(old, indent=1), encoding='utf-8'); return f'{why}. The slides keep the plain words'
            except ValueError as e: why = f'{type(e).__name__}: {e}'[:200]; s.wait.exists() and s.hold(q['request_id'], k, False)      # a clear no; asking again would not help
            except Exception as e:
                why = f'{type(e).__name__}: {e}'[:200] + ('' if k >= TRIES else '; the next run asks again')
                if same: old.update(message=why); s.note.write_text(json.dumps(old, indent=1), encoding='utf-8'); return f'still no answer ({why})'
        s.out.parent.mkdir(exist_ok=True); t = s.out.with_name('building_summary.pptx'); n = deck.build(s, facts, words, t)
        with zipfile.ZipFile(t) as z:
            if z.testzip() or n < 5: raise RuntimeError('the new deck is not whole')
        (s.out.parent / 'archive').mkdir(exist_ok=True); shutil.copyfile(t, s.out.parent / 'archive' / f'Daily_Summary_{s.day}.pptx'); os.replace(t, s.out)
        s.save('OK', why, data_day=s.day.isoformat(), slides=n, words=words['by'], tokens=used, emailed=mailed, facts=facts, story=words)
        return f"Daily_Summary.pptx for {s.day:%d %b %Y}, {n} slides, {len(s.actions(facts))} action(s), words by {words['by']}" + (f' ({why})' if why else f', {used:,} tokens') + (', emailed' if mailed else '')
    def save(s, result, message='', **k): s.note.parent.mkdir(exist_ok=True); s.note.write_text(json.dumps(dict(at=f'{s.now():%Y-%m-%d %H:%M:%S}', result=result, message=message, **k), indent=1), encoding='utf-8')
def main(a=None):
    p = argparse.ArgumentParser(); p.add_argument('--home', default=str(M.HOME)); p.add_argument('--now'); q = p.add_subparsers(dest='cmd', required=True); r = q.add_parser('run'); r.add_argument('--again', action='store_true'); q.add_parser('facts'); q.add_parser('status'); a = p.parse_args(a); s = Summary(a.home, dt.datetime.fromisoformat(a.now) if a.now else None)
    try: print('Summary:', s.run(a.again) if a.cmd == 'run' else json.dumps(s.facts(), indent=1) if a.cmd == 'facts' else s.note.read_text(encoding='utf-8') if s.note.exists() else 'not made yet'); return 0
    except Exception as e:
        if a.cmd == 'run': s.save('FAILED', f'{type(e).__name__}: {e}'[:300])
        print(f'SUMMARY FAILED ({type(e).__name__}: {e}). The old deck is still there', file=sys.stderr); return 1
if __name__ == '__main__': sys.exit(main())
