#!/usr/bin/env python3
"""Tests for the daily summary. No network, no tokens. Run: python3 code/test_summary.py [master.db]"""
import datetime as dt, json, re, shutil, sqlite3, sys, tempfile, unittest, warnings
from pathlib import Path
warnings.filterwarnings('ignore'); HERE = Path(__file__).resolve().parent; sys.path.insert(0, str(HERE)); sys.dont_write_bytecode = True; import summary as S
DB = Path(sys.argv.pop(1)) if len(sys.argv) > 1 else HERE.parent / '5_master' / 'master.db'
def ok(facts): g = {x['id']: x['text'] for x in facts}; return {'headline': 'Output is on plan', 'story': [{'text': g['output'].split('. ')[0], 'facts': ['output']}, {'text': g['quality'].split('. ')[0], 'facts': ['quality']}]}
class Base(unittest.TestCase):
    def setUp(s): s.h = Path(tempfile.mkdtemp()); (s.h / '5_master').mkdir(); (s.h / 'settings').mkdir(); (s.h / '5_master' / 'master.db').symlink_to(DB.resolve()); s.s = S.Summary(s.h, dt.datetime(2026, 12, 23, 7))
    def tearDown(s): shutil.rmtree(s.h, ignore_errors=True)
    def answer(s, change=None, **k):
        def send(r): s.sent = r; a = ok(r['facts']); change and change(a); return dict(ok=True, answer=a, tokens_in=900, tokens_out=200, **k)
        s.s.send = send
    def words(s): return [[x.text_frame.text for x in q.shapes if x.has_text_frame] for q in S.deck.Presentation(str(s.s.out)).slides]
    def note(s): return json.loads(s.s.note.read_text())
class Facts(Base):
    def test_figures_from_plain_sql(s):
        f = {x['id']: x['text'] for x in s.s.facts()}; c = sqlite3.connect(DB); d = s.s.day; q = lambda sql: c.execute(sql, (d.isoformat(),)).fetchone()[0] or 0
        s.assertTrue(f['output'].startswith(f"{q('SELECT SUM(packed_tablets) FROM packaging_operations WHERE date(finished_at)=?') / 1e5:,.1f} lakh")); s.assertIn(f"are {q('SELECT SUM(revenue_inr) FROM dispatches WHERE dispatch_date>=date(?1,?) AND date(dispatch_date)<=?1'.replace('?)', chr(39) + 'start of month' + chr(39) + ')')) / 1e5:,.1f} lakh", f['sales']); n = q("SELECT COUNT(*) FROM batches WHERE batch_status='RELEASED' AND date(qa_decision_at)=?"); s.assertTrue(f['quality'].startswith(f'{n} batch'))
    def test_actions_come_from_facts(s): f = s.s.facts(); a = s.s.actions(f); s.assertLessEqual(len(a), 5); s.assertTrue(set(a) <= {x['do'] for x in f}); b = [next(x['bad'] for x in f if x['do'] == t) for t in a]; s.assertEqual(b, sorted(b, reverse=True))
    def test_old_forecasts_are_not_used(s):
        (s.h / '6_analysis').mkdir(); p = s.h / '6_analysis' / 'today.json'; s.s.facts(); t = lambda n: dict(data_until=(s.s.day + dt.timedelta(n)).isoformat() + ' 00:00', machines=[dict(machine='TCP-02', name='Press', risk_7d=66.0, usual_7d=40.0)], lab=[], stock=[])
        p.write_text(json.dumps(t(1))); s.assertIn('machine', [x['id'] for x in s.s.facts()]); p.write_text(json.dumps(t(0))); s.assertNotIn('machine', [x['id'] for x in s.s.facts()])
    def test_slide_and_action_list_agree(s):
        """The same morning, the same material: both files must give the same advice."""
        import plan_data as D
        s.s.facts(); (s.h / '6_analysis').mkdir(); n = D.Numbers(s.h, s.s.now()); n.lock(); n.set['actions_on_the_page'] = 99
        base = dict(material='RM-1001', name='Metformin Hydrochloride', unit='kg', usable=900.0, use_per_day=300.0, days_left=3.0, risk_pct=90.0, lead_days=24.0, supplier='SUP-01')
        for action, in_test, on_order, same in (('TEST THE WAITING LOTS, THEN ORDER', 4000.0, 0.0, 'Test the waiting lots of Metformin Hydrochloride first'), ('CHASE THE OPEN ORDER', 0.0, 5000.0, 'Chase the open order for Metformin Hydrochloride'), ('ORDER TODAY, FAST DELIVERY', 0.0, 0.0, 'Order Metformin Hydrochloride'), ('ORDER TODAY', 0.0, 5000.0, 'Order Metformin Hydrochloride')):
            t = dict(data_until=(n.asof + dt.timedelta(1)).isoformat() + ' 00:00', machines=[], lab=[], stock=[dict(base, action=action, in_test=in_test, on_order=on_order)])
            (s.h / '6_analysis' / 'today.json').write_text(json.dumps(t))
            slide = next(x['do'] for x in s.s.facts() if x['id'] == 'stock'); rows = [r['what'] for r in n.actions() if 'Metformin' in r['what']]
            s.assertTrue(slide.startswith(same), slide); s.assertEqual(rows[0], same)
    def test_no_person_is_sent(s): r = None; f = s.s.facts(); r = json.dumps(s.s.request(f)); s.assertIsNone(re.search(r'EMP-?\d|employee|operator', r, re.I)); s.assertLess(len(r), 15000)
class Words(Base):
    def test_good_answer(s): s.answer(mailed=True); t = s.s.run(); s.assertIn('words by AI, 1,100 tokens, emailed', t); p = s.words(); s.assertEqual(p[0][0], 'Output is on plan')
    def bad(s, change, why): s.answer(change); t = s.s.run(); s.assertIn('words by Python', t); s.assertIn(why, t); s.assertNotEqual(s.words()[0][0], 'Output is on plan')
    def test_invented_number(s): s.bad(lambda a: a['story'][0].update(text='Output was 999.9 lakh tablets.'), 'the number 999.9 is not in the facts')
    def test_number_of_another_fact(s): s.bad(lambda a: a['story'][1].update(text=a['story'][0]['text'] + ' again'), 'is not in the facts')
    def test_number_as_word(s): s.bad(lambda a: a.update(headline='Twice the output of last week'), 'a number written as a word')
    def test_claim_of_compliance(s): s.bad(lambda a: a.update(headline='The plant is GMP compliant'), 'not allowed')
    def test_unknown_fact(s): s.bad(lambda a: a['story'][0].update(facts=['secret']), 'names no fact')
    def test_wrong_form(s): s.bad(lambda a: a.update(story='all fine'), 'wrong form')
    def test_script_in_text(s): s.bad(lambda a: a.update(headline='<script>x</script>'), 'not allowed')
    def test_n8n_away(s):
        def send(r): raise OSError('no network')
        s.s.send = send; s.assertIn('words by Python (OSError', s.s.run()); s.assertTrue(s.s.out.exists())
    def lost(s, answer):
        """The other side takes the message, but this computer never hears back. Then the next run."""
        ids = []
        def send(r): ids.append(r['request_id']); raise TimeoutError('timed out')
        s.s.send = send; t = s.s.run(); s.assertIn('the next run asks again', t); s.assertIn('words by Python', t); old = s.s.out.read_bytes(); s.answer(mailed=True); good = s.s.send
        def again(r): ids.append(r['request_id']); return answer(good, r)
        s.s.send = again; t = s.s.run(); s.assertEqual(ids[0], ids[1]); return t, old
    def test_lost_answer_is_not_sent_twice(s):
        def taken(good, r): raise S.Taken()
        t, old = s.lost(taken); s.assertIn('not sent twice', t); s.assertEqual(s.s.out.read_bytes(), old); s.assertEqual(s.note()['emailed'], 'earlier'); s.s.send = lambda r: s.fail('must not be called'); s.assertIn('nothing new', s.s.run())
    def test_message_that_never_arrived_is_sent_later(s): t, _ = s.lost(lambda good, r: good(r)); s.assertIn('words by AI', t); s.assertTrue(s.note()['emailed']); s.s.send = lambda r: s.fail('must not be called'); s.assertIn('nothing new', s.s.run())
    def test_it_stops_asking(s):
        n = []
        def send(r): n.append(r['request_id']); raise TimeoutError('timed out')
        s.s.send = send; [s.s.run() for _ in range(7)]; s.assertEqual((len(n), len(set(n))), (S.TRIES, 1))
    def test_switched_off_in_the_middle(s):
        def send(r): s.first = r['request_id']; raise KeyboardInterrupt
        s.s.send = send; s.assertRaises(KeyboardInterrupt, s.s.run); s.answer(); s.s.run(); s.assertEqual(s.sent['request_id'], s.first)
    def test_a_clear_no_is_not_asked_again(s):
        def send(r): raise ValueError('refused: bad facts')
        s.s.send = send; s.s.run(); s.s.send = lambda r: s.fail('must not be called'); s.assertIn('nothing new', s.s.run())
    def test_a_new_day_gets_a_new_number(s): s.s.facts(); s.s.wait.parent.mkdir(exist_ok=True); s.s.wait.write_text(json.dumps(dict(data_day='2026-01-01', request_id='20260101T000000-aaaaaaaa', tries=1, open=True))); s.answer(); s.s.run(); s.assertNotEqual(s.sent['request_id'], '20260101T000000-aaaaaaaa')
    def test_real_answers_over_http(s):
        import http.server, threading, subprocess as sp
        class H(http.server.BaseHTTPRequestHandler):
            say = (400, {'ok': False, 'errors': ['this message was already sent']})
            def log_message(x, *a): pass
            def do_POST(x): x.rfile.read(int(x.headers['Content-Length'])); b = json.dumps(H.say[1]).encode(); x.send_response(H.say[0]); x.send_header('Content-Length', str(len(b))); x.end_headers(); x.wfile.write(b)
        h = http.server.HTTPServer(('127.0.0.1', 0), H); threading.Thread(target=h.serve_forever, daemon=True).start(); sp.run(['openssl', 'genrsa', '-out', str(s.h / 'settings/signing_key.pem'), '2048'], check=True, capture_output=True); s.s.address = lambda: f'http://127.0.0.1:{h.server_port}/'
        try:
            s.assertRaises(S.Taken, s.s.send, {}); H.say = (400, {'ok': False, 'errors': ['bad facts']}); s.assertRaises(ValueError, s.s.send, {}); H.say = (500, {}); s.assertRaises(OSError, s.s.send, {}); H.say = (200, {'ok': True, 'answer': None}); s.assertTrue(s.s.send({})['ok'])
        finally: h.shutdown(); h.server_close()
    def test_ai_off(s): (s.h / 'settings' / 'ai.json').write_text('{"on": false}'); s.s.send = lambda r: s.fail('must not be called'); s.assertIn('AI is switched off', s.s.run())
    def test_one_call_a_day(s): s.answer(); s.s.run(); s.s.send = lambda r: s.fail('must not be called'); s.assertIn('nothing new', s.s.run()); s.answer(); s.assertIn('words by AI', s.s.run(again=True))
    def test_fault_keeps_the_old_deck(s): s.answer(); s.s.run(); old = s.s.out.read_bytes(); p = s.h / '5_master' / 'master.db'; p.unlink(); p.write_text('x' * 5000); s.assertEqual(S.main(['--home', str(s.h), 'run', '--again']), 1); s.assertEqual(s.s.out.read_bytes(), old); s.assertEqual(s.note()['result'], 'FAILED'); import intake as I; i = I.Intake.__new__(I.Intake); i.home = s.h; s.assertEqual([x['state'] for x in i.questions(dt.date(2026, 12, 22))], ['SUMMARY FAILED'])
class Deck(Base):
    def forecast(s): (s.h / '6_analysis').mkdir(); s.s.facts(); (s.h / '6_analysis' / 'today.json').write_text(json.dumps(dict(data_until=(s.s.day + dt.timedelta(1)).isoformat() + ' 00:00', machines=[dict(machine=f'TCP-0{i}', name='Press', risk_7d=66.0 - i * 9, usual_7d=40.0) for i in range(1, 7)], lab=[], stock=[])))
    def test_charts_are_real_and_right(s):
        s.forecast(); s.answer(); s.s.run(); p = S.deck.Presentation(str(s.s.out)); s.assertEqual(len(p.slides), 6); c = [x.chart for q in p.slides for x in q.shapes if x.has_chart]; s.assertEqual(len(c), 4); d = s.s.day; v = c[0].plots[0].series[0].values; s.assertEqual(len(v), 14)
        s.assertAlmostEqual(v[13], sqlite3.connect(DB).execute('SELECT SUM(packed_tablets) FROM packaging_operations WHERE date(finished_at)=?', (d.isoformat(),)).fetchone()[0] / 1e5, 1); s.assertAlmostEqual(sum(c[1].plots[0].series[0].values), sqlite3.connect(DB).execute("SELECT SUM(revenue_inr) FROM dispatches WHERE dispatch_date>=date(?1,'start of month') AND date(dispatch_date)<=?1", (d.isoformat(),)).fetchone()[0] / 1e5, 1)
    def test_without_forecasts_there_is_no_risk_slide(s): s.answer(); s.s.run(); w = s.words(); s.assertEqual(len(w), 5); s.assertNotIn('risk', ' '.join(q[0] for q in w))
    def test_nothing_runs_off_the_slide(s):
        s.forecast(); s.answer(lambda a: a.update(headline='W' * 20 + ' a long headline that goes on and on so that it needs two lines on the first slide of all')); s.s.run(); p = S.deck.Presentation(str(s.s.out)); [s.assertTrue(x.left >= 0 and x.top >= 0 and x.left + x.width <= p.slide_width and x.top + x.height <= p.slide_height, x.name) for q in p.slides for x in q.shapes]
    def test_synthetic_label_on_every_slide(s): s.answer(); s.s.run(); p = S.deck.Presentation(str(s.s.out)); s.assertTrue(all('Synthetic data' in ' '.join(x.text_frame.text for x in q.slide_layout.shapes if x.has_text_frame) for q in p.slides))
    def test_every_day_is_kept(s): s.answer(); s.s.run(); s.assertTrue((s.h / '7_mis' / 'archive' / f'Daily_Summary_{s.s.day}.pptx').exists())
    def test_new_day_makes_a_new_deck(s): s.answer(); s.s.run(); n = s.note(); n['data_day'] = '2026-01-01'; s.s.note.write_text(json.dumps(n)); s.assertIn('words by AI', s.s.run())
    def test_open_in_powerpoint(s): s.answer(); s.s.run(); old = s.s.out.read_bytes(); q = s.h / '7_mis' / '~$Daily_Summary.pptx'; q.write_text(''); s.s.send = lambda r: s.fail('must not be called'); s.assertIn('open in PowerPoint', s.s.run(again=True)); s.assertEqual(s.s.out.read_bytes(), old); q.unlink(); s.answer(); s.assertIn('words by AI', s.s.run())
    def test_your_own_template_is_used(s): s.answer(); s.s.run(); t = s.h / 'settings' / 'summary_template.pptx'; p = S.deck.Presentation(str(t)); p.core_properties.keywords = 'mine'; p.save(str(t)); s.s.run(again=True); s.assertEqual(S.deck.Presentation(str(s.s.out)).core_properties.keywords, 'mine')
if __name__ == '__main__': unittest.main(argv=['x'])
