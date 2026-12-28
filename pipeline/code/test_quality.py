#!/usr/bin/env python3
"""Tests for the links to source systems, the dataset register, the monitor, and four hard days. Run: python3 code/test_quality.py"""
import http.server, threading, urllib.parse
import test_fix_load as F
from test_fix_load import *
import connect as K, monitor as Q, register as R
class Fake(http.server.BaseHTTPRequestHandler):                                                          # a small stand-in for SAP on this computer
    seen = []; mode = 'good'
    def log_message(s, *a): pass
    def do_GET(s):
        Fake.seen.append((s.command, urllib.parse.unquote(s.path), s.headers.get('Authorization'))); host = f'http://127.0.0.1:{s.server.server_port}'
        if Fake.mode == 'down': s.send_error(503); return
        if Fake.mode == 'redirect': s.send_response(302); s.send_header('Location', 'http://127.0.0.1:1/x'); s.end_headers(); return
        two = 'skip' in s.path; d = {'d': {'results': [{'Order': 3}] if two else [{'Order': 1}, {'Order': 2}]}}
        if not two: d['d']['__next'] = ('http://localhost:1' if Fake.mode == 'other' else host) + '/API_X/A_Y?skip=2'
        b = b'<html>' if Fake.mode == 'html' else json.dumps(d).encode(); s.send_response(200); s.send_header('Content-Length', str(len(b))); s.end_headers(); s.wfile.write(b)
class Links(unittest.TestCase):
    def setUp(s):
        s.h = Path(tempfile.mkdtemp()); (s.h / 'settings').mkdir(); shutil.copy(HERE.parent / 'settings/sources.json', s.h / 'settings'); s.srv = http.server.HTTPServer(('127.0.0.1', 0), Fake); threading.Thread(target=s.srv.serve_forever, daemon=True).start(); Fake.seen = []; Fake.mode = 'good'; os.environ.update(T_USER='reader', T_PASS='not-a-real-secret'); s.c = dict(name='orders', system='SAP', kind='odata', enabled=True, approved_by='Test person', approved_on='2026-12-09', base_url=f'http://127.0.0.1:{s.srv.server_port}', service='API_X', entity='A_Y', changed_field='ChangedOn', plant_field='Plant', user_name_in='T_USER', password_in='T_PASS')
    def tearDown(s): s.srv.shutdown(); s.srv.server_close(); shutil.rmtree(s.h, ignore_errors=True); os.environ.pop('T_USER', None); os.environ.pop('T_PASS', None)
    def go(s, h='07:00', **k): (s.h / 'settings/connectors.json').write_text(json.dumps(dict(plants=['PH01'], connectors=[{**s.c, **k}]))); return K.Links(s.h, dt.datetime.fromisoformat(f'2026-12-10T{h}')).run()
    def test_shipped_settings_are_all_off(s): d = json.loads((HERE.parent / 'settings/connectors.json').read_text()); s.assertFalse(any(c['enabled'] for c in d['connectors'])); s.assertFalse(any(c.get('approved_by') or c.get('base_url') for c in d['connectors']))
    def test_off_means_no_call(s): s.assertEqual(s.go(enabled=False), []); s.assertEqual(Fake.seen, [])
    def test_no_approval_no_call(s): s.assertEqual(s.go(approved_by='')[0][1], 'BLOCKED'); s.assertEqual(Fake.seen, [])
    def test_no_password_no_call(s): os.environ.pop('T_PASS'); s.assertEqual(s.go()[0][1], 'BLOCKED'); s.assertEqual(Fake.seen, [])
    def test_reads_every_page_and_keeps_it(s):
        r = s.go()[0]; s.assertEqual((r[1], r[2]), ('OK', 3)); f = list((s.h / '0_staging/orders').iterdir()); d = json.loads(f[0].read_text()); s.assertEqual([x['Order'] for x in d['records']], [1, 2, 3]); s.assertEqual((d['plants'], d['extracted_at']), (['PH01'], '2026-12-10 07:00:00')); s.assertEqual({x[0] for x in Fake.seen}, {'GET'}); s.assertIn("Plant eq 'PH01'", Fake.seen[0][1]); s.assertNotIn('ChangedOn', Fake.seen[0][1])
        Fake.seen = []; s.go('08:00'); s.assertIn("ChangedOn ge datetime'2026-12-09T07:00:00'", Fake.seen[0][1]); s.assertEqual(len(list((s.h / '0_staging/orders').iterdir())), 2)
    def test_failed_connection_is_logged(s): Fake.mode = 'down'; s.assertEqual(s.go()[0][1], 'FAILED'); s.assertFalse((s.h / '0_staging').exists()); Fake.mode = 'good'; s.assertEqual(s.go('08:00')[0][1], 'OK'); s.assertNotIn('ChangedOn', Fake.seen[1][1])
    def test_unsafe_answers_are_refused(s):
        for m in ('redirect', 'other', 'html'): Fake.mode = m; s.assertEqual(s.go()[0][1], 'FAILED', m)
        s.assertFalse((s.h / '0_staging').exists())
    def test_only_https_outside_this_computer(s): r = s.go(base_url='http://sap.example.com')[0]; s.assertEqual(r[1], 'FAILED'); s.assertIn('https', r[3])
    def test_names_cannot_carry_a_command(s): s.assertEqual(s.go(entity='A_Y/$batch?x=1')[0][1], 'FAILED'); s.assertEqual(Fake.seen, [])
    def test_password_is_never_written(s):
        s.go(); Fake.mode = 'down'; s.go('08:00')
        for p in s.h.rglob('*'):
            if p.is_file(): s.assertNotIn(b'not-a-real-secret', p.read_bytes(), p)
    def test_folder_takes_known_files_once(s):
        e = s.h / 'export'; e.mkdir(); (e / 'PH01_utilities.csv').write_text('a'); (e / 'PH01_hr_attendance_2026-12-09.csv').write_text('b'); (e / 'holiday.csv').write_text('c'); (e / '~$x.xlsx').write_text(''); k = dict(kind='folder', folder=str(e)); r = s.go(**k)[0]; s.assertEqual((r[1], r[2]), ('OK', 2)); s.assertIn('holiday.csv', r[3]); s.assertEqual(s.go('08:00', **k)[0][2], 0); s.assertEqual((e / 'PH01_utilities.csv').read_text(), 'a')
        (e / 'PH01_utilities.csv').write_text('new'); r = s.go('09:00', **k)[0]; s.assertIn('waiting', r[3]); s.assertEqual(next((s.h / '0_landing').rglob('PH01_utilities.csv')).read_text(), 'a')      # the older file is not saved yet, so it stays
    def test_folder_that_is_gone(s): s.assertEqual(s.go(kind='folder', folder=str(s.h / 'gone'))[0][1], 'FAILED')
class Register(Base2):
    def setUp(s): super().setUp(); s.with_master()
    def test_every_table_is_listed_and_true(s):
        reg, links, _ = R.build(s.dir); s.assertEqual(len(reg), 53); s.assertEqual(len({r['Dataset_ID'] for r in reg}), 53); w = openpyxl.load_workbook(s.dir / '12_quality/Dataset_Register.xlsx'); s.assertEqual(w['Register'].max_row, 54)
        for r in reg: s.assertEqual(r['Rows_Now'], s.m(f"SELECT COUNT(*) FROM {r['Table_Name']}")[0][0]); s.assertEqual(r['Primary_Key'], [c[1] for c in s.m(f"PRAGMA table_info({r['Table_Name']})") if c[5]][0])
        s.assertEqual({(a, b, c) for a, b, c, _ in links}, {(r['Table_Name'], *x.split(' > ')) for r in reg if r['Foreign_Keys'] != 'None' for x in r['Foreign_Keys'].split(', ')}); s.assertEqual({r['Availability_Status'] for r in reg} - {'AVAILABLE, SYNTHETIC', 'NO DATA YET'}, set())
    def test_catalogue_is_compared_and_nothing_is_invented(s):
        p = s.dir / 'list.csv'; p.write_text('No,File Name,Description\n1,batches.csv,Batch records\n2,Purchase_Order_Data.xlsx,Purchase orders\n3,Freight_Truck_GPS.csv,Truck position\n4,batches.csv,Batch records\n'); _, _, n = R.build(s.dir, p); s.assertEqual([x[4][:4] for x in n], ['SAME', 'LIKE', 'NOT ', 'SAME']); s.assertEqual((n[0][5], n[1][5], n[2][5]), ('batches', 'purchase_orders', '')); s.assertEqual(n[3][7], 'Repeats line 1'); s.assertEqual({x[8] for x in n}, {''})
        q = s.dir / 'list.txt'; q.write_text('## Quality\n1. PH01_qc_results.csv - test results\n2. Truck_Fuel.csv\n'); s.assertEqual([(x[1], x[3], x[4][:4]) for x in R.build(s.dir, q)[2]], [('PH01_qc_results.csv', 'Quality', 'SAME'), ('Truck_Fuel.csv', 'Quality', 'NOT ')])
    def test_empty_catalogue_stops(s): p = s.dir / 'e.txt'; p.write_text('hello\n'); s.assertRaises(SystemExit, R.build, s.dir, p)
class HardDays(Base2):
    def setUp(s): super().setUp(); s.with_master()
    def clear(s): c = sqlite3.connect(s.dir / 'logs/intake.db'); c.execute('DELETE FROM outbox'); c.commit(); c.close()                    # tests have no alarm service
    def mon(s): return Q.Monitor(s.dir, at(D2, '10:00')).run()
    def test_good_day(s):
        s.new(); s.load(); s.clear(); d = s.mon(); s.assertEqual((d['received'], d['expected'], d['failed'], d['missing']), (9, 9, [], []) if d['expected'] == 9 else (10, 10, [], [])); s.assertEqual(d['records'], s.m("SELECT SUM(rows) FROM data_quality_daily WHERE data_day='2026-12-09'")[0][0]); s.assertGreater(d['new'], 1000); s.assertEqual(d['held_rows'], 0); s.assertEqual(d['result'], 'OK'); h = (s.dir / '12_quality/Monitor.html').read_text(); s.assertIn('synthetic', h); s.assertEqual(h.count('class="t '), 12); s.assertEqual(openpyxl.load_workbook(s.dir / '12_quality/Data_Quality_Report.xlsx').sheetnames[0], 'Summary')
    def test_missing_file_is_shown(s): s.path(RM).unlink(); s.new(); s.load(); d = s.mon(); s.assertEqual(d['received'], d['expected'] - 1); s.assertEqual((d['result'], d['missing'][0]['source']), ('ATTENTION', 'scada_rooms')); s.assertIn('scada_rooms', (s.dir / '12_quality/Monitor.html').read_text().split('</ul>')[0])
    def test_changed_raw_copy_is_shown(s): s.new(); s.load(); p = next((s.dir / '1_raw').rglob('*utilities*.csv')); p.chmod(0o644); p.write_bytes(p.read_bytes() + b'x'); d = s.mon(); s.assertEqual(d['result'], 'ATTENTION'); s.assertFalse(d['reconciliation'][0]['passed'])
    def test_failed_job_is_shown(s): s.new(); s.load(); (s.dir / '7_mis').mkdir(exist_ok=True); (s.dir / '7_mis/status.json').write_text(json.dumps(dict(result='FAILED', at='2026-12-10 09:55:00', message='<b>disk full</b>'))); d = s.mon(); s.assertEqual([j['job'] for j in d['failed']], ['MIS workbooks']); s.assertNotIn('<b>disk full', (s.dir / '12_quality/Monitor.html').read_text())
    def test_monitor_changes_nothing(s): s.new(); s.load(); a = (s.dir / '5_master/master.db').read_bytes(), (s.dir / '3_checked/checked.db').read_bytes(); s.mon(); s.assertEqual(a, ((s.dir / '5_master/master.db').read_bytes(), (s.dir / '3_checked/checked.db').read_bytes()))
    def test_blind_spots_are_seen(s):
        s.new(); s.load(); c = sqlite3.connect(s.dir / 'logs/intake.db'); c.execute('DELETE FROM outbox'); c.commit(); s.assertEqual(s.mon()['result'], 'OK'); c.execute("INSERT INTO outbox(run_id,payload) VALUES('x','{}')"); c.commit(); d = s.mon(); s.assertEqual((d['result'], d['unsent']), ('ATTENTION', 1)); c.execute('DELETE FROM outbox'); c.commit(); c.close()
        (s.dir / '7_mis').mkdir(exist_ok=True); w = s.dir / '7_mis/summary_sending.json'; w.write_text(json.dumps(dict(data_day='2026-12-09', request_id='x', tries=1, open=True))); d = s.mon(); s.assertIn('no answer', d['warnings'][0]); s.assertIn('no answer', (s.dir / '12_quality/Monitor.html').read_text().split('</ul>')[0]); w.write_text(json.dumps(dict(data_day='2026-12-09', request_id='x', tries=2, open=False))); s.assertEqual(s.mon()['warnings'], [])
        (s.dir / '6_analysis').mkdir(exist_ok=True); (s.dir / '6_analysis/today.json').write_text(json.dumps(dict(trained='2026-11-20 00:00'))); d = s.mon(); s.assertEqual(d['model_age'], 20); s.assertIn('20 days old', d['warnings'][0])
    def test_sleep_and_cut_off_runs_are_seen(s):
        s.new(); s.load(); p = s.dir / 'logs/run_times.txt'; p.write_text('START a 2026-12-09 06:35:00\nEND a 2026-12-09 06:36:00\nSTART b 2026-12-10 06:49:00\nEND b 2026-12-10 07:50:00\nSTART c 2026-12-09 20:00:00\nSTART old 2026-11-01 06:00:00\nbroken line\nSTART me 2026-12-10 09:58:00\n'); os.environ['PLANT_RUN'] = 'me'
        try: d = s.mon()
        finally: os.environ.pop('PLANT_RUN')
        s.assertEqual(d['run_minutes'], 2.0); w = ' | '.join(d['warnings']); s.assertIn('took 61 minutes', w); s.assertIn('09 Dec 20:00 did not finish', w); s.assertNotIn('01 Nov', w); s.assertNotIn('06:35', w)
    def test_reversed_goods_issue_is_held_not_lost(s):
        """A plant that sends SAP reversals (262 takes back a 261) has to agree the rule first. Until then the row waits for a person."""
        def ch(R): r = next(r for r in R if r['movement_type'] == '261 ISSUE TO BATCH' and r['posted_at'][:10] == '2026-12-09'); n = {**r, 'movement_id': 'MVT-999999', 'movement_type': '262 REVERSAL OF ISSUE', 'quantity': -r['quantity'], 'value_inr': -r['value_inr']}; R.append(n)
        s.edit(MAT, ch, 'inventory_movements'); n = s.new(); s.assertIn(('MVT-999999', 'NOT ALLOWED', 'ROW HELD'), {(x[1], x[2], x[4]) for x in n}); s.load(); s.assertEqual(s.m("SELECT 1 FROM inventory_movements WHERE movement_id='MVT-999999'"), []); d = s.mon(); s.assertGreaterEqual(d['held_rows'], 1); s.assertEqual(d['result'], 'ATTENTION')
    def test_database_that_cannot_be_opened(s):
        s.new(); p = s.dir / '5_master/master.db'; good = p.read_bytes(); p.write_bytes(b'this is not a database' * 500); s.assertRaises((I.Problem, sqlite3.Error), s.load); s.assertEqual(Q.main(['--home', str(s.dir), 'run']), 2); p.write_bytes(good); s.load(h='10:10'); s.clear(); s.assertEqual(s.mon()['result'], 'OK')      # nothing was lost: the next run loads the same day
if __name__ == '__main__': unittest.main(defaultTest=['Links', 'Register', 'HardDays'])
