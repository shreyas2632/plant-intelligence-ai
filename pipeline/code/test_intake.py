#!/usr/bin/env python3
"""Tests: every way a daily file can go wrong. Run: python3 code/test_intake.py "../Pharma Plant Dataset v2" """
import base64, contextlib, datetime as dt, http.server, io, json, os, shutil, sqlite3, subprocess, sys, tempfile, threading, time, unittest
from pathlib import Path
HERE = Path(__file__).resolve().parent; sys.path.insert(0, str(HERE)); sys.dont_write_bytecode = True
import intake as I, deliver_day as D
DATA = sys.argv.pop(1) if len(sys.argv) > 1 and not sys.argv[1].startswith('-') else str(HERE.parent / 'dataset' if (HERE.parent / 'dataset').is_symlink() else HERE.parent.parent / 'Pharma Plant Dataset v2')
D1, D2 = dt.date(2026, 12, 8), dt.date(2026, 12, 9)
def at(d, h='08:30'): return dt.datetime.fromisoformat(f'{d + dt.timedelta(days=1)}T{h}')
SRC = None
class Base(unittest.TestCase):
    def setUp(s):
        global SRC
        s.dir = Path(tempfile.mkdtemp()); (s.dir / 'settings').mkdir(); shutil.copy(HERE.parent / 'settings' / 'sources.json', s.dir / 'settings'); SRC = SRC or D.Source(DATA, s.dir); SRC.home = s.dir; s.src = SRC; os.environ.pop('PLANT_N8N_URL', None)
    def tearDown(s): shutil.rmtree(s.dir, ignore_errors=True)
    def send(s, day=D1, only=None, h='05:20', **f): return s.src.deliver(day, f, at=h, only=only)
    def go(s, day=D1, h='08:30'):
        k = I.Intake(s.dir, at(day, h)); r = k.run(); k.db.close(); return r
    def q(s, sql, *a):
        c = sqlite3.connect(s.dir / 'logs' / 'intake.db'); x = c.execute(sql, a).fetchall(); c.close(); return x
    def last(s, src): return s.q('SELECT status, reasons, notes, version, file_id FROM files WHERE source=? ORDER BY file_id DESC LIMIT 1', src)[0]
    def path(s, n): return next((s.dir / '0_landing').rglob(n))
    def state(s, src, d): return s.q('SELECT state FROM source_days WHERE source=? AND data_day=?', src, d.isoformat())[0][0]
class Good(Base):
    def test_clean_day(s):
        s.send(); before = {p: p.read_bytes() for p in (s.dir / '0_landing').rglob('*.*')}; r = s.go(); s.assertEqual((r['result'], r['accepted'], r['files_expected']), ('OK', 9, 9)); s.assertTrue(all(p.read_bytes() == b for p, b in before.items()), 'landing files must not change')
    def test_run_twice_changes_nothing(s): s.send(); s.go(); r = s.go(h='09:00'); s.assertEqual((r['result'], r['accepted'], r['duplicate']), ('OK', 0, 0)); s.assertEqual(s.q('SELECT COUNT(*) FROM files')[0][0], 9)
    def test_replaced_file_two_days(s): s.send(); s.go(); s.send(D2); s.go(D2); s.assertEqual(s.q("SELECT COUNT(DISTINCT stored_path) FROM files WHERE source='scada_equipment' AND status='ACCEPTED'")[0][0], 2)
    def test_raw_copy_read_only_and_verified(s): s.send(); s.go(); p = next((s.dir / '1_raw').rglob('scada_eq*__v*')); s.assertEqual(p.stat().st_mode & 0o222, 0); k = I.Intake(s.dir, at(D1)); s.assertEqual(k.verify(), (9, []))
    def test_verify_finds_tampering(s): s.send(); s.go(); p = next((s.dir / '1_raw').rglob('scada_eq*__v*')); os.chmod(p, 0o644); p.write_text('x'); s.assertTrue(any('CHANGED' in x for x in I.Intake(s.dir, at(D1)).verify()[1]))
    def test_sunday_no_hr_but_master_due(s): d = dt.date(2026, 12, 13); s.send(d); r = s.go(d); s.assertEqual((s.state('sap_master', d), s.q("SELECT COUNT(*) FROM source_days WHERE source='hr_attendance' AND data_day='2026-12-13'")[0][0]), ('RECEIVED', 0))
class Bad(Base):
    def one(s, src, fault, status, text):
        s.send(**{src: fault}); r = s.go(); x = s.last(src); s.assertEqual(x[0], status, x); s.assertIn(text, x[1] + x[2]); return r
    def test_csv_cut(s): s.one('scada_equipment', 'cut', 'REJECTED' if 'wrong number' in s.peek('cut') else 'HELD', '')
    def peek(s, f): s.send(only=['scada_equipment'], scada_equipment=f); s.go(); x = s.last('scada_equipment')[1]; shutil.rmtree(s.dir / 'logs'); shutil.rmtree(s.dir / '0_landing'); return x
    def test_csv_cut_at_line_end(s):
        s.send(only=['scada_equipment']); p = s.path('*scada_eq*'); t = p.stat().st_mtime; L = p.read_text().splitlines(True); p.write_text(''.join(L[:1900])); os.utime(p, (t, t)); s.go(); x = s.last('scada_equipment'); s.assertEqual(x[0], 'HELD'); s.assertIn('Readings stop at', x[1])
    def test_xlsx_cut(s): s.one('sap_production', 'cut', 'REJECTED', 'the export says')
    def test_xlsx_damaged(s): s.one('sap_materials', 'damaged', 'REJECTED', 'cannot be opened')
    def test_empty(s): s.one('utilities', 'empty', 'REJECTED', 'empty')
    def test_binary_csv(s): s.one('scada_rooms', 'damaged', 'REJECTED', 'not a text')
    def test_renamed_column(s): s.one('scada_equipment', 'renamed_column', 'REJECTED', 'maybe renamed')
    def test_wrong_plant(s): s.one('sap_materials', 'wrong_plant', 'REJECTED', 'PH02')
    def test_few_rows(s): s.one('hr_attendance', 'few_rows', 'HELD', 'at least')
    def test_new_column_accepted_with_note(s): s.one('scada_rooms', 'new_column', 'ACCEPTED', 'new column')
    def test_semicolon(s): s.one('scada_rooms', 'semicolon', 'ACCEPTED', 'semicolon')
    def test_missing(s): s.send(scada_rooms='missing'); r = s.go(); s.assertEqual((r['result'], s.state('scada_rooms', D1)), ('ATTENTION', 'MISSING'))
    def test_stale_replaced_file(s): s.send(); s.go(); r = s.go(D2); s.assertEqual(s.state('scada_equipment', D2), 'MISSING'); s.assertIn('not replaced', next(p['note'] for p in r['problems'] if p['source'] == 'scada_equipment'))
    def test_old_data_under_new_name(s):
        s.send(only=['hr_attendance']); p = s.path('*hr*'); n = p.with_name('PH01_hr_attendance_2026-12-09.csv'); os.rename(p, n); s.go(D2); x = s.last('hr_attendance'); s.assertEqual(x[0], 'REJECTED'); s.assertIn('File name says', x[1])
    def test_future(s): s.send(dt.date(2026, 12, 12), only=['scada_equipment']); s.go(D1); s.assertEqual(s.last('scada_equipment')[0], 'REJECTED' if s.last('scada_equipment') else ''); s.assertIn('future', s.last('scada_equipment')[1])
    def test_day_still_running_waits(s):
        s.send(D2, only=['scada_equipment', 'sap_materials']); s.go(D1, '18:00'); s.assertEqual(s.q('SELECT COUNT(*) FROM files')[0][0], 0); s.go(D2); s.assertEqual(s.last('scada_equipment')[0], 'ACCEPTED')
    def test_unknown_and_junk(s):
        s.send(); d = s.dir / '0_landing'; [(d / n).write_text('x') for n in ('notes.csv', '~$PH01_sap_materials.xlsx', 'PH01_scada_rooms.csv.crdownload', '.DS_Store')]; r = s.go(); s.assertEqual((r['unknown'], r['accepted']), (1, 9))
    def test_impossible_date_in_name(s): s.send(only=['hr_attendance']); p = s.path('*hr*'); os.rename(p, p.with_name('PH01_hr_attendance_2026-13-45.csv')); s.go(); s.assertEqual(s.last('hr_attendance')[0], 'REJECTED')
class Versions(Base):
    def test_browser_copy(s): s.send(); s.send(only=['sap_production'], h='05:50', sap_production='copy'); r = s.go(); s.assertEqual((r['duplicate'], r['accepted']), (1, 9))
    def test_correction_is_version_2(s):
        s.send(); s.go(); p = s.path('*scada_eq*'); p.write_text(p.read_text().replace('RUNNING', 'RUNNING', 1).replace(',PH01', ',PH01')[:-1].rsplit('\n', 1)[0] + '\n'); os.utime(p, (at(D1, '09:00').timestamp(),) * 2); s.go(h='09:30'); x = s.last('scada_equipment'); s.assertEqual((x[0], x[3]), ('ACCEPTED', 2)); s.assertEqual(s.q("SELECT COUNT(*) FROM files WHERE source='scada_equipment' AND next_step='READY FOR CHECK'")[0][0], 1); s.assertEqual(len(list((s.dir / '1_raw').rglob('scada_eq*__v*'))), 2)
    def test_older_copy_cannot_win(s):
        s.send(); s.go(); p = s.path('*scada_eq*'); q = p.with_name('PH01_scada_equipment (1).csv'); q.write_text(p.read_text().rsplit('\n', 2)[0] + '\n'); os.utime(q, (at(D1, '03:00').timestamp(),) * 2); s.go(h='09:30'); x = s.last('scada_equipment'); s.assertEqual(x[0], 'HELD'); s.assertIn('Older than', x[1])
    def test_missed_sap_day_heals(s): s.send(sap_materials='missing'); s.go(); s.assertEqual(s.state('sap_materials', D1), 'MISSING'); s.send(D2); s.go(D2); s.assertEqual(s.state('sap_materials', D1), 'COVERED')
    def test_missed_scada_day_stays_open(s): s.send(scada_equipment='missing'); s.go(); s.send(D2); s.go(D2); s.assertEqual(s.state('scada_equipment', D1), 'MISSING')
    def test_late_resend(s): s.send(scada_equipment='missing'); s.go(); s.send(D2); s.go(D2); s.send(D1, only=['scada_equipment']); s.go(D2, '10:00'); s.assertEqual(s.state('scada_equipment', D1), 'RECEIVED LATE')
class People(Base):
    def held(s): s.send(hr_attendance='few_rows'); s.go(); return s.last('hr_attendance')[4], I.Intake(s.dir, at(D1, '10:00'))
    def test_approve(s): n, k = s.held(); k.decide(n, True, 'Shreyas', 'Half shift, confirmed'); s.assertEqual((s.last('hr_attendance')[0], s.state('hr_attendance', D1)), ('ACCEPTED', 'RECEIVED')); s.assertEqual(k.verify()[1], [])
    def test_needs_name_and_reason(s):
        n, k = s.held()
        for a in (('', 'good reason'), ('Shreyas', 'ok')):
            with s.assertRaises(I.Problem): k.decide(n, True, *a)
    def test_changed_held_file(s):
        n, k = s.held(); p = s.dir / s.q('SELECT stored_path FROM files WHERE file_id=?', n)[0][0]; p.write_text('changed')
        with s.assertRaises(I.Problem): k.decide(n, True, 'Shreyas', 'looks right to me')
    def test_discard(s): n, k = s.held(); k.decide(n, False, 'Shreyas', 'Wrong export'); s.assertEqual(s.state('hr_attendance', D1), 'NOT USABLE')
    def test_late_approval_cannot_undo_newer(s):
        n, k = s.held(); s.send(only=['hr_attendance'], h='09:00'); s.go(h='10:00')
        with s.assertRaises(I.Problem): k.decide(n, True, 'Shreyas', 'looks right to me')
    def test_recheck_after_settings_change(s):
        s.send(scada_rooms='renamed_column'); s.go(); n = s.last('scada_rooms')[4]; k = I.Intake(s.dir, at(D1, '10:00'))
        with s.assertRaises(I.Problem): k.recheck(n)
        p = s.dir / 'settings' / 'sources.json'; c = json.loads(p.read_text()); f = next(x for x in c['sources'] if x['name'] == 'scada_rooms'); L = f['sheets']['data']['columns']; L[2] = L[2].replace('_', '') + '1'; p.write_text(json.dumps(c)); I.Intake(s.dir, at(D1, '10:00')).recheck(n); s.assertEqual(s.last('scada_rooms')[0], 'ACCEPTED')
class Safety(Base):
    def test_still_downloading(s): s.send(); p = s.path('*scada_eq*'); os.utime(p, (at(D1).timestamp() - 5,) * 2); r = s.go(); s.assertEqual((r['waiting'], r['accepted']), (1, 8)); r = s.go(h='08:45'); s.assertEqual((r['accepted'], r['result']), (1, 'OK'))
    def test_two_runs_at_once(s):
        s.send(); k = I.Intake(s.dir, at(D1)); k.lock()
        with s.assertRaises(I.Problem): s.go()
        k.unlock(); s.assertEqual(s.go()['result'], 'OK')
    def test_old_lock_cleared(s): s.send(); k = I.Intake(s.dir, at(D1)); k.lock(); p = s.dir / 'logs' / 'intake.lock'; os.utime(p, (time.time() - 7200,) * 2); s.assertEqual(s.go()['result'], 'OK')
    def test_crash_then_recover(s):
        s.send(); k = I.Intake(s.dir, at(D1)); old = k.store
        def boom(f, t): old(f, t); raise KeyboardInterrupt
        k.store = boom
        with s.assertRaises(KeyboardInterrupt): k.run()
        k.db.close(); os.replace(s.dir / 'logs' / 'intake.lock', s.dir / 'logs' / 'x'); r = s.go(); s.assertEqual((r['result'], r['accepted']), ('OK', 9)); s.assertEqual(I.Intake(s.dir, at(D1)).verify(), (9, [])); s.assertEqual(s.q("SELECT COUNT(*) FROM runs WHERE result='INTERRUPTED'")[0][0], 1)
    def test_one_bad_file_does_not_stop_others(s):
        s.send(); k = I.Intake(s.dir, at(D1)); old = k.examine
        def ex(f, *a):
            if f['name'] == 'utilities': raise OSError('disk')
            return old(f, *a)
        k.examine = ex; r = k.run(); s.assertEqual((r['result'], r['accepted'], r['errors']), ('FAILED', 8, 1))
    def test_event_log_cannot_be_changed(s):
        s.send(); s.go(); c = sqlite3.connect(s.dir / 'logs' / 'intake.db')
        with s.assertRaises(sqlite3.DatabaseError): c.execute('DELETE FROM events')
    def test_not_due_yet(s): r = s.go(h='05:00'); s.assertEqual((r['result'], r['problems']), ('WAITING', []))
    def test_no_plant_data_in_report(s): s.send(hr_attendance='few_rows', scada_equipment='renamed_column'); t = json.dumps(s.go()); s.assertNotIn('EMP', t)
    def test_report_kept_when_offline_then_sent(s):
        s.send(); got = []; k = s.dir / 'settings' / 'signing_key.pem'; subprocess.run(['openssl', 'genrsa', '-out', str(k), '2048'], capture_output=True, check=True)
        class H(http.server.BaseHTTPRequestHandler):
            def do_POST(h): got.append(json.loads(h.rfile.read(int(h.headers['Content-Length'])))); h.send_response(200); h.end_headers(); h.wfile.write(b'{"saved": true}')
            def log_message(h, *a): pass
        real = I.urllib.request.urlopen; os.environ['PLANT_N8N_URL'] = 'https://127.0.0.1:9/x'; s.go(); s.assertEqual(s.q('SELECT COUNT(*) FROM outbox')[0][0], 1)
        srv = http.server.HTTPServer(('127.0.0.1', 0), H); threading.Thread(target=srv.serve_forever, daemon=True).start()
        def via(q, timeout): q.full_url = f'http://127.0.0.1:{srv.server_port}/'; return real(I.urllib.request.Request(q.full_url, data=q.data, headers=dict(q.headers), method='POST'), timeout=timeout)
        I.urllib.request.urlopen = via
        try: s.go(h='09:00')
        finally: I.urllib.request.urlopen = real; srv.shutdown(); os.environ.pop('PLANT_N8N_URL')
        s.assertEqual((len(got), s.q('SELECT COUNT(*) FROM outbox')[0][0]), (2, 0))
        subprocess.run(['openssl', 'rsa', '-in', str(k), '-pubout', '-out', str(s.dir / 'pub')], capture_output=True, check=True); (s.dir / 'sig').write_bytes(base64.b64decode(got[0]['signature']))
        ok = lambda text: subprocess.run(['openssl', 'dgst', '-sha256', '-verify', str(s.dir / 'pub'), '-signature', str(s.dir / 'sig')], input=text.encode(), capture_output=True).returncode == 0
        s.assertTrue(ok(got[0]['payload'])); s.assertFalse(ok(got[0]['payload'].replace('PH01', 'PH02')))
class Simulator(Base):
    def test_nothing_from_the_future(s):
        import re, openpyxl
        s.send(D1); end = '2026-12-08 23:59:59'; bad = []
        for p in (s.dir / '0_landing').rglob('*.xlsx'):
            wb = openpyxl.load_workbook(p, read_only=True)
            for ws in wb:
                if ws.title == 'export_info': continue
                rows = ws.iter_rows(values_only=True); hd = next(rows)
                for r in rows:
                    for h, v in zip(hd, r):
                        if isinstance(v, str) and re.match(r'\d{4}-\d\d-\d\d', v) and v[:10] > end[:10] and not re.search('due|expiry|planned|required|promised|requested|retest|next|target|expected', h): bad.append((ws.title, h, v))
        s.assertEqual(sorted({b[:2] for b in bad}), [])
if __name__ == '__main__': unittest.main(verbosity=1)
