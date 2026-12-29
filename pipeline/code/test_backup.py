#!/usr/bin/env python3
"""Tests of the backup, the sleep note, and safety in the morning slides and the monthly report. Run: python3 code/test_backup.py"""
import datetime as dt, json, os, re, shutil, sqlite3, sys, tempfile, unittest, zipfile
from pathlib import Path
HERE = Path(__file__).resolve().parent; sys.path.insert(0, str(HERE)); sys.dont_write_bytecode = True
import backup as B, monitor as Q
NOW = dt.datetime(2026, 12, 29, 9)
def home():
    h = Path(tempfile.mkdtemp()) / 'p'; [(h / d).mkdir(parents=True) for d in ('1_raw/a', '4_decisions', 'settings', '6_analysis', '8_reviews/Monthly', 'code/__pycache__', '5_master', '3_checked', 'logs', '7_mis', 'feed')]
    for p in ('1_raw/a/x.csv', '4_decisions/problems.xlsx', 'settings/checks.json', 'settings/signing_key.pem', 'settings/local.json', '7_mis/Decision_Log.xlsx', '7_mis/Daily_MIS.xlsx', '7_mis/AOP_2027-28.xlsx', '7_mis/locked_months.json', 'feed/state.json', '6_analysis/models.pkl', '8_reviews/Monthly/Nov.docx', 'code/load.py', 'code/__pycache__/load.pyc', 'run_intake.command'): (h / p).write_text('x' + p)
    for p in ('5_master/master.db', '3_checked/checked.db', 'logs/intake.db', '6_analysis/analysis.db'): c = sqlite3.connect(h / p); c.execute('CREATE TABLE t(a)'); c.executemany('INSERT INTO t VALUES(?)', [(i,) for i in range(500)]); c.commit(); c.close()
    return h
class Backup(unittest.TestCase):
    def setUp(s): s.h = home()
    def tearDown(s): shutil.rmtree(s.h.parent, ignore_errors=True)
    def test_it_can_be_read_back(s):
        say = B.Backup(s.h, NOW).run(); s.assertIn('500 master rows read back', say); f = next((s.h / 'backup').glob('*.zip')); t = s.h.parent / 'again'; zipfile.ZipFile(f).extractall(t); s.assertEqual(sqlite3.connect(t / '5_master/master.db').execute('SELECT COUNT(*) FROM t').fetchone(), (500,))
        n = set(zipfile.ZipFile(f).namelist()); s.assertLessEqual({'1_raw/a/x.csv', '4_decisions/problems.xlsx', '7_mis/Decision_Log.xlsx', '7_mis/AOP_2027-28.xlsx', '7_mis/locked_months.json', 'feed/state.json', '6_analysis/analysis.db', '6_analysis/models.pkl', '8_reviews/Monthly/Nov.docx', 'code/load.py', 'run_intake.command'}, n); s.assertNotIn('code/__pycache__/load.pyc', n); s.assertNotIn('7_mis/Daily_MIS.xlsx', n)
    def test_no_key_in_the_zip(s): B.Backup(s.h, NOW).run(); f = next((s.h / 'backup').glob('*.zip')); s.assertFalse([x for x in zipfile.ZipFile(f).namelist() if 'signing_key' in x or 'local.json' in x])
    def test_once_a_week_and_three_are_kept(s):
        for i in range(0, 50): B.Backup(s.h, NOW + dt.timedelta(i)).run()
        f = sorted(x.name for x in (s.h / 'backup').glob('*.zip')); s.assertEqual(f, [f'PlantBackup_{NOW + dt.timedelta(i):%Y-%m-%d}.zip' for i in (35, 42, 49)]); s.assertFalse(list((s.h / 'backup').glob('*.part')))
    def test_drive_not_connected(s):
        (s.h / 'settings/backup.json').write_text(json.dumps(dict(folder=str(s.h.parent / 'no drive' / 'x'))))
        with s.assertRaises(RuntimeError): B.Backup(s.h, NOW).run()
        j = json.loads((s.h / 'logs/backup_status.json').read_text()); s.assertEqual(j['result'], 'FAILED'); s.assertIn('Is the drive connected', j['message'])
class Sleep(unittest.TestCase):
    def runs(s, text): h = Path(tempfile.mkdtemp()); (h / 'logs').mkdir(); (h / 'logs/run_times.txt').write_text(text); os.environ.pop('PLANT_RUN', None); m = Q.Monitor.__new__(Q.Monitor); m.home, m.t = h, NOW; return m.runs()[1]
    def test_sleep_is_named(s): w = s.runs('START a 2026-12-29 06:39:52\nSLEPT a 962\nEND a 2026-12-29 07:00:23\n'); s.assertEqual(len(w), 1); s.assertIn('slept for 16 of them', w[0])
    def test_a_normal_run_is_quiet(s): s.assertEqual(s.runs('START a 2026-12-29 07:15:51\nEND a 2026-12-29 07:16:19\n'), [])
class Safety(unittest.TestCase):
    """On the plant's own database, if it holds the safety files."""
    def setUp(s):
        s.p = HERE.parent; s.db = s.p / '5_master/master.db'
        if not s.db.exists() or not sqlite3.connect(s.db).execute("SELECT 1 FROM sqlite_master WHERE name='safety_incidents'").fetchone(): s.skipTest('no safety files here')
    def test_an_injury_is_the_first_thing_in_the_slides(s):
        import summary as S, finance as F
        d = sqlite3.connect(s.db).execute("SELECT MAX(date(happened_at)) FROM safety_incidents WHERE incident_type='INJURY'").fetchone()[0]; old = F.Finance.read
        def read(z): z.until = dt.date.fromisoformat(d); old(z)
        F.Finance.read = read
        try: q = S.Summary(s.p, NOW); f = q.facts()
        finally: F.Finance.read = old
        x = next(z for z in f if z['id'] == 'safety'); s.assertEqual(x['bad'], 2); s.assertRegex(x['text'], r'^\d+ injur(y|ies) on this day'); s.assertEqual(sorted(f, key=S.urgent)[0]['id'], 'safety'); s.assertNotRegex(x['text'], r'(?i)packag|granul|EMP-|first aid')
    def test_the_report_does_not_ask_for_what_it_has(s):
        import review as R, test_review as T
        h = T.home(); r = R.Review(h, dt.datetime(2026, 12, 23, 9)); r.run(); r = R.Review(h, dt.datetime(2026, 12, 23, 9)); r.read(); t = T.words(r.file('monthly', r.last('monthly'), 'docx')); s.assertIn('Safety and Environment', t); s.assertNotIn('Safety incidents and near misses', t); s.assertIn('Total Carbon', t); shutil.rmtree(h, ignore_errors=True)
if __name__ == '__main__': unittest.main()
