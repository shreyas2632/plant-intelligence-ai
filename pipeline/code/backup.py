#!/usr/bin/env python3
"""One zip that brings the whole plant back: raw files, databases, forecast history, models, decisions, finished packs, settings and the program.

  python3 code/backup.py run         once every 7 days; other days it only checks the age of the last one
  python3 code/backup.py now         make one now
  python3 code/backup.py status      when, where, how large

The folder is in settings/backup.json. As long as it is empty the zip stays in PlantPipeline/backup, on the same disk, and that does not help if the Mac is lost.
Every zip is opened again and its database is read back before it counts. The signing key and local.json are never copied: they are made again with the setup steps.
"""
import datetime as dt, json, os, shutil, sqlite3, sys, tempfile, zipfile
from pathlib import Path
HOME = Path(__file__).resolve().parent.parent; NEVER = ('signing_key.pem', 'local.json'); DBS = ('5_master/master.db', '3_checked/checked.db', 'logs/intake.db', '6_analysis/analysis.db', '6_analysis/sensor_history.db')
WHOLE = ('1_raw', '2_quarantine', '4_decisions', '6_analysis', '8_reviews', '9_audit', 'settings', 'feed', 'code', 'ml', 'assistant', 'google', 'n8n', 'schedule'); TYPED = ('Decision_Log', 'Cash_Forecast', 'What_If', 'AOP_')
class Backup:
    def __init__(s, home=HOME, now=None):
        s.home = Path(home); s.t = now or dt.datetime.now(); p = s.home / 'settings/backup.json'; d = dict(folder='', every_days=7, keep=3)
        if not p.exists(): p.write_text(json.dumps(dict(about='folder: where the backup goes, for example /Volumes/MyDrive/PlantBackup. Empty means PlantPipeline/backup, on this Mac only.', **d), indent=1), encoding='utf-8')
        s.set = {**d, **json.loads(p.read_text(encoding='utf-8'))}; s.away = bool(s.set['folder']); s.dir = Path(s.set['folder']).expanduser() if s.away else s.home / 'backup'; s.note = s.home / 'logs/backup_status.json'
    def old(s): return sorted(s.dir.glob('PlantBackup_*.zip')) if s.dir.is_dir() else []
    def age(s): f = s.old(); return (s.t.date() - dt.date.fromisoformat(f[-1].stem[12:22])).days if f else None
    def say(s, result, message, **k): s.note.parent.mkdir(exist_ok=True); s.note.write_text(json.dumps(dict(at=f'{s.t:%Y-%m-%d %H:%M:%S}', result=result, message=message, away=s.away, **k), indent=1), encoding='utf-8')
    def files(s):
        """The program goes in too, so one zip is enough. Reports that the next run writes again stay out."""
        for d in WHOLE:
            for f in sorted((s.home / d).rglob('*')):
                r = f.relative_to(s.home)
                if f.is_file() and f.name not in NEVER and '__pycache__' not in r.parts and not f.name.startswith(('.', '~$')) and r.as_posix() not in DBS and not f.name.endswith(('-journal', '-wal', '-shm')): yield f
        for f in sorted((s.home / '7_mis').glob('*.xlsx')) + sorted((s.home / '7_mis').glob('*.json')):
            if f.name.startswith(TYPED) and f.suffix == '.xlsx' or f.name.startswith(('aop_2', 'locked_months')): yield f
        for f in [s.home / 'run_intake.command', s.home / 'README.md'] + sorted((s.home / 'logs').glob('*.txt')):
            if f.exists(): yield f
    def make(s):
        """The databases are copied with SQLite's own copy, so a run that writes at the same moment does no harm."""
        if s.away and not s.dir.parent.is_dir(): raise RuntimeError(f'{s.dir.parent} is not there. Is the drive connected?')
        s.dir.mkdir(exist_ok=True); t = Path(tempfile.mkdtemp()); part = s.dir / 'making.part'; n = 0; rows = {}
        try:
            with zipfile.ZipFile(part, 'w', zipfile.ZIP_DEFLATED, compresslevel=6) as z:
                for name in DBS:
                    p = s.home / name
                    if not p.exists(): continue
                    a = sqlite3.connect(f'{p.resolve().as_uri()}?mode=ro', uri=True); b = sqlite3.connect(t / 'copy.db'); a.backup(b); a.close(); rows[name] = s.count(b); b.close(); z.write(t / 'copy.db', name); (t / 'copy.db').unlink(); n += 1
                for f in s.files(): z.write(f, f.relative_to(s.home).as_posix()); n += 1
            with zipfile.ZipFile(part) as z:                                                         # the proof: read it back
                if z.testzip(): raise RuntimeError('the zip is damaged')
                for name, want in rows.items():
                    z.extract(name, t); c = sqlite3.connect(t / name); ok = c.execute('PRAGMA quick_check').fetchone()[0]; got = s.count(c); c.close(); (t / name).unlink()
                    if ok != 'ok' or got != want: raise RuntimeError(f'{name} could not be read back')
            f = s.dir / f'PlantBackup_{s.t:%Y-%m-%d}.zip'; os.replace(part, f)
        finally: shutil.rmtree(t, ignore_errors=True)
        for q in s.old()[:-s.set['keep']]:
            try: q.unlink()
            except OSError: pass
        return f, n, sum(rows.get('5_master/master.db', {}).values())
    @staticmethod
    def count(c): return {t: c.execute(f'SELECT COUNT(*) FROM "{t}"').fetchone()[0] for t, in c.execute("SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite%'").fetchall()}
    def run(s, now=False):
        a = s.age(); where = 'in the chosen folder' if s.away else 'on this Mac only'
        if not now and a is not None and 0 <= a < s.set['every_days']: s.say('OK', f'{a} days old, {where}'); return f'the last one is {a} days old, {where}'
        try: f, n, r = s.make()
        except Exception as e: s.say('FAILED', f'{e}'[:250]); raise
        s.say('OK', f'0 days old, {where}', file=f.name, mb=round(f.stat().st_size / 1e6, 1)); return f'{f.name}, {n} files, {r:,} master rows read back, {f.stat().st_size / 1e6:.0f} MB, {where}'
def main(a=None):
    a = sys.argv[1:] if a is None else a; b = Backup()
    if a not in (['run'], ['now'], ['status']): print(__doc__); return 2
    if a == ['status']: print('Backup:', b.note.read_text(encoding='utf-8') if b.note.exists() else 'not made yet'); return 0
    try: print('Backup:', b.run(a == ['now'])); return 0
    except Exception as e: print(f'BACKUP FAILED: {e}', file=sys.stderr); return 1
if __name__ == '__main__': sys.exit(main())
