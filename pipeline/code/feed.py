#!/usr/bin/env python3
"""The plant's daily files. Every morning it puts the files of the day before into 0_landing, as SAP, SCADA, the lab and HR would.

  python3 code/feed.py run        yesterday's files; days that were missed while this Mac was off come first, one by one
  python3 code/feed.py status     the last day sent and the last day there is

The records come from the same synthetic plant model as the dataset, run on to the end of 2027. They wait in feed/ and only what was known at the end of a day is sent.
Turn it off in settings/feed.json when real systems send the files."""
import argparse, datetime as dt, json, os, sys
from pathlib import Path
HOME = Path(__file__).resolve().parent.parent; DAY = dt.timedelta(days=1); READY = dt.time(6, 0)
class Feed:
    def __init__(s, home=HOME, now=None):
        s.home, s.now = Path(home), now or dt.datetime.now(); s.dir = s.home / 'feed'; s.set = s.home / 'settings' / 'feed.json'; s.state = s.dir / 'state.json'
        s.on = json.loads(s.set.read_text(encoding='utf-8')).get('on', True) if s.set.exists() else True; s.info = json.loads((s.dir / 'about.json').read_text(encoding='utf-8')); s.end = dt.date.fromisoformat(s.info['last_day'])
        s.sent = dt.date.fromisoformat(json.loads(s.state.read_text(encoding='utf-8'))['sent'] if s.state.exists() else s.info['starts_after'])
    def save(s, d): t = s.state.with_suffix('.tmp'); t.write_text(json.dumps({'sent': d.isoformat(), 'at': f'{s.now:%Y-%m-%d %H:%M:%S}'}), encoding='utf-8'); os.replace(t, s.state); s.sent = d
    def due(s): last = min(s.end, s.now.date() - DAY * (1 if s.now.time() >= READY else 2)); return [s.sent + DAY * i for i in range(1, (last - s.sent).days + 1)]      # the systems are ready at 06:00
    def run(s):
        if not s.on: return 'switched off in settings/feed.json'
        days = s.due()
        if not days: return f'the synthetic data ends on {s.end:%d %b %Y}; a longer run of the plant model is needed' if s.sent >= s.end else f'nothing new, sent up to {s.sent:%d %b %Y}'
        import deliver_day as D, intake as I
        src = D.Source(s.dir, s.home)
        def take(d): k = I.Intake(s.home, dt.datetime.combine(d + DAY, dt.time(9, 10))); r = k.run(post=False); k.db.close(); return r
        if s.sent >= dt.date.fromisoformat(json.loads((s.home / 'settings' / 'sources.json').read_text(encoding='utf-8'))['first_day']): take(s.sent)      # nothing of the last day is lost if the Mac went off before the intake
        for d in days:                                                                                  # SCADA and meters replace their file every day, so each missed day is taken in before the next one is sent
            src.deliver(d)
            if d != days[-1]: r = take(d); print(f'Feed: {d:%d %b %Y} caught up, {r["files_received"]} of {r["files_expected"]} files')
            s.save(d)
        left = (s.end - days[-1]).days
        return f'{len(days)} day(s) sent, up to {days[-1]:%d %b %Y}' + (f'. Only {left} days of synthetic data are left' if left <= 30 else '')
def main(a=None):
    p = argparse.ArgumentParser(); p.add_argument('--home', default=str(HOME)); p.add_argument('--now'); p.add_argument('cmd', choices=['run', 'status']); a = p.parse_args(a)
    try:
        f = Feed(a.home, dt.datetime.fromisoformat(a.now) if a.now else None)
        print('Feed:', f.run() if a.cmd == 'run' else f'{"on" if f.on else "off"}, sent up to {f.sent:%d %b %Y}, data up to {f.end:%d %b %Y}'); return 0
    except Exception as e: print(f'FEED FAILED ({type(e).__name__}: {e}). The files of the day did not come; the intake will report them as missing', file=sys.stderr); return 1
if __name__ == '__main__': sys.exit(main())
