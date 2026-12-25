#!/usr/bin/env python3
"""Plays 14 mornings (data for 8 to 21 December 2026) with planned faults, so you can see the intake work.
Run: python3 code/simulate_two_weeks.py "../Pharma Plant Dataset v2"      Only works on an empty log."""
import datetime as dt, sys
from pathlib import Path
import intake as I, deliver_day as D
HOME = I.HOME
FAULTS = {'2026-12-10': {'scada_equipment': 'cut'}, '2026-12-11': {'sap_materials': 'missing'}, '2026-12-14': {'hr_attendance': 'few_rows'}, '2026-12-15': {'scada_rooms': 'renamed_column', 'sap_production': 'damaged'}, '2026-12-17': {'scada_rooms': 'stale'}, '2026-12-19': {'utilities': 'missing'}, '2026-12-20': {'sap_maintenance': 'wrong_plant'}}
RESEND = {'2026-12-11': ('2026-12-10', 'scada_equipment'), '2026-12-16': ('2026-12-15', 'scada_rooms')}
def main():
    k = I.Intake()
    if k.db.execute('SELECT COUNT(*) FROM runs').fetchone()[0]: raise SystemExit('The log already has runs. Move logs, 1_raw and 2_quarantine away first.')
    src = D.Source(sys.argv[1] if len(sys.argv) > 1 else (HOME / 'dataset' if (HOME / 'dataset').is_symlink() else HOME.parent / 'Pharma Plant Dataset v2')); d = dt.date(2026, 12, 8)
    def go(day, h):
        k.fixed_now = dt.datetime.fromisoformat(f'{day + dt.timedelta(days=1)}T{h}'); r = k.run(post=False); print(f"{day} {h}  {r['result']:<9} in {r['files_received']}/{r['files_expected']}  {r['message']}"); [print('      NEW', p['state'], p['source'], p['day'], '-', p['note']) for p in r['problems'] if p['new']]
    while d <= dt.date(2026, 12, 21):
        iso = d.isoformat()
        if iso in RESEND: a, n = RESEND[iso]; src.deliver(dt.date.fromisoformat(a), at='05:00', only=[n]); os_time(src, n, d); go(d, '05:40')       # the resend is taken in before today's file replaces it
        src.deliver(d, FAULTS.get(iso, {})); go(d, '09:10')
        if iso == '2026-12-14':
            f = k.db.execute("SELECT file_id FROM files WHERE status='HELD'").fetchone()[0]; k.fixed_now += dt.timedelta(hours=2); k.decide(f, False, 'Demo user', 'HR confirmed the export was incomplete'); src.deliver(d, at='11:20', only=['hr_attendance']); go(d, '12:10')
        if iso == '2026-12-15': src.deliver(d, at='10:00', only=['sap_production']); go(d, '11:00')
        d += dt.timedelta(days=1)
    n, bad = k.verify(); print(f'\n{n} raw files checked, {len(bad)} changed or lost'); print({x[0]: x[1] for x in k.db.execute('SELECT status, COUNT(*) FROM files GROUP BY status')}, {x[0]: x[1] for x in k.db.execute('SELECT state, COUNT(*) FROM source_days GROUP BY state')})
def os_time(src, n, d):
    import os
    for p in (HOME / '0_landing').rglob(f'*{n}*'): t = dt.datetime.fromisoformat(f'{d + dt.timedelta(days=1)}T05:20').timestamp(); os.utime(p, (t, t))
if __name__ == '__main__': main()
