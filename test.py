#!/usr/bin/env python3
"""Runs every test on the demo copy. First run demo.py. Takes about 15 minutes."""
import re, subprocess, sys
from pathlib import Path
RUN = Path(__file__).resolve().parent / 'demo_run'; total = 0; bad = []
if not (RUN / '5_master' / 'master.db').exists(): raise SystemExit('Run python3 demo.py first.')
for t in sorted((RUN / 'code').glob('test_*.py')):
    if t.name == 'test_feed.py' and not (RUN / 'feed').exists(): print(f'{t.name:22} skipped, needs the daily feed made by generator/feed_pack.py'); continue
    r = subprocess.run([sys.executable, str(t)] + (['dataset'] if t.name == 'test_intake.py' else []), cwd=RUN, capture_output=True, text=True); out = r.stdout + r.stderr; n = re.search(r'Ran (\d+) tests', out); n = int(n[1]) if n else 0; total += n; ok = r.returncode == 0 and n
    if not ok: bad.append(t.name)
    print(f'{t.name:22} {n:3} tests  {"OK" if ok else "FAILED"}', flush=True)
print(f'\n{total} tests, {len(bad)} files with a failure'); sys.exit(bool(bad))
