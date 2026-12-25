#!/usr/bin/env python3
"""Moves the reports, the summary mail and the AI step from n8n to your own Google script (folder google/).

  python3 code/connect_alarm.py https://script.google.com/macros/s/.../exec      tests the address first, then switches
  python3 code/connect_alarm.py --undo                                           back to the addresses used before
"""
import base64, datetime as dt, json, re, subprocess, sys, urllib.request
from pathlib import Path
HOME = Path(__file__).resolve().parent.parent; KEYS = ('n8n_url', 'ai_url', 'summary_url')
def send(home, url, message):
    p = json.dumps(message, separators=(',', ':')); sig = subprocess.run(['openssl', 'dgst', '-sha256', '-sign', str(home / 'settings' / 'signing_key.pem')], input=p.encode(), capture_output=True, check=True, timeout=20).stdout
    q = urllib.request.Request(url, data=json.dumps({'payload': p, 'signature': base64.b64encode(sig).decode()}).encode(), headers={'Content-Type': 'application/json'}, method='POST')
    with urllib.request.urlopen(q, timeout=40) as a: t = a.read(20000).decode('utf-8', 'replace')
    try: return json.loads(t)
    except ValueError: raise SystemExit('Google answered with a web page, not with the script. In Deploy, set "Who has access" to Anyone, make a new deployment and try its address.')
def main(a, home=HOME):
    f = home / 'settings' / 'local.json'; mine = json.loads(f.read_text(encoding='utf-8')) if f.exists() else {}
    if a[:1] == ['--undo']:
        if 'before' not in mine: print('Nothing to undo.'); return 1
        new = mine['before']
    else:
        url = (a[0] if a else input('Paste the web app address from Google, then press Enter: ')).strip()
        if not re.fullmatch(r'https://script\.google\.com/macros/s/[\w-]+/exec', url): print('That is not a web app address. It starts with https://script.google.com/macros/s/ and ends with /exec'); return 1
        try: r = send(home, url, dict(purpose='ping', version=1, plant_id='PH01', sent_at=f'{dt.datetime.now(dt.timezone.utc):%Y-%m-%dT%H:%M:%SZ}'))
        except OSError as e: print(f'No contact: {e}. Nothing was changed.'); return 1
        if r.get('ok') is not True: print('Google refused the test:', '; '.join(map(str, r.get('errors', []))) + '. Nothing was changed.'); return 1
        new = {**mine, **dict.fromkeys(KEYS, url), 'before': mine.get('before') or {k: v for k, v in mine.items() if k != 'before'}}
    t = f.with_name('building_local.json'); t.write_text(json.dumps(new, indent=1), encoding='utf-8'); t.replace(f)
    print('Back to the old addresses.' if a[:1] == ['--undo'] else 'Connected. The next run reports to your Google script. Now switch off the four n8n workflows, or n8n will write "no report came" every morning.'); return 0
if __name__ == '__main__': sys.exit(main(sys.argv[1:]))
