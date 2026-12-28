#!/usr/bin/env python3
"""Links to source systems. Everything is off until a person fills in and approves a link in settings/connectors.json.

  python3 code/connect.py status       every link, and what it still needs
  python3 code/connect.py run          runs the links that are on, approved and complete; does nothing for the others

folder  takes finished export files from one approved folder into 0_landing. The normal intake then checks them.
odata   reads one SAP service (GET only) and keeps the answer, unchanged, in 0_staging. It does not reach the master database until its fields are matched by a person.
No link can write to a source system. Passwords are read from the computer's environment and are never stored or shown.
"""
import argparse, base64, datetime as dt, hashlib, json, os, re, shutil, sqlite3, sys, urllib.error, urllib.parse, urllib.request, uuid
from pathlib import Path
HOME = Path(__file__).resolve().parent.parent
NEED = {'folder': ['folder'], 'odata': ['base_url', 'service', 'entity', 'user_name_in', 'password_in']}
class Refused(Exception): pass
class SameHost(urllib.request.HTTPRedirectHandler):                                                      # a redirect could send the password somewhere else
    def redirect_request(s, *a, **k): raise Refused('the server sent a redirect, which is not followed')
def sha(b): return hashlib.sha256(b).hexdigest()
def missing(c):
    if c.get('kind') == 'pending': return [c.get('needs', 'details of the system')]
    if c.get('kind') not in NEED: return [f"unknown kind {c.get('kind')!r}"]
    out = [k for k in ['approved_by', 'approved_on'] + NEED[c['kind']] if not str(c.get(k) or '').strip()]
    if c['kind'] == 'odata': out += [f'environment value {c[k]}' for k in ('user_name_in', 'password_in') if c.get(k) and not os.environ.get(c[k])]
    return out
class Links:
    def __init__(s, home=HOME, now=None):
        s.home = Path(home); s.t = now; p = s.home / 'settings/connectors.json'; s.cfg = json.loads(p.read_text(encoding='utf-8')) if p.exists() else dict(connectors=[]); (s.home / 'logs').mkdir(exist_ok=True)
        s.db = sqlite3.connect(s.home / 'logs/connect.db'); s.db.execute('PRAGMA journal_mode=TRUNCATE'); s.db.execute('CREATE TABLE IF NOT EXISTS runs(run_id TEXT PRIMARY KEY, connector TEXT, at TEXT, result TEXT, items INT, sha256 TEXT, stored_path TEXT, message TEXT)')
    def now(s): return s.t or dt.datetime.now()
    def log(s, c, result, items=0, digest=None, path=None, msg=''): s.db.execute('INSERT INTO runs VALUES(?,?,?,?,?,?,?,?)', (uuid.uuid4().hex, c['name'], f'{s.now():%Y-%m-%d %H:%M:%S}', result, items, digest, path, msg[:300])); s.db.commit()
    def status(s):
        out = []
        for c in s.cfg['connectors']:
            m = missing(c); last = s.db.execute('SELECT at,result,items,message FROM runs WHERE connector=? ORDER BY at DESC, rowid DESC LIMIT 1', (c['name'],)).fetchone()
            out.append(dict(name=c['name'], system=c['system'], kind=c['kind'], state='ON' if c.get('enabled') is True and not m else 'BLOCKED' if c.get('enabled') is True else 'OFF', needs=m, last=last))
        return out
    def run(s):
        done = []
        for c in s.cfg['connectors']:
            if c.get('enabled') is not True: continue
            m = missing(c)
            if m: s.log(c, 'BLOCKED', msg='Missing: ' + ', '.join(m)); done.append((c['name'], 'BLOCKED', 0, 'missing ' + ', '.join(m))); continue
            try: n, digest, path, msg = getattr(s, c['kind'])(c); s.log(c, 'OK', n, digest, path, msg); done.append((c['name'], 'OK', n, msg))
            except Exception as e:
                msg = f'{type(e).__name__}: {e}'
                for k in ('user_name_in', 'password_in'): msg = msg.replace(os.environ.get(c.get(k) or '', '') or '\0', '***')
                s.log(c, 'FAILED', msg=msg); done.append((c['name'], 'FAILED', 0, msg[:300]))
        return done
    def folder(s, c):
        src = Path(c['folder']).expanduser()
        if not src.is_dir(): raise Refused('the export folder cannot be reached')
        land = s.home / '0_landing'; pats = json.loads((s.home / 'settings/sources.json').read_text(encoding='utf-8')); known = [(f, re.compile(f['pattern'], re.I)) for f in pats['sources']]; seen = set(); n = 0; other = []; wait = []
        if land.resolve() == src.resolve() or land.resolve() in src.resolve().parents: raise Refused('the export folder is the landing folder itself')
        p = s.home / 'logs/intake.db'
        if p.exists(): d = sqlite3.connect(f'{p.resolve().as_uri()}?mode=ro', uri=True); seen = {r[0] for r in d.execute('SELECT sha256 FROM files')}; d.close()
        for f in sorted(src.iterdir(), key=lambda x: x.name):
            if f.is_symlink() or not f.is_file() or f.name.startswith(('.', '~$')): continue
            k = next((x for x, r in known if r.fullmatch(f.name)), None)
            if not k: other.append(f.name); continue
            b = f.read_bytes(); h = sha(b); st = f.stat()
            if h in seen: continue
            old = next((q for q in land.rglob(f.name) if q.is_file()), None)
            if old:
                o = sha(old.read_bytes())
                if o == h: continue
                if o not in seen: wait.append(f.name); continue                                          # never replace a file that the intake has not saved yet
            to = old or land / {'SAP': 'SAP', 'SCADA': 'SCADA', 'Meters': 'Meters', 'Quality lab': 'Quality_lab', 'HR': 'HR', 'Finance': 'Finance'}.get(k['system'], 'Other') / f.name; to.parent.mkdir(parents=True, exist_ok=True)
            part = to.with_name('.' + to.name + '.part'); part.write_bytes(b); os.utime(part, ns=(st.st_atime_ns, st.st_mtime_ns)); os.replace(part, to); n += 1
        return n, None, None, f'{n} file(s) taken' + (f'; waiting for the intake: {", ".join(wait)}' if wait else '') + (f'; not known: {", ".join(other[:5])}' if other else '')
    def odata(s, c):
        base = c['base_url'].rstrip('/'); u = urllib.parse.urlsplit(base); local = u.hostname in ('127.0.0.1', 'localhost')
        if u.scheme != 'https' and not local: raise Refused('the address must start with https://')
        if u.username or u.password: raise Refused('no password in the address')
        if not all(re.fullmatch(r'[A-Za-z0-9_]+', c[k]) for k in ('service', 'entity')) or any(c.get(k) and not re.fullmatch(r'[A-Za-z0-9_]+', c[k]) for k in ('changed_field', 'plant_field')): raise Refused('service, entity and field names may hold letters, numbers and _ only')
        q = {'$format': 'json'}; want = []
        since = s.db.execute("SELECT MAX(at) FROM runs WHERE connector=? AND result='OK'", (c['name'],)).fetchone()[0]
        if since and c.get('changed_field'): want.append(f"{c['changed_field']} ge datetime'{dt.datetime.fromisoformat(since) - dt.timedelta(days=1):%Y-%m-%dT%H:%M:%S}'")      # one day of overlap, so nothing falls between two runs
        if c.get('plant_field'): want.append('(' + ' or '.join(f"{c['plant_field']} eq '{p}'" for p in s.cfg['plants'] if re.fullmatch(r'\w+', p)) + ')')
        if want: q['$filter'] = ' and '.join(want)
        url = f"{base}/{c['service']}/{c['entity']}?" + urllib.parse.urlencode(q, quote_via=urllib.parse.quote); auth = 'Basic ' + base64.b64encode(f"{os.environ[c['user_name_in']]}:{os.environ[c['password_in']]}".encode()).decode()
        op = urllib.request.build_opener(SameHost); rows = []; seen = set()
        while url:
            v = urllib.parse.urlsplit(url)
            if (v.scheme, v.hostname, v.port) != (u.scheme, u.hostname, u.port): raise Refused('the next page is on another server')
            if url in seen or len(seen) >= c.get('most_pages', 2000): raise Refused('too many pages, or the same page twice')
            seen.add(url)
            with op.open(urllib.request.Request(url, headers={'Authorization': auth, 'Accept': 'application/json'}, method='GET'), timeout=60) as a: d = json.loads(a.read())
            part = d['d'].get('results', d['d']) if isinstance(d, dict) and 'd' in d else d.get('value') if isinstance(d, dict) else None
            if not isinstance(part, list): raise Refused('the answer is not a list of records')
            rows += part; nx = (d.get('d') or {}).get('__next') if 'd' in d else d.get('@odata.nextLink'); url = urllib.parse.urljoin(url, nx) if nx else None
        b = json.dumps(dict(connector=c['name'], system=c['system'], plants=s.cfg['plants'], service=c['service'], entity=c['entity'], extracted_at=f'{s.now():%Y-%m-%d %H:%M:%S}', changed_since=since, count=len(rows), records=rows), ensure_ascii=False).encode()
        out = s.home / '0_staging' / c['name'] / f"{c['name']}__{s.now():%Y-%m-%d_%H%M%S}__{sha(b)[:8]}.json"; out.parent.mkdir(parents=True, exist_ok=True)
        with open(out, 'xb') as f: f.write(b)
        return len(rows), sha(b), out.relative_to(s.home).as_posix(), f'{len(rows)} record(s) kept in staging, not matched to the master yet'
def main(argv=None):
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter); p.add_argument('--home', default=str(HOME)); p.add_argument('cmd', choices=['run', 'status']); a = p.parse_args(argv); l = Links(a.home)
    if a.cmd == 'status':
        for x in l.status(): print(f"{x['state']:<8}{x['name']:<32}{x['system']:<16}" + ('needs: ' + ', '.join(x['needs']) if x['needs'] else 'complete'))
        return 0
    d = l.run(); print('Links: ' + ('; '.join(f'{n} {r}, {m}' for n, r, k, m in d) if d else 'none is switched on')); return int(any(r != 'OK' for _, r, _, _ in d))
if __name__ == '__main__': sys.exit(main())
