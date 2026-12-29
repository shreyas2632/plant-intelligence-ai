#!/usr/bin/env python3
"""The daily monitoring page: did everything arrive, was it good, and did every job finish. It reads; it never changes the plant data.

  python3 code/monitor.py run      12_quality/Monitor.html, Data_Quality_Report.xlsx and monitor.json
"""
import argparse, datetime as dt, html, json, os, re, sqlite3, sys
from pathlib import Path
HERE = Path(__file__).resolve().parent; sys.path.insert(0, str(HERE)); HOME = HERE.parent
import intake as I, connect as K, mis as M
X = M.xlsxwriter
JOBS = [('MIS workbooks', '7_mis/status.json'), ('Finance workbook', '7_mis/finance_status.json'), ('Safety and ESG', '7_mis/esg_status.json'), ('Department files', '7_mis/dept_status.json'), ('Planning workbooks', '7_mis/plan_status.json'), ('Annual plan', '7_mis/aop_status.json'), ('Backup', 'logs/backup_status.json'), ('Daily summary', '7_mis/summary_status.json'), ('Review packs', '8_reviews/review_status.json'), ('Audit files', '9_audit/audit_status.json'), ('Power BI data', '10_powerbi/powerbi_status.json'), ('Dashboards', '10_powerbi/view_status.json'), ('Plant Intelligence assistant', '11_ask/ask_status.json')]
def ro(p):
    c = sqlite3.connect(f'{Path(p).resolve().as_uri()}?mode=ro', uri=True); c.row_factory = sqlite3.Row; return c
SLOW, MODEL_DAYS = 40, 9                                                                             # minutes; the weekly learning takes about 10
class Monitor:
    def __init__(s, home=HOME, now=None): s.home = Path(home); s.t = now or dt.datetime.now(); s.bad = []
    def facts(s):
        k = I.Intake(s.home, s.t); i = k.db; run = i.execute("SELECT * FROM runs WHERE result<>'RUNNING' ORDER BY started_at DESC LIMIT 1").fetchone()
        if not run: raise I.Problem('No intake run yet')
        day = run['business_day']; D = dt.date.fromisoformat(day); src = []
        for f in k.cfg['sources']:
            z = i.execute('SELECT * FROM source_days WHERE source=? AND data_day=?', (f['name'], day)).fetchone(); a = i.execute("SELECT * FROM files WHERE source=? AND status='ACCEPTED' ORDER BY data_day DESC, file_id DESC LIMIT 1", (f['name'],)).fetchone(); due = k.due(f, D)
            src.append(dict(source=f['name'], system=f['system'], due=bool(due and not f.get('due_after_days')), state=(z['state'] if z else 'MISSING' if due and not f.get('due_after_days') else 'NOT DUE'), last_day=a['data_day'] if a else None, rows=a['row_count'] if a else None, received_at=a['received_at'] if a else None))
        exp = [x for x in src if x['due']]; got = [x for x in exp if x['state'] in ('RECEIVED', 'RECEIVED LATE', 'COVERED')]
        F = {r[0]: r[1] for r in i.execute('SELECT f.status, COUNT(*) FROM files f JOIN runs r USING(run_id) WHERE r.business_day=? GROUP BY 1', (day,))}; miss = [dict(r) for r in i.execute("SELECT source, data_day, state, note FROM source_days WHERE state NOT IN ('RECEIVED','RECEIVED LATE','COVERED','NOT DUE YET','NOT DUE') ORDER BY data_day DESC")]
        unsent = i.execute('SELECT COUNT(*) FROM outbox').fetchone()[0]; n, changed = k.verify(); refused = [dict(r) for r in i.execute("SELECT file_id, source, file_name, data_day, status, reasons, received_at FROM files WHERE status IN ('HELD','REJECTED') ORDER BY file_id DESC LIMIT 50")]; i.close()
        m = ro(s.home / '5_master/master.db'); ld = m.execute('SELECT * FROM _load_log ORDER BY load_id DESC LIMIT 1').fetchone(); good = m.execute("SELECT MAX(loaded_at) FROM _load_log WHERE result='OK'").fetchone()[0]; first = (ld['loaded_at'] or '')[:10]
        up = m.execute("SELECT COALESCE(SUM(rows_new),0), COALESCE(SUM(rows_changed),0), COALESCE(SUM(rows_removed),0) FROM _load_log WHERE result='OK' AND kind='DAILY' AND date(loaded_at)=?", (first,)).fetchone(); q = [dict(r) for r in m.execute('SELECT * FROM data_quality_daily WHERE data_day=? ORDER BY source', (day,))]; T = lambda c: sum(r[c] or 0 for r in q)
        trend = [dict(r) for r in m.execute('SELECT data_day, SUM(rows) AS rows, SUM(good) AS good, SUM(held) AS held, SUM(copies_dropped) AS copies, SUM(values_blanked) AS blanked FROM data_quality_daily GROUP BY 1 ORDER BY 1 DESC LIMIT 14')][::-1]; prob = [dict(r) for r in m.execute("SELECT check_name, table_name, COUNT(*) AS n, MAX(data_day) AS last_day, MAX(owner) AS owner, MAX(cause) AS cause FROM data_problems WHERE status='OPEN' AND data_day>=? GROUP BY 1,2 ORDER BY 3 DESC", ((D - dt.timedelta(days=6)).isoformat(),))]
        fk = len(m.execute('PRAGMA foreign_key_check').fetchall()); tables = m.execute("SELECT COUNT(*) FROM sqlite_master WHERE type='table' AND name NOT LIKE '\\_%' ESCAPE '\\' AND name NOT LIKE 'sqlite%'").fetchone()[0]; batches = m.execute('SELECT MIN(manufactured_date), COUNT(*) FROM batches').fetchone(); m.close()
        rec = [dict(check='Raw copies still the same as on arrival', passed=not changed, detail=f'{n} files compared' + (f', {len(changed)} differ' if changed else '')), dict(check='Every link points to a real record', passed=fk == 0, detail=f'{fk} broken links in {tables} tables'), dict(check='Master holds what the checks passed', passed=ld['result'] == 'OK', detail=ld['message'] or '')]; jobs = []
        for name, p in JOBS:
            p = s.home / p
            if not p.exists(): jobs.append(dict(job=name, result='NOT RUN YET', at='', note='')); continue
            try: j = json.loads(p.read_text(encoding='utf-8'))
            except ValueError: jobs.append(dict(job=name, result='UNREADABLE', at='', note='The status file is damaged')); continue
            old = ld['result'] == 'OK' and (j.get('data_until') or j.get('data_day') or j.get('data_to') or '')[:10]; r = j.get('result', '?'); jobs.append(dict(job=name, result='BEHIND' if r == 'OK' and old and old < day else r, at=j.get('at', ''), note=j.get('message') or ''))
            for c in j.get('checks', []):
                if not c.get('passed'): rec.append(dict(check=c['check'], passed=False, detail=name))
        cs = [json.loads((s.home / p).read_text(encoding='utf-8')).get('checks', []) for _, p in JOBS[:2] if (s.home / p).exists()]; nc = sum(map(len, cs))
        if nc: rec.append(dict(check='MIS and finance totals counted a second way', passed=all(c['passed'] for x in cs for c in x), detail=f'{nc} totals'))
        ml = dict(state='NOT BUILT', at='', models=0, moved=0); p = s.home / '6_analysis/analysis.db'
        if p.exists():
            a = ro(p)
            try: r = a.execute('SELECT * FROM runs ORDER BY rowid DESC LIMIT 1').fetchone(); h = a.execute('SELECT state FROM model_health').fetchall(); ml = dict(state=r['result'], at=r['started_at'], models=len(h), moved=sum('changed' in (x[0] or '') for x in h), worse=sum(not (x[0] or '').startswith('OK') for x in h))
            except sqlite3.Error as e: ml['state'] = 'UNREADABLE'
            a.close()
        jobs += [dict(job='Forecasts and analysis', result=ml['state'], at=ml['at'], note=''), dict(job='Intake', result=run['result'], at=run['finished_at'] or '', note=run['message'] or ''), dict(job='Master database', result=ld['result'], at=ld['loaded_at'], note=ld['message'] or '')]
        warn = []; w = s.home / '7_mis/summary_sending.json'; ss = next(j for j in jobs if j['job'] == 'Daily summary'); age = None
        try: waiting = json.loads(w.read_text(encoding='utf-8')); waiting = waiting.get('open') is True and waiting.get('data_day') == day
        except (OSError, ValueError, AttributeError): waiting = False
        if waiting: warn.append('Daily summary: no answer from the email service yet, so the slides have plain words. The next run asks again')
        if unsent: warn.append(f'{unsent} run report(s) not delivered to the alarm service. The next run sends them')
        try: age = (dt.date.fromisoformat(day) + dt.timedelta(days=1) - dt.date.fromisoformat(json.loads((s.home / '6_analysis/today.json').read_text(encoding='utf-8'))['trained'][:10])).days
        except (OSError, ValueError, KeyError, TypeError): pass
        if age is not None and age > MODEL_DAYS: warn.append(f'Forecast models are {age} days old. They should learn again every 7 days')
        t_runs, slow = s.runs(); warn += slow
        links = K.Links(s.home, s.t).status(); fail = [j for j in jobs if j['result'] not in ('OK', 'WAITING', 'NOT RUN YET', 'NOT BUILT') and not (j['job'] == 'Intake' and j['result'] == 'ATTENTION')]
        rows, ok = T('rows'), T('good'); score = round(100 * ok / rows, 2) if rows else None; attention = miss or fail or warn or not all(r['passed'] for r in rec) or F.get('HELD') or T('held')
        return dict(made_at=f'{s.t:%Y-%m-%d %H:%M:%S}', plant=k.cfg['plant_id'], day=day, result='ATTENTION' if attention else 'OK', last_good=good, expected=len(exp), received=len(got), accepted=F.get('ACCEPTED', 0), held_files=F.get('HELD', 0), refused_files=F.get('REJECTED', 0), duplicate_files=F.get('DUPLICATE', 0), records=rows, new=up[0], updated=up[1], removed=up[2], held_rows=T('held'), copies=T('copies_dropped'), blanked=T('values_blanked'), broken_links=fk, score=score, reconciliation=rec, jobs=jobs, failed=fail, links=links, ml=ml, warnings=warn, unsent=unsent, model_age=age, run_minutes=t_runs, missing=miss, sources=src, trend=trend, problems=prob, refused=refused, history=[batches[0][:10] if batches[0] else None, batches[1]], load_day=first)
    def runs(s):
        """Minutes of this run so far, and runs of the last two days that were cut off or took far too long, which on a Mac usually means that it slept."""
        p = s.home / 'logs/run_times.txt'; start = {}; ends = {}; nap = {}; out = []; me = os.environ.get('PLANT_RUN'); now = None
        if not p.exists(): return None, []
        for l in p.read_text(encoding='utf-8', errors='replace').splitlines()[-400:]:
            m = re.fullmatch(r'(START|END) (\S+) (\d{4}-\d\d-\d\d \d\d:\d\d:\d\d)', l)
            z = re.fullmatch(r'SLEPT (\S+) (\d+)', l)
            if z: nap[z[1]] = int(z[2]) / 60
            if m: (start if m[1] == 'START' else ends)[m[2]] = dt.datetime.fromisoformat(m[3])
        for k, a in start.items():
            if k == me: now = round((s.t - a).total_seconds() / 60, 1); b = s.t
            else: b = ends.get(k)
            if (s.t - a).total_seconds() > 2 * 86400: continue
            if b is None:
                if (s.t - a).total_seconds() > 3 * 3600: out.append(f'The run of {a:%d %b %H:%M} did not finish. The Mac was probably switched off')
            elif k in nap: out.append(f'The run of {a:%d %b %H:%M} took {(b - a).total_seconds() / 60:.0f} minutes, because the Mac slept for {nap[k]:.0f} of them. Keep it plugged in with the lid open')
            elif (b - a).total_seconds() > SLOW * 60: out.append(f'The run of {a:%d %b %H:%M} took {(b - a).total_seconds() / 60:.0f} minutes. The Mac probably slept')
        return now, out
    def page(s, d):
        e = lambda x: html.escape(str(x if x is not None else '-')); num = lambda x: f'{x:,}' if isinstance(x, int) else e(x); off = sum(l['state'] != 'ON' for l in d['links']); good = all(r['passed'] for r in d['reconciliation'])
        tile = lambda t, v, n='', c='': f'<div class="t {c}"><p>{e(t)}</p><b>{v}</b><small>{e(n)}</small></div>'; show = lambda x: f'{dt.date.fromisoformat(x[:10]):%d %b %Y}' if x else '-'
        L = [tile('Last good load', show(d['last_good']), (d['last_good'] or '')[11:16]), tile('Files, received of expected', f"{d['received']} of {d['expected']}", 'All in' if d['received'] == d['expected'] else 'Some are missing', '' if d['received'] == d['expected'] else 'bad'), tile('Records received', num(d['records']), f"for {show(d['day'])}"), tile('New records added', num(d['new']), f"load of {show(d['load_day'])}"), tile('Records updated', num(d['updated']), 'old value kept in the log'), tile('Records held back', num(d['held_rows']), 'waiting for a person', 'bad' if d['held_rows'] else ''), tile('Repeated records dropped', num(d['copies']), 'sent twice by the source'), tile('Data quality score', f"{d['score']}%" if d['score'] is not None else '-', 'rows that passed', 'bad' if d['score'] is not None and d['score'] < 98 else ''),
            tile('Totals and history', 'Agree' if good else 'Differ', f"{len(d['reconciliation'])} checks", '' if good else 'bad'), tile('Failed jobs', num(len(d['failed'])), ', '.join(j['job'] for j in d['failed']) or 'none', 'bad' if d['failed'] else ''), tile('Source links not connected', f'{off} of {len(d["links"])}', 'files are used instead', 'wait'), tile('Forecast models', num(d['ml']['models']), (f"{d['ml']['worse']} with a grown error" if d['ml'].get('worse') else 'none with a grown error') if d['ml']['models'] else d['ml']['state'], 'wait' if d['ml'].get('worse') else '')]
        tb = lambda h, R: '<div class=x><table><tr>' + ''.join(f'<th>{e(x)}</th>' for x in h) + '</tr>' + ''.join('<tr>' + ''.join(f'<td class="{"n" if isinstance(x, (int, float)) else ""}">{num(x) if isinstance(x, int) else e(x)}</td>' for x in r) + '</tr>' for r in R) + '</table></div>' if R else '<p class=none>Nothing to show.</p>'
        top = max([t['rows'] for t in d['trend']] or [1]); bars = ''.join(f'<div title="{e(t["data_day"])}: {t["rows"]:,} rows, {t["held"]} held"><i style="height:{max(2, round(120 * t["rows"] / top))}px"></i><span>{int(t["data_day"][8:])}</span></div>' for t in d['trend'])
        note = [f"{m['source']}, {show(m['data_day'])}: {m['note'] or m['state']}" for m in d['missing']] + [f"{j['job']}: {j['result']} {j['note']}" for j in d['failed']] + [f"{r['check']}: {r['detail']}" for r in d['reconciliation'] if not r['passed']]
        note += d['warnings']
        if d['held_rows']: note.append(f"{d['held_rows']} rows wait in problems_to_decide.xlsx")
        return f'''<!doctype html><html lang=en><meta charset=utf-8><meta name=viewport content="width=device-width,initial-scale=1"><title>Plant monitor</title><style>
*{{box-sizing:border-box}}body{{margin:0;font:15px/1.5 "Segoe UI",Arial,sans-serif;background:#F4F7FA;color:#10273B}}header{{background:#10273B;color:#fff;padding:22px 28px}}h1{{margin:0;font-size:25px}}header p{{margin:2px 0 0;color:#C9D6E2}}main{{max-width:1180px;margin:auto;padding:22px 20px}}
.g{{display:grid;grid-template-columns:repeat(auto-fit,minmax(205px,1fr));gap:12px}}.t{{background:#fff;border:1px solid #CBD5DE;border-radius:9px;padding:13px 15px}}.t p{{margin:0;font-size:13.5px;color:#4A5865}}.t b{{font-size:25px;display:block;line-height:1.35}}.t small{{color:#4A5865;font-size:12.5px}}.t.bad{{background:#FDECE6;border-color:#C5512A}}.t.wait{{background:#FFF7DF;border-color:#C9A227}}
.m{{padding:13px 17px;border-radius:9px;margin:0 0 16px;background:#E2F2E9;border:1px solid #1F7A4D}}.m.bad{{background:#FDECE6;border-color:#C5512A}}.m ul{{margin:5px 0 0;padding-left:20px}}h2{{font-size:18px;margin:26px 0 9px}}.x{{overflow-x:auto;background:#fff;border:1px solid #CBD5DE;border-radius:9px}}table{{border-collapse:collapse;width:100%;font-size:14px}}th{{text-align:left;background:#E8EEF4}}th,td{{padding:7px 11px;border-bottom:1px solid #E3E9EF;vertical-align:top}}td.n{{text-align:right;font-variant-numeric:tabular-nums}}
.b{{display:flex;gap:7px;align-items:flex-end;background:#fff;border:1px solid #CBD5DE;border-radius:9px;padding:15px;height:178px}}.b div{{flex:1;text-align:center;font-size:12px}}.b i{{display:block;background:#2F6DA8;border-radius:3px 3px 0 0}}.none{{color:#4A5865}}footer{{color:#4A5865;font-size:13px;margin-top:26px}}</style>
<header><h1>Plant {e(d["plant"])}: data monitor</h1><p>Data of {show(d["day"])}, checked {show(d["made_at"])} at {d["made_at"][11:16]}</p></header><main>
<div class="m {'' if d['result'] == 'OK' else 'bad'}"><b>{'Everything arrived and every job finished.' if d['result'] == 'OK' else 'Something needs attention.'}</b>{'<ul>' + ''.join(f'<li>{e(x)}</li>' for x in note[:12]) + '</ul>' if note else ''}</div>
<div class=g>{''.join(L)}</div><h2>Records received, last {len(d['trend'])} days</h2><div class=b>{bars}</div>
<h2>Files</h2>{tb(['Source', 'System', 'This day', 'Newest data', 'Rows', 'Received'], [[x['source'], x['system'], x['state'].capitalize(), show(x['last_day']), x['rows'], x['received_at']] for x in d['sources']])}
<h2>Known problems, last 7 days</h2>{tb(['Problem', 'Table', 'How many', 'Last seen', 'Likely cause', 'Who'], [[x['check_name'].capitalize(), x['table_name'], x['n'], show(x['last_day']), x['cause'], x['owner']] for x in d['problems']])}
<h2>Totals and history</h2>{tb(['Check', 'Result', 'Detail'], [[x['check'], 'Passed' if x['passed'] else 'Failed', x['detail']] for x in d['reconciliation']])}
<h2>Jobs</h2>{tb(['Job', 'Result', 'Finished', 'Note'], [[x['job'], x['result'], x['at'], x['note']] for x in d['jobs']])}
<h2>Links to source systems</h2>{tb(['Link', 'System', 'State', 'Still needed'], [[x['name'], x['system'], {'ON': 'On', 'OFF': 'Off', 'BLOCKED': 'Blocked'}[x['state']], ', '.join(x['needs'])] for x in d['links']])}
<footer>All data is synthetic. This page does not show that any rule or certificate is met.</footer></main></html>'''
    def book(s, d, path):
        wb = X.Workbook(str(path)); wb.set_properties(dict(title='Data quality report', subject='Synthetic data')); f = lambda **k: wb.add_format(dict(font_name='Calibri', font_size=11, **k)); H = f(bold=True, bg_color='#1F3864', font_color='white', border=1, text_wrap=True, valign='vcenter'); T = f(border=1, border_color='#D9E1EE', valign='top', text_wrap=True); N = f(border=1, border_color='#D9E1EE', num_format='#,##0', valign='top'); P = f(border=1, border_color='#D9E1EE', num_format='0.00"%"')
        def sheet(name, h, R, W):
            w = wb.add_worksheet(name); w.hide_gridlines(2); w.freeze_panes(1, 0); w.set_landscape(); w.fit_to_pages(1, 0)
            for i, (a, z) in enumerate(zip(h, W)): w.set_column(i, i, z); w.write(0, i, a, H)
            for y, r in enumerate(R, 1):
                for x, v in enumerate(r): w.write_number(y, x, v, P if isinstance(v, float) and h[0] == 'Item' and r[0] == 'Data quality score' else N) if isinstance(v, (int, float)) else w.write_string(y, x, str(v if v is not None else '-'), T)
        sheet('Summary', ['Item', 'Value'], [['Data day', d['day']], ['Last good load', d['last_good']], ['Files expected', d['expected']], ['Files received', d['received']], ['Files missing, all days', len(d['missing'])], ['Files accepted', d['accepted']], ['Files held', d['held_files']], ['Files refused', d['refused_files']], ['Files sent twice', d['duplicate_files']], ['Records received', d['records']], ['New records', d['new']], ['Updated records', d['updated']], ['Removed records', d['removed']], ['Records held back', d['held_rows']], ['Repeated records dropped', d['copies']], ['Values missing or not trusted', d['blanked']], ['Broken links', d['broken_links']], ['Data quality score', d['score']], ['Failed jobs', len(d['failed'])], ['Reports not delivered', d['unsent']], ['Age of the forecast models, days', d['model_age'] if d['model_age'] is not None else '-'], ['Minutes of this run', d['run_minutes'] if d['run_minutes'] is not None else '-']], [34, 24])
        sheet('Files', ['Source', 'System', 'This day', 'Newest data', 'Rows', 'Received'], [[x['source'], x['system'], x['state'], x['last_day'], x['rows'], x['received_at']] for x in d['sources']], [24, 14, 16, 14, 10, 20]); sheet('Problems', ['Problem', 'Table', 'How many', 'Last seen', 'Likely cause', 'Who'], [[x['check_name'], x['table_name'], x['n'], x['last_day'], x['cause'], x['owner']] for x in d['problems']], [28, 26, 10, 13, 60, 22])
        sheet('Held and refused', ['File no', 'Source', 'File', 'Day', 'Result', 'Reason', 'Received'], [[x['file_id'], x['source'], x['file_name'], x['data_day'], x['status'], '; '.join(json.loads(x['reasons'] or '[]')), x['received_at']] for x in d['refused']], [8, 22, 36, 12, 11, 70, 20]); sheet('Totals', ['Check', 'Result', 'Detail'], [[x['check'], 'Passed' if x['passed'] else 'Failed', x['detail']] for x in d['reconciliation']], [46, 10, 50]); sheet('Last days', ['Day', 'Records', 'Good', 'Held', 'Repeats dropped', 'Values not trusted'], [[x['data_day'], x['rows'], x['good'], x['held'], x['copies'], x['blanked']] for x in d['trend']], [13, 11, 11, 9, 16, 18]); wb.close()
    def run(s):
        d = s.facts(); o = s.home / '12_quality'; o.mkdir(exist_ok=True); a = o / 'building.html'; a.write_text(s.page(d), encoding='utf-8'); a.replace(o / 'Monitor.html'); b = o / 'building_report.xlsx'; s.book(d, b); b.replace(o / 'Data_Quality_Report.xlsx'); c = o / 'building.json'; c.write_text(json.dumps(d, indent=1), encoding='utf-8'); c.replace(o / 'monitor.json'); return d
def main(argv=None):
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter); p.add_argument('--home', default=str(HOME)); p.add_argument('cmd', choices=['run']); a = p.parse_args(argv)
    try: d = Monitor(a.home).run()
    except Exception as e: print(f'Monitor FAILED: {type(e).__name__}: {e}'); return 2
    print(f"Monitor: {d['result']}, {d['received']} of {d['expected']} files, {d['records']:,} records, quality {d['score']}%, {len(d['failed'])} failed job(s)" + ''.join('\n  ' + x for x in d['warnings'])); return 0
if __name__ == '__main__': sys.exit(main())
