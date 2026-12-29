#!/usr/bin/env python3
"""Runs the whole pipeline on the synthetic plant, in a new folder demo_run/. Nothing outside that folder is touched and nothing is sent anywhere.

  python3 demo.py          files, checks, fixes, master database, MIS, finance, daily slides, department and ESG reports, review packs, audit files, Power BI and web dashboards, assistant (about 3 minutes)
  python3 demo.py --ml     also trains and tests the forecasts first (10 to 20 minutes more)
"""
import json, shutil, subprocess, sys, time, zipfile
from pathlib import Path
ROOT = Path(__file__).resolve().parent; RUN = ROOT / 'demo_run'; DATA = RUN / 'dataset'; FIRST = '2026-12-22'
def step(what, *cmd, ok=(0,)):
    t = time.time(); print(f'\n--- {what}', flush=True); r = subprocess.run([sys.executable, *cmd], cwd=RUN).returncode
    if r not in ok: raise SystemExit(f'Stopped at: {what} (code {r})')
    print(f'    {time.time() - t:.0f} s')
def main():
    if RUN.exists(): raise SystemExit('demo_run/ is already there. Delete or rename it, then run this again.')
    shutil.copytree(ROOT / 'pipeline', RUN); zipfile.ZipFile(ROOT / 'data' / 'pharma_plant_ph01_synthetic.zip').extractall(DATA / '02 Data CSV')
    (RUN / 'settings' / 'ai.json').write_text(json.dumps({**json.loads((RUN / 'settings' / 'ai.json').read_text(encoding='utf-8')), 'on': False}), encoding='utf-8')
    now = ['--now', '2026-12-23T09:10']
    step('Two weeks of daily files arrive, some of them faulty', 'code/simulate_two_weeks.py', 'dataset'); step('The files of 22 December arrive', 'code/deliver_day.py', '--day', '2026-12-22', '--dataset', 'dataset'); step('The budget file of the finance team arrives', 'code/deliver_day.py', '--day', '2026-12-01', '--only', 'finance_budget', '--dataset', 'dataset'); step('File checks', 'code/intake.py', *now, 'run', ok=(0, 1))
    step('Learn normal ranges from history', 'code/check.py', *now, 'learn', '--dataset', 'dataset'); step('Check the values', 'code/check.py', *now, 'run', ok=(0, 1)); step('Build the master database with history', 'code/load.py', *now, 'build', '--dataset', 'dataset'); step('Load the checked days', 'code/load.py', *now, 'run')
    conf = json.loads((RUN / 'settings' / 'sources.json').read_text(encoding='utf-8'))
    for f in conf['sources']:
        if f.get('starts_on'): f['starts_on'] = FIRST                                             # here the business files join on the last day of the demo
    (RUN / 'settings' / 'sources.json').write_text(json.dumps(conf, indent=1), encoding='utf-8')
    later = ['--now', '2026-12-23T09:40']; new = [f['name'] for f in conf['sources'] if f.get('starts_on')]
    step('Seven business files join: make their history', str(ROOT / 'generator' / 'business_tables.py'), 'dataset', 'dataset/02 Data CSV/Business'); step('Three safety, environment and ESG files join: make their history', str(ROOT / 'generator' / 'esg_tables.py'), 'dataset', 'dataset/02 Data CSV/Safety and ESG'); step('Take in their history', 'code/load.py', *later, 'extend', '--dataset', 'dataset'); step('Their first daily files arrive', 'code/deliver_day.py', '--day', FIRST, '--dataset', 'dataset', *[x for n in new for x in ('--only', n)])
    step('File checks', 'code/intake.py', *later, 'run', ok=(0, 1)); step('Check the values', 'code/check.py', *later, 'run', ok=(0, 1)); step('Load the first day', 'code/load.py', *later, 'run')
    if '--ml' in sys.argv: step('Forecasts: keep the sensor history', 'ml/run.py', 'setup', '--dataset', 'dataset'); step('Forecasts: train and test', 'ml/run.py', 'full')
    for what, f in (('Daily and Monthly MIS', 'mis'), ('Finance workbook', 'finance'), ('Safety and ESG reports', 'esg'), ('Operations, procurement and sales reports', 'dept'), ('Planning workbooks', 'plan'), ('Annual Operating Plan', 'aop'), ('Daily summary slides', 'summary'), ('Review packs: Excel, PowerPoint, Word', 'review'), ('Audit files', 'audit'), ('Power BI tables', 'powerbi')): step(what, f'code/{f}.py', *now, 'run')
    step('Clean data and master data as tables for Excel', 'code/tables.py', 'run')
    step('Register of all datasets and links', 'code/register.py', 'run'); step('Data monitor', 'code/monitor.py', 'run', ok=(0, 1))
    step('Power BI project', 'code/powerbi_build.py'); step('The dashboards as a web page', 'code/powerbi_view.py'); step('Power BI measures against the MIS', 'code/powerbi_check.py')
    step('Safe copy for the assistant, tested with 60 questions', 'code/ask_data.py', *now, 'run'); step('Ask it something', 'code/ask_plant.py', *now, 'call', 'split_figure', '{"figure": "EBITDA", "by": "cause", "period": "last month"}'); step('Extension for the Claude app', 'code/ask_build.py')
    print(f'\nDone. Open the folder {RUN.name}: 7_mis, 8_reviews, 9_audit, 10_powerbi (Dashboards.html opens in any browser), 11_ask.')
if __name__ == '__main__': main()
