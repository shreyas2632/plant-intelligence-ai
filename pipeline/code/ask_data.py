#!/usr/bin/env python3
"""The safe copy that the assistant reads: 11_ask/plant.db.

  python3 code/ask_data.py run        make it, test it with 60 questions, then put it in place (done by every scheduled run)
  python3 code/ask_data.py status

The assistant never opens the master database. This copy has the same records without people: employee numbers never reach it, so no
question can bring them up. It also holds every figure of the workbooks, day by day, and this morning's forecasts.
A new copy replaces the old one only when all 60 questions with a known answer are right on it (code/ask_test.py).
"""
import argparse, array, datetime as dt, json, os, re, sqlite3, sys, time
from pathlib import Path
import mis as M, finance as F, review as R, figures as G
PEOPLE = {'audit_trail': ['user_id'], 'batch_steps': ['operator_id', 'verified_by'], 'batches': ['qa_reviewer_id'], 'deviations': ['raised_by'], 'maintenance_orders': ['technician_id'], 'qc_inspections': ['analyst_id'], 'qc_results': ['analyst_id'], 'shift_attendance': ['attendance_id', 'employee_id']}
ONLY_PEOPLE = ['employees', 'batch_step_operators']                             # these tables stay out; headcount replaces employees
PERSON = re.compile(r'\b(EMP|USR)-\d')
DEFAULT = dict(hide_people=True, max_rows=100, max_seconds=8, log=True)
REPORTS = [('Operations report', '7_mis/Operations_Report.xlsx'), ('Procurement report', '7_mis/Procurement_Report.xlsx'), ('Sales report', '7_mis/Sales_Report.xlsx'), ('Safety report', '7_mis/Safety_Report.xlsx'), ('ESG report', '7_mis/ESG_Report.xlsx'), ('Daily MIS', '7_mis/Daily_MIS.xlsx'), ('Monthly MIS', '7_mis/Monthly_MIS.xlsx'), ('Finance workbook', '7_mis/Finance_MIS.xlsx'), ('Action list', '7_mis/Action_List.xlsx'), ('Profit analysis', '7_mis/Profit_Analysis.xlsx'), ('Money lost', '7_mis/Money_Lost.xlsx'), ('Cash forecast', '7_mis/Cash_Forecast.xlsx'), ('What if', '7_mis/What_If.xlsx'), ('Decision log', '7_mis/Decision_Log.xlsx'), ('Annual Operating Plan', '7_mis/AOP_*.xlsx'), ('Daily summary slides', '7_mis/Daily_Summary.pptx'), ('Review packs', '8_reviews'), ('Audit files', '9_audit'), ('Forecast report', '6_analysis/report.html'), ('Forecast actions', '6_analysis/actions_today.xlsx'), ('Power BI project', '10_powerbi/Plant PH01.pbip'), ('Form to approve a fix', '4_decisions/problems_to_decide.xlsx')]

HOURLY = 'sensor_hourly_history'                                                   # the older sensor readings; in the master or next to the forecasts
class Copy(R.Review):
    def __init__(s, home=M.HOME, now=None):
        super().__init__(home, now); s.out = s.home / '11_ask'; p = s.home / 'settings' / 'ask.json'
        if not p.exists(): p.write_text(json.dumps(DEFAULT, indent=1), encoding='utf-8')
        s.opt = {**DEFAULT, **json.loads(p.read_text(encoding='utf-8'))}

    # ------------------------------------------------------------ build
    def build(s, path):
        s.read(); G.add(s); path.unlink(missing_ok=True); c = sqlite3.connect(f'file:{path}', uri=True, isolation_level=None); c.execute('PRAGMA journal_mode=OFF'); c.execute('PRAGMA synchronous=OFF')
        c.execute('ATTACH ? AS m', (f'file:{s.home / "5_master" / "master.db"}?mode=ro',)); old = s.home / '6_analysis' / 'sensor_history.db'; there = [t for t, in c.execute("SELECT name FROM m.sqlite_master WHERE type='table' ORDER BY name")]; hour = 'm' if HOURLY in there else 'h' if old.exists() else ''
        if hour == 'h': c.execute('ATTACH ? AS h', (f'file:{old}?mode=ro',))
        c.execute('BEGIN'); hide = s.opt['hide_people']
        for t in there:
            if t.startswith(('_', 'sqlite_')) or t == HOURLY or (hide and t in ONLY_PEOPLE): continue
            cols = [r[1] for r in c.execute(f'PRAGMA m.table_info("{t}")') if not r[1].startswith('_') and not (hide and r[1] in PEOPLE.get(t, []))]
            c.execute(f'CREATE TABLE "{t}" AS SELECT {", ".join(chr(34) + k + chr(34) for k in cols)} FROM m."{t}"' + (' ORDER BY work_date, shift, department, attendance_status, overtime_hours' if t == 'shift_attendance' and hide else ''))
        if hide: c.execute('CREATE TABLE headcount AS SELECT department, role, COUNT(*) AS people FROM m.employees GROUP BY 1, 2')
        for kind, sql in c.execute("SELECT type, sql FROM m.sqlite_master WHERE type IN ('index','view') AND sql IS NOT NULL AND tbl_name NOT LIKE '\\_%' ESCAPE '\\' ORDER BY type").fetchall():
            t = re.search(r' ON "?(\w+)"?\(', sql) if kind == 'index' else None
            if HOURLY in sql or 'v_sensor_hourly' in sql: continue                  # both are in machine_readings_hourly
            if t and hide and (t[1] in ONLY_PEOPLE or any(f'"{k}"' in sql for k in PEOPLE.get(t[1], []))): continue
            c.execute(sql)
        for t, k in (('dispatches', 'dispatch_date'), ('equipment_downtime', 'started_at'), ('inventory_movements', 'posted_at'), ('material_consumption', 'issued_at'), ('batch_steps', 'finished_at'), ('batches', 'batch_id'), ('material_lots', 'material_lot_id'), ('shift_attendance', 'work_date'), ('purchase_orders', 'purchase_order_id')): c.execute(f'CREATE INDEX a_{t}_{k} ON {t}({k})')
        cols = 'hour, equipment_id, running_minutes, vibration_mm_s, temperature_c, motor_current_a, power_kw'; c.execute('CREATE TABLE machine_readings_hourly AS ' + (f'SELECT {cols} FROM {hour}.{HOURLY} WHERE hour<(SELECT COALESCE(MIN(reading_at), \'9999\') FROM m.sensor_readings_15min) UNION ALL ' if hour else '') + f'SELECT {cols} FROM m.v_sensor_hourly'); c.execute('CREATE INDEX a_readings ON machine_readings_hourly(equipment_id, hour)')
        s.forecasts(c); s.analysis(c); s.plan_year(c); c.execute('CREATE TABLE _figures(id TEXT PRIMARY KEY, kind TEXT, data BLOB)')
        for k, v in s.v.items(): c.execute('INSERT INTO _figures VALUES(?,?,?)', (k, 'closing' if k in s.balance else 'opening' if k in s.opening else 'sum', array.array('d', v).tobytes()))
        c.execute('CREATE TABLE _about(k TEXT PRIMARY KEY, v TEXT)'); say = lambda k, v: c.execute('INSERT INTO _about VALUES(?,?)', (k, json.dumps(v)))
        say('data_until', s.asof.isoformat()); say('first_day', M.FIRST.isoformat()); say('closed', [d.isoformat() for d in s.closed]); say('days', s.n); say('made_at', f'{s.now():%Y-%m-%d %H:%M}'); say('people', 'hidden' if hide else 'shown'); say('byte_order', sys.byteorder)
        say('reports', [(n, str(q.relative_to(s.home))) for n, p in REPORTS for q in (sorted(s.home.glob(p))[-1:] if '*' in p else [s.home / p]) if q.exists()]); say('forecast_until', s.forecast_until); say('analysis_until', s.analysis_until); c.execute('COMMIT'); c.execute('ANALYZE main')
        if hide: s.no_people(c)
        c.execute('DETACH m'); hour == 'h' and c.execute('DETACH h'); c.close(); s.db.close()
    def forecasts(s, c):
        """This morning's forecasts as tables. Without them the tables are there and empty."""
        p = s.home / '6_analysis' / 'today.json'; j = json.loads(p.read_text(encoding='utf-8')) if p.exists() else {}; s.forecast_until = str(j.get('data_until', ''))[:10]; name = dict(M.PRODUCT)
        put = lambda *a: s.put(c, *a); r = lambda v, n=1: None if v is None else round(v, n)
        put('forecast_machines', ['equipment_id', 'equipment_name', 'risk_7_days_pct', 'usual_risk_pct', 'risk_3_days_pct', 'vibration_mm_s', 'vibration_when_good_mm_s', 'days_since_service'], [(x['machine'], x['name'], r(x['risk_7d']), r(x['usual_7d']), r(x['risk_3d']), r(x['vibration'], 2), r(x['best_level'], 2), r(x['days_since_service'], 0)) for x in j.get('machines', [])])
        put('forecast_stock', ['material_id', 'material_name', 'unit', 'usable_stock', 'in_test', 'on_order', 'use_per_day', 'days_left', 'risk_of_running_out_pct', 'likely_day', 'order_now', 'advice', 'supplier_id', 'lead_days'], [(x['material'], x['name'], x['unit'], r(x['usable']), r(x['in_test']), r(x['on_order']), r(x['use_per_day']), r(x['days_left']), r(x['risk_pct']), x['likely_day'], r(x['order_now']), x['action'], x['supplier'], x['lead_days']) for x in j.get('stock', [])])
        put('forecast_batches', ['batch_id', 'product_id', 'product_name', 'supplier_id', 'particle_size_d90', 'chance_to_fail_pct', 'expected_dissolution_pct', 'lowest_likely_dissolution_pct'], [(x['batch'], x['product'], name.get(x['product']), x['supplier'], r(x['d90']), r(x['fail_pct']), r(x['dissolution']), r(x['dissolution_low'])) for x in j.get('lab', [])])
        put('forecast_other', ['forecast', 'item', 'product_id', 'for_time', 'expected', 'low', 'high', 'unit', 'may_be_used'], [(x['plain'], x['item'], x['product'], x['for_time'], r(x['prediction'], 2), r(x['low'], 2), r(x['high'], 2), x['unit'], 'yes' if x['verdict'] == 'USE' else 'no') for x in j.get('forecasts', [])])
        put('forecast_alarms', ['kind', 'item', 'action', 'risk_pct', 'usual_risk_pct', 'cost_to_act_inr', 'expected_saving_inr'], [(x['kind'], x['item'], x['action'], r(x['risk_pct']), r(x['usual_pct']), r(x['cost_inr'], 0), r(x['worth_inr'], 0)) for x in j.get('alarms', [])])
        put('forecast_batch_advice', ['product_id', 'product_name', 'advice', 'is_a_change', 'risk_as_usual_pct', 'risk_with_advice_pct', 'batches'], [(x['product'], name.get(x['product']), x['advice'], int(x['change']), r(x['usual_risk_pct']), r(x['risk_pct']), x.get('batches')) for x in j.get('advice', [])])
        put('forecast_changes', ['item', 'item_name', 'measurement', 'since', 'first_seen', 'change', 'side'], [(x['item'], x['item_name'], x['name'], str(x['since'])[:10], str(x['first_seen'])[:10], r(x['change'], 3), 'worse' if x['worse'] else 'better' if x['worse'] is False else 'different') for x in j.get('changes', [])])
        put('forecast_unknown', ['forecast', 'item', 'reason'], [(x['plain'], x['item'], f"{x['input'].replace('_', ' ')}: {x['reason']}") for x in j.get('unsure', [])])
        p = s.home / '6_analysis' / 'results.json'; test = {x['plain']: x for x in (json.loads(p.read_text(encoding='utf-8')).get('scores', []) if p.exists() else [])}
        put('forecast_reliability', ['forecast', 'may_be_used', 'test_gain_pct', 'quarters_won', 'last_60_days_gain_pct', 'times_checked', 'state'], [(x['plain'], 'yes' if x['verdict'] == 'USE' else 'no', r(test.get(x['plain'], {}).get('gain')), test.get(x['plain'], {}).get('quarters_won'), r(x.get('gain_60d')), x.get('checked'), x.get('state')) for x in j.get('monitor', [])])
    def plan_year(s, c):
        """The newest Annual Operating Plan: the year at a glance and every month. Without one the tables are there and empty."""
        p = sorted((s.home / '7_mis').glob('aop_2*.json')); j = json.loads(p[-1].read_text(encoding='utf-8')) if p else {}; r = lambda v: None if v is None else round(v, 4)
        s.put(c, 'annual_plan', ['financial_year', 'status', 'approved_by', 'base_until', 'figure', 'two_years_back', 'this_year_outlook', 'plan', 'q1', 'q2', 'q3', 'q4'], [(j['year'], j['status'], j['approved_by'], j['base_until'], k, *(r(x[q]) for q in ('actual_before', 'outlook', 'plan', 'q1', 'q2', 'q3', 'q4'))) for k, x in j.get('figures', {}).items()])
        s.put(c, 'annual_plan_months', ['month', 'figure', 'plan'], [(m, k, r(v)) for m, x in j.get('months', {}).items() for k, v in x['lines'].items()])
    def put(s, c, t, cols, rows): c.execute(f'CREATE TABLE {t}({", ".join(cols)})'); c.executemany(f'INSERT INTO {t} VALUES({",".join("?" * len(cols))})', rows)
    def analysis(s, c):
        """What the weekly analysis found: causes, rejected batches, what to change, room to the lab limits. Without it the tables are there and empty."""
        p = s.home / '6_analysis' / 'results.json'; j = json.loads(p.read_text(encoding='utf-8')) if p.exists() else {}; s.analysis_until = str(j.get('data_until', ''))[:10]; r = lambda v, n=1: None if v is None else round(v, n); g = lambda x, *k: x.get(k[0]) if len(k) == 1 else (x.get(k[0]) or {}).get(k[1])
        s.put(c, 'analysis_causes', ['topic', 'question', 'answer', 'effect', 'low', 'high', 'unit', 'checks_passed', 'checks', 'not_passed', 'method'], [(x['name'], x['question'], x['answer'], r(g(x, 'main', 'effect'), 3), r(g(x, 'main', 'low'), 3), r(g(x, 'main', 'high'), 3), g(x, 'main', 'unit'), sum(bool(k['passed']) for k in x['checks']), len(x['checks']), '; '.join(f'{k["check"]} ({k["detail"]})' for k in x['checks'] if not k['passed']), x.get('design')) for x in j.get('causal', [])])
        s.put(c, 'analysis_failed_batches', ['batch_id', 'product_id', 'made_on', 'reason', 'result', 'limit_value', 'usual_result', 'supplier_id', 'material_lot_id', 'main_cause', 'explained_pct'], [(x['batch'], x['product'], x['date'], x['reason'], x['value'], x['limit'], r(x['usual'], 2), x['supplier'], x['lot'], x['main_cause'], r(x['explained_pct'], 0)) for x in j.get('failed', [])])
        s.put(c, 'analysis_actions', ['action', 'detail', 'worth_low_inr_a_year', 'worth_high_inr_a_year', 'owner', 'first_step'], [(x['action'], x['detail'], r(x['low'], 0), r(x['high'], 0), x['owner'], x['needs']) for x in j.get('actions', [])])
        first = {(x['test'], x['product']): x['ppk'] for x in j.get('capability', []) if x['when'] == 'first year'}; s.put(c, 'analysis_lab_limits', ['test', 'product_id', 'ppk_last_90_days', 'low', 'high', 'ppk_first_year', 'results'], [(x['test'], x['product'], r(x['ppk'], 2), r(x['low'], 2), r(x['high'], 2), r(first.get((x['test'], x['product'])), 2), x['n']) for x in j.get('capability', []) if x['when'] == 'last 90 days'])
    def no_people(s, c):
        """Reads every text in the copy once more. One employee number stops the copy."""
        for t, in c.execute("SELECT name FROM main.sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite%'").fetchall():
            for r in c.execute(f'PRAGMA table_info("{t}")').fetchall():
                q = c.execute(f'SELECT "{r[1]}" FROM "{t}" WHERE typeof("{r[1]}")=\'text\' AND ("{r[1]}" LIKE \'%EMP-%\' OR "{r[1]}" LIKE \'%USR-%\') LIMIT 50').fetchall()
                if any(PERSON.search(v) for v, in q): raise RuntimeError(f'an employee number is left in {t}.{r[1]}')

    # ------------------------------------------------------------ run
    def run(s, test=True):
        t0 = time.time(); s.out.mkdir(exist_ok=True); new = s.out / 'building_plant.db'; s.build(new); words = 'not tested'
        if test:
            import ask_test
            good, all_, wrong = ask_test.check(s.home, new, now=s.now()); words = f'{good} of {all_} questions right'
            if wrong: raise RuntimeError(f'{words}. Wrong: ' + '; '.join(wrong[:3]))
        apart = s.power_bi(); os.replace(new, s.out / 'plant.db'); s.note('OK' if not apart else 'CHECK FAILED', f'data to {s.asof}, {words}' + (f', {apart}' if apart else ''), questions=words, data_to=s.asof.isoformat())
        return f'data to {s.asof:%d %b %Y}, {words}{", " + apart if apart else ""}, {(s.out / "plant.db").stat().st_size / 1e6:.0f} MB, {time.time() - t0:.1f} s'
    def power_bi(s):
        """The same figures in Power BI, worked out from its own formulas. Two tools with different numbers would be the end of trust."""
        if not (s.home / '10_powerbi' / 'data' / 'Sales.csv').exists(): return ''
        import powerbi_check
        until = json.loads((s.home / '10_powerbi' / 'powerbi_status.json').read_text(encoding='utf-8')).get('message', '') if (s.home / '10_powerbi' / 'powerbi_status.json').exists() else ''
        if s.asof.isoformat() not in until: return ''                         # its files are of another day; powerbi.py reports that itself
        bad, n = powerbi_check.compare(s.home); return f'{len(bad)} of {n} figures differ from Power BI: ' + ', '.join(sorted({b[1] for b in bad})[:4]) if bad else ''
    def note(s, result, message='', **k): s.out.mkdir(exist_ok=True); (s.out / 'ask_status.json').write_text(json.dumps(dict(at=f'{s.now():%Y-%m-%d %H:%M:%S}', result=result, message=message, **k), indent=1), encoding='utf-8')
def main(a=None):
    p = argparse.ArgumentParser(); p.add_argument('--home', default=str(M.HOME)); p.add_argument('--now'); q = p.add_subparsers(dest='cmd', required=True); r = q.add_parser('run'); r.add_argument('--no-test', action='store_true'); q.add_parser('status'); a = p.parse_args(a); s = Copy(a.home, dt.datetime.fromisoformat(a.now) if a.now else None)
    if a.cmd == 'status': f = s.out / 'ask_status.json'; print('Assistant:', f.read_text(encoding='utf-8') if f.exists() else 'not made yet'); return 0
    try: print('Assistant:', s.run(not a.no_test)); return 0
    except Exception as e: s.note('FAILED', f'{type(e).__name__}: {e}'[:300]); print(f'ASSISTANT FAILED ({type(e).__name__}: {e}). The old copy stays', file=sys.stderr); return 1
if __name__ == '__main__': sys.exit(main())
