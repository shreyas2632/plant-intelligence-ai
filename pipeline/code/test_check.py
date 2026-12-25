#!/usr/bin/env python3
"""Tests for stage 3. Each test breaks one thing in a good day and checks that it is found, and that nothing else is reported.
Run: python3 code/test_check.py"""
import csv, datetime as dt, io, json, os, shutil, sqlite3, sys, tempfile, unittest
from pathlib import Path
HERE = Path(__file__).resolve().parent; sys.path.insert(0, str(HERE)); sys.dont_write_bytecode = True
import intake as I, deliver_day as D, check as C
DATA = sys.argv.pop(1) if len(sys.argv) > 1 and not sys.argv[1].startswith('-') else str(HERE.parent / 'dataset' if (HERE.parent / 'dataset').exists() else HERE.parent.parent / 'Pharma Plant Dataset v2')
D1, D2 = dt.date(2026, 12, 8), dt.date(2026, 12, 9); BASE = None; SRC = None
def at(d, h): return dt.datetime.fromisoformat(f'{d + dt.timedelta(days=1)}T{h}')
class Base(unittest.TestCase):
    maxDiff = None
    @classmethod
    def setUpClass(k):
        global BASE, SRC
        if BASE: return
        BASE = Path(tempfile.mkdtemp()) / 'base'; (BASE / 'settings').mkdir(parents=True); [shutil.copy(HERE.parent / 'settings' / n, BASE / 'settings') for n in ('sources.json', 'checks.json', 'known_problems.json')]; SRC = D.Source(DATA, BASE); c = C.Checker(BASE); c.learn(DATA, D1); c.db.close(); c.i.db.close(); k.play(BASE, D1); k.clean = k.seen(BASE); Base.clean = k.clean
        SRC.home = BASE; SRC.deliver(D2); x = Path(tempfile.mkdtemp()) / 'x'; shutil.copytree(BASE, x); k.run_(x, D2); Base.clean2 = k.seen(x); shutil.rmtree(x)
    @classmethod
    def play(k, home, day): SRC.home = home; SRC.deliver(day); return k.run_(home, day)
    @staticmethod
    def run_(home, day, h='09:10'):
        i = I.Intake(home, at(day, h)); i.run(post=False); i.db.close(); c = C.Checker(home, at(day, h)); r = c.run(); c.db.close(); c.i.db.close(); return r
    @staticmethod
    def seen(home):
        c = sqlite3.connect(home / '3_checked' / 'checked.db'); x = {tuple(r) for r in c.execute("SELECT table_name,row_key,check_name,column_name,effect FROM _problems WHERE status='OPEN' AND effect<>'WAITING'")}; c.close(); return x
    def setUp(s): s.dir = Path(tempfile.mkdtemp()) / 'x'; shutil.copytree(BASE, s.dir)
    def tearDown(s): shutil.rmtree(s.dir.parent, ignore_errors=True)
    def path(s, n): return next((s.dir / '0_landing').rglob(n))
    def change(s, m, a, b, f):
        def ch(R):
            for r in R:
                if r['equipment_id'] == m and a <= r['reading_at'][11:16] < b: f(r)
        s.edit(SC, ch)
    def edit(s, file, change, sheet=None, raw=False):
        """change(rows) gets a list of dicts and may change it. The row total in the export is kept right."""
        p = s.path(file); t = p.stat().st_mtime
        if p.suffix == '.csv':
            R = list(csv.DictReader(io.StringIO(p.read_text()))); hd = list(R[0]); R = change(R) or R; o = io.StringIO(); w = csv.DictWriter(o, hd, lineterminator='\n'); w.writeheader(); w.writerows(R); p.write_text(o.getvalue())
        else:
            import openpyxl
            wb = openpyxl.load_workbook(p); ws = wb[sheet]; v = list(ws.iter_rows(values_only=True)); hd = v[0]; R = [dict(zip(hd, r)) for r in v[1:]]; R = change(R) or R; ws.delete_rows(2, ws.max_row); [ws.append([r[c] for c in hd]) for r in R]
            for r in wb['export_info'].iter_rows():
                if r[0].value == f'rows_{sheet}': r[1].value = len(R)
            wb.save(p)
        os.utime(p, (t, t))
    def new(s): s.res = s.run_(s.dir, D2); return s.seen(s.dir) - s.clean2
    def one(s, file, sheet, col, value, check, where=lambda r: True, effect='ROW HELD', only=True, column=None):
        hit = {}
        def ch(R):
            r = next(r for r in R if where(r)); hit.update(r); r[col] = value(r) if callable(value) else value
        s.edit(file, ch, sheet); n = s.new(); got = {(x[2], x[3], x[4]) for x in n}; s.assertIn((check, column if column is not None else col, effect), got, n)
        if only: s.assertEqual(len(n), 1, n)
        return hit, n
    def q(s, sql, *a):
        c = sqlite3.connect(s.dir / '3_checked' / 'checked.db'); x = c.execute(sql, a).fetchall(); c.close(); return x
PRO, MAT, PUR, MNT, LAB = 'PH01_sap_production_2026-12-09.xlsx', 'PH01_sap_materials.xlsx', 'PH01_sap_purchasing_sales.xlsx', 'PH01_sap_maintenance.xlsx', 'PH01_quality_lab_2026-12-09.xlsx'; SC, RM, UT, HR = 'PH01_scada_equipment.csv', 'PH01_scada_rooms.csv', 'PH01_utilities.csv', 'PH01_hr_attendance_2026-12-09.csv'
done = lambda r: r['step_status'] == 'COMPLETED' and r['started_at'][:10] == '2026-12-09'
class Cells(Base):
    def test_blank(s): s.one(PRO, 'batch_steps', 'operator_id', None, 'BLANK', done)
    def test_blank_when_finished(s): s.one(PRO, 'batch_steps', 'output_qty', None, 'MISSING WHEN FINISHED', done)
    def test_word_instead_of_number(s): s.one(MAT, 'material_consumption', 'quantity', 'abc', 'BAD NUMBER', only=False)
    def test_two_meanings_number(s): s.one(MAT, 'material_consumption', 'unit_price_inr', '1,234', 'BAD NUMBER')
    def test_null_word(s): s.one(PRO, 'batch_steps', 'verified_by', 'NULL', 'NOT A VALUE', done)
    def test_excel_error(s): s.one(MNT, 'spare_parts_usage', 'unit_cost_inr', '#REF!', 'NOT A VALUE')
    def test_new_code(s): s.one(HR, None, 'attendance_status', 'WFH', 'NOT ALLOWED')
    def test_wrong_id_form(s): s.one(PRO, 'batch_steps', 'operator_id', 'EMP5', 'BAD CODE', done)
    def test_impossible_date(s): s.one(LAB, 'qc_results', 'tested_at', '2026-02-31 10:00:00', 'BAD DATE')
    def test_day_month_unclear(s): s.one(LAB, 'qc_results', 'tested_at', '05/06/2026 10:00', 'BAD DATE')
    def test_future(s): s.one(LAB, 'qc_results', 'tested_at', '2027-01-05 10:00:00', 'FUTURE DATE')
    def test_negative(s): s.one(UT, None, 'consumption', lambda r: '-' + r['consumption'], 'OUTSIDE LIMIT', lambda r: r['utility_type'] == 'STEAM')
    def test_excel_made_a_date(s): s.one(MNT, 'spare_parts_usage', 'quantity', dt.datetime(2026, 1, 2), 'BAD NUMBER')
class Formats(Base):
    def fixed(s, file, sheet, col, make, where=lambda r: True):
        def ch(R): r = next(r for r in R if where(r)); s.key = r; s.good = r[col]; r[col] = make(r[col])
        s.edit(file, ch, sheet); s.assertEqual(s.new(), set()); return s.q('SELECT before,after,rule FROM _fixes')
    def test_spaces_and_case(s): f = s.fixed(PRO, 'batch_steps', 'operator_id', lambda v: ' ' + v.lower() + '\u00a0', done); s.assertEqual(len(f), 2); s.assertEqual(s.q('SELECT operator_id FROM batch_steps WHERE batch_step_id=?', s.key['batch_step_id'])[0][0], s.good)
    def test_decimal_comma(s): s.assertEqual(len(s.fixed(LAB, 'qc_results', 'result_value', lambda v: f'{v:.1f}'.replace('.', ','), lambda r: round(r['result_value'], 1) == r['result_value'])), 1)
    def test_thousands(s): s.assertEqual(len(s.fixed(PUR, 'purchase_orders', 'order_value_inr', lambda v: f'{v:,.2f}')), 1)
    def test_indian_thousands(s): s.assertEqual(C.as_number('12,34,567.50')[0], 1234567.5)
    def test_date_styles(s): s.assertEqual(len(s.fixed(MAT, 'material_lots', 'expiry_date', lambda v: '28/02/2029')), 1)
    def test_text_number_ok(s): s.fixed(PUR, 'dispatches', 'cartons', str)
    def test_fix_is_logged(s): s.assertEqual(s.fixed(PUR, 'dispatches', 'cartons', lambda v: f' {v}')[0][2], 'extra spaces removed')
class Rows(Base):
    def test_same_row_twice(s): s.edit(PUR, lambda R: R + [dict(R[0])], 'dispatches'); n = s.new(); s.assertEqual([(x[2], x[4]) for x in n], [('SAME ROW TWICE', 'COPY DROPPED')])
    def test_same_id_other_data(s): s.edit(PUR, lambda R: R + [{**R[0], 'customer_id': 'CUS-08' if R[0]['customer_id'] != 'CUS-08' else 'CUS-01'}], 'dispatches'); n = s.new(); s.assertEqual([(x[2], x[4]) for x in n], [('SAME ID, DIFFERENT DATA', 'ROW HELD')])
    def test_end_before_start(s): s.one(PRO, 'batch_steps', 'finished_at', '2026-12-08 00:01:00', 'ENDS BEFORE IT STARTS', done, only=False)
    def test_packs(s): s.one(PRO, 'packaging_operations', 'cartons', lambda r: r['cartons'] + 1, 'PACKS DO NOT ADD UP', lambda r: r['finished_at'] and r['finished_at'][:10] == '2026-12-09')
    def test_wrong_pass_mark(s): s.one(LAB, 'qc_results', 'test_result', 'FAIL', 'PASS MARK IS WRONG', lambda r: r['test_result'] == 'PASS' and r['tested_at'][:10] == '2026-12-09')
    def test_cost(s): s.one(MAT, 'material_consumption', 'cost_inr', lambda r: r['cost_inr'] * 10, 'COST IS WRONG', lambda r: r['issued_at'][:10] == '2026-12-09')
    def test_wrong_sign(s): s.one(MAT, 'inventory_movements', 'quantity', lambda r: -r['quantity'], 'WRONG SIGN', lambda r: r['movement_type'][:3] == '601' and r['posted_at'][:10] == '2026-12-09')
    def test_unknown_material(s): s.one(MAT, 'material_consumption', 'material_lot_id', 'RM-1001-L999', 'LINK NOT FOUND', lambda r: r['issued_at'][:10] == '2026-12-09', only=False)
    def test_unknown_person(s): s.one(HR, None, 'employee_id', 'EMP-999', 'LINK NOT FOUND', only=False)
    def test_same_person_checks(s): s.one(PRO, 'batch_steps', 'verified_by', lambda r: r['operator_id'], 'CHECKED BY THE SAME PERSON', done, 'FLAGGED')
    def test_wrong_machine(s): s.one(PRO, 'batch_steps', 'equipment_id', 'COA-01', 'WRONG MACHINE FOR THE STEP', lambda r: done(r) and r['process_stage'] == 'BLENDING')
    def test_sent_before_release(s): 
        bad = next(b for b, r in s.stat() if r not in ('RELEASED',)); s.one(PUR, 'dispatches', 'batch_id', bad, 'SENT BEFORE RELEASE', lambda r: r['dispatch_date'][:10] == '2026-12-09', only=False)
    def stat(s): return s.q('SELECT batch_id, batch_status FROM batches')
    def test_too_much_sent(s): s.one(PUR, 'dispatches', 'cartons', 99999, 'MORE SENT THAN PACKED', lambda r: r['dispatch_date'][:10] == '2026-12-09', only=False) if False else s.over()
    def over(s):
        def ch(R): r = next(r for r in R if r['dispatch_date'][:10] == '2026-12-09'); r['cartons'] = 9900; r['tablets'] = 990000; r['revenue_inr'] = round(9900 * r['price_inr_per_carton'], 2)
        s.edit(PUR, ch, 'dispatches'); s.assertIn('MORE SENT THAN PACKED', {x[2] for x in s.new()})
    def test_changed_after_closing(s): h, n = s.one(PRO, 'process_parameters', 'measured_value', lambda r: r['measured_value'] + .001 if r['measured_value'] + .001 <= r['upper_limit'] else r['measured_value'] - .001, 'CHANGED AFTER CLOSING', lambda r: s.q('SELECT 1 FROM process_parameters WHERE parameter_id=?', r['parameter_id']))
    def test_unusual_price_passes_with_mark(s):
        def ch(R): r = next(r for r in R if not s.q('SELECT 1 FROM material_consumption WHERE consumption_id=?', r['consumption_id'])); r['unit_price_inr'] *= 4; r['cost_inr'] = round(r['quantity'] * r['unit_price_inr'], 2); s.k = r['consumption_id']
        s.edit(MAT, ch, 'material_consumption'); n = s.new(); s.assertEqual({(x[2], x[4]) for x in n}, {('UNUSUAL VALUE', 'FLAGGED')}); s.assertEqual(len(s.q('SELECT 1 FROM material_consumption WHERE consumption_id=?', s.k)), 1)
class Sensors(Base):
    def test_spike(s): s.change('RMG-01', '10:00', '10:15', lambda r: r.update(vibration_mm_s='44.1')); n = s.new(); s.assertEqual([(x[2], x[3]) for x in n], [('SPIKE', 'vibration_mm_s')]); s.assertEqual(s.q("SELECT vibration_mm_s, temperature_c IS NOT NULL, _flags FROM sensor_readings_15min WHERE equipment_id='RMG-01' AND reading_at='2026-12-09 10:00:00'")[0], (None, 1, '["vibration_mm_s"]'))
    def test_real_rise_is_kept(s): s.change('TCP-01', '08:00', '12:00', lambda r: r.update(vibration_mm_s='9.' + r['reading_at'][14:16])); n = s.new(); s.assertEqual({(x[2], x[4]) for x in n}, {('REAL CHANGE?', 'FLAGGED')}); s.assertEqual(s.q("SELECT COUNT(vibration_mm_s) FROM sensor_readings_15min WHERE equipment_id='TCP-01' AND reading_at LIKE '2026-12-09%'")[0][0], 96)
    def test_frozen(s): s.change('AHU-02', '08:00', '12:00', lambda r: r.update(temperature_c='40.1')); s.assertEqual([(x[2], x[3]) for x in s.new()], [('FROZEN SENSOR', 'temperature_c')])
    def test_frozen_over_midnight(s):
        last = s.q("SELECT temperature_c FROM sensor_readings_15min WHERE equipment_id='AHU-02' AND reading_at='2026-12-08 23:45:00'")[0][0]; p = next((s.dir / '1_raw').rglob('scada_equipment__2026-12-08*')); os.chmod(p, 0o644); L = p.read_text().split('\n'); i = L[0].split(',').index('temperature_c')
        for n, l in enumerate(L):
            z = l.split(',')
            if 'AHU-02' in l and '2026-12-08 22:' in l or 'AHU-02' in l and '2026-12-08 23:' in l: z[i] = '41.0'; L[n] = ','.join(z)
        p.write_text('\n'.join(L)); s.change('AHU-02', '00:00', '00:45', lambda r: r.update(temperature_c='41.0')); s.assertIn('FROZEN SENSOR', {x[2] for x in s.new()})
    def test_one_sensor_blank(s): s.change('BLD-01', '02:00', '05:00', lambda r: r.update(motor_current_a='')); s.assertEqual([(x[2], x[3]) for x in s.new()], [('NO VALUE', 'motor_current_a')])
    def test_one_machine_silent(s): s.edit(SC, lambda R: [r for r in R if not (r['equipment_id'] == 'CHL-01' and '02:00' <= r['reading_at'][11:16] < '04:00')]); s.assertEqual([x[2] for x in s.new()], ['NO READINGS, ONE MACHINE'])
    def test_all_machines_silent(s): s.edit(SC, lambda R: [r for r in R if not '02:00' <= r['reading_at'][11:16] < '04:00']); n = s.new(); s.assertEqual([x[2] for x in n], ['NO READINGS, ALL MACHINES']); s.assertIn('network', s.q("SELECT cause FROM _problems WHERE check_name='NO READINGS, ALL MACHINES'")[0][0])
    def test_fahrenheit(s): s.edit(SC, lambda R: [r.update(temperature_c=f"{float(r['temperature_c']) * 1.8 + 32:.2f}") for r in R if r['temperature_c']] and None); n = s.new(); s.assertEqual([(x[2], x[3]) for x in n if x[2] == 'UNIT CHANGED'], [('UNIT CHANGED', 'temperature_c')]); s.assertLess(len(n), 3)
    def test_scaling_1000(s): s.edit(SC, lambda R: [r.update(power_kw=f"{float(r['power_kw']) * 1000:.0f}") for r in R] and None); n = s.new(); s.assertEqual([(x[2], x[3]) for x in n], [('UNIT CHANGED', 'power_kw')])
    def test_two_values_one_time(s): s.edit(SC, lambda R: R + [{**R[500], 'reading_id': '9999999', 'power_kw': '77'}]); s.assertEqual([x[2] for x in s.new()], ['TWO VALUES FOR ONE TIME'])
    def test_off_the_grid(s): s.change('BLD-01', '02:00', '02:15', lambda r: r.update(reading_at='2026-12-09 02:07:00')); s.assertEqual({x[2] for x in s.new()}, {'TIME OFF THE GRID', 'NO READINGS, ONE MACHINE'})
    def test_room_alarm_mark(s): s.edit(RM, lambda R: [r.update(is_excursion='1' if r['is_excursion'] == '0' else '0') for r in R if r['room_id'] == 'R-QCLB'][:0] or None); s.assertEqual({x[2] for x in s.new()}, {'ALARM MARK IS WRONG'})
class Between(Base):
    def test_stock_against_batch(s): s.edit(MAT, lambda R: [r for r in R if r is not next(q for q in R if q['movement_type'][:3] == '261' and q['posted_at'][:10] == '2026-12-09')], 'inventory_movements'); s.assertEqual([x[2] for x in s.new()], ['STOCK AND BATCH DISAGREE'])
    def test_person_absent(s):
        k = s.q("SELECT operator_id FROM batch_step_operators WHERE work_date='2026-12-08 00:00:00' OR work_date='2026-12-08'"); import openpyxl; w = openpyxl.load_workbook(s.path(PRO))['batch_step_operators']; v = list(w.iter_rows(values_only=True)); h = v[0]; who = next(r[h.index('operator_id')] for r in v[1:] if r[h.index('work_date')] == '2026-12-09')
        s.edit(HR, lambda R: [r.update(attendance_status='ABSENT', regular_hours='0', overtime_hours='0') for r in R if r['employee_id'] == who] and None); s.assertEqual({x[2] for x in s.new()}, {'PERSON WAS NOT AT WORK'})
    def test_sap_against_scada(s):
        import openpyxl; w = openpyxl.load_workbook(s.path(PRO))['batch_steps']; v = [dict(zip([c.value for c in w[1]], r)) for r in w.iter_rows(min_row=2, values_only=True)]; r = next(r for r in v if done(r) and r['finished_at'][:10] == '2026-12-09' and r['process_stage'] != 'DISPENSING' and r['run_hours'] >= 2); s.change(r['equipment_id'], '00:00', '24:00', lambda q: q.update(running_minutes='0')); s.assertEqual({x[2] for x in s.new()}, {'SAP AND SCADA DISAGREE'})
    def test_packaging_record_missing(s): s.edit(PRO, lambda R: [r for r in R if r is not next(q for q in R if q['finished_at'] and q['started_at'][:10] == '2026-12-09')], 'packaging_operations'); s.assertEqual([x[2] for x in s.new()], ['RELATED RECORD MISSING'])
    def test_meter_missing(s): s.edit(UT, lambda R: [r for r in R if r['utility_type'] != 'STEAM']) if False else s.edit(UT, lambda R: [{**r, 'utility_type': 'RAW WATER', 'utility_id': 'UTL-999999'} if r['utility_type'] == 'STEAM' else r for r in R]); s.assertIn('EXPECTED ROW MISSING', {x[2] for x in s.new()})
class Links(Base):
    def test_no_row_points_at_nothing(s):
        s.one(PRO, 'batch_steps', 'operator_id', None, 'BLANK', done); k = s.q("SELECT row_key FROM _problems WHERE check_name='BLANK'")[0][0]; s.assertGreater(s.res['waiting'], 0)
        for t in ('batch_step_operators', 'process_parameters'): s.assertEqual(s.q(f'SELECT COUNT(*) FROM {t} WHERE batch_step_id=?', k)[0][0], 0)
    def broken_links(s):
        c = json.loads((s.dir / 'settings' / 'checks.json').read_text())['tables']; bad = []
        for t, d in c.items():
            for col, k in d['columns'].items():
                if k.get('link'):
                    n = s.q(f"SELECT COUNT(*) FROM {t} WHERE {col} IS NOT NULL AND {col} NOT IN (SELECT {c[k['link']]['key']} FROM {k['link']}) AND {col} NOT IN (SELECT row_key FROM _history WHERE table_name=?)", k['link'])[0][0]
                    if n: bad.append((t, col, n))
        return bad
    def test_every_link_holds_in_good_data(s): s.new(); s.assertEqual(s.broken_links(), [])
    def test_row_held_by_a_rule_also_stops_followers(s): s.one(PRO, 'batch_steps', 'finished_at', '2026-12-08 00:01:00', 'ENDS BEFORE IT STARTS', done, only=False); s.assertEqual(s.broken_links(), [])
class Flow(Base):
    def test_whole_column_broken_stops_table(s): s.edit(PUR, lambda R: [r.update(customer_id=r['customer_id'].replace('CUS-', 'C')) for r in R] and None, 'dispatches'); s.new(); s.assertEqual(s.res['result'], 'STOPPED'); s.assertIn('export itself changed', s.q("SELECT cause FROM _problems WHERE check_name='BAD CODE'")[0][0])
    def test_stopped_table_reaches_the_alarm(s): s.edit(PUR, lambda R: [r.update(customer_id=r['customer_id'].replace('CUS-', 'C')) for r in R] and None, 'dispatches'); s.new(); k = I.Intake(s.dir, at(D2, '09:20')); r = k.run(post=False); s.assertEqual([(p['source'], p['state']) for p in r['problems']], [('sap_purchasing_sales', 'CHECK FAILED'), ('held_rows', 'WAITING FOR YOU')])
    def test_next_file_solves_it(s): s.one(PRO, 'batch_steps', 'operator_id', None, 'BLANK', done); r = s.play(s.dir, dt.date(2026, 12, 10)); s.assertEqual(s.q("SELECT status FROM _problems WHERE check_name='BLANK'"), [('SOLVED BY SOURCE',)])
    def test_second_run_does_nothing(s): s.new(); a = s.q('SELECT COUNT(*) FROM _problems'); r = s.run_(s.dir, D2, '09:40'); s.assertEqual((r['files'], s.q('SELECT COUNT(*) FROM _problems')), (0, a))
    def test_older_file_cannot_overwrite(s):
        s.new(); s.play(s.dir, dt.date(2026, 12, 11)); a = s.q("SELECT COUNT(*), SUM(_data_day='2026-12-11') FROM batch_steps"); s.play(s.dir, dt.date(2026, 12, 11)); SRC.home = s.dir; SRC.deliver(dt.date(2026, 12, 10), only=['sap_production']); s.run_(s.dir, dt.date(2026, 12, 11), '11:00'); s.assertEqual(s.q("SELECT COUNT(*), SUM(_data_day='2026-12-11') FROM batch_steps"), a)
    def test_raw_files_not_touched(s): s.new(); k = I.Intake(s.dir, at(D2, '10:00')); s.assertEqual(k.verify()[1], [])
    def test_new_kind_is_marked_new(s): p = s.dir / 'settings' / 'known_problems.json'; k = json.loads(p.read_text()); k['problems'] = [x for x in k['problems'] if 'BLANK' not in x['match']['check']]; p.write_text(json.dumps(k)); s.one(PRO, 'batch_steps', 'operator_id', None, 'BLANK', done); s.assertEqual(s.res['new_problem_types'], 1)
    def test_unreadable_raw_file(s): i = I.Intake(s.dir, at(D2, '09:10')); i.run(post=False); i.db.close(); p = next((s.dir / '1_raw').rglob('sap_materials__2026-12-09*')); os.chmod(p, 0o644); p.write_bytes(b'x'); c = C.Checker(s.dir, at(D2, '09:12')); r = c.run(); s.assertEqual((r['result'], len(r['failed']), r['files']), ('FAILED', 1, 8))
    def test_rule_cannot_run_code(s):
        for bad in ("__import__('os')", 'a.b', '(lambda: 1)()', "open('x')"):
            with s.assertRaises(SystemExit): C.compile_rule(bad, {'a': {}})
class Clean(Base):
    def test_good_day_has_no_false_alarm(s): s.assertEqual({x for x in s.clean2 - s.clean if x[4] != 'COPY DROPPED'}, set())
if __name__ == '__main__': unittest.main(verbosity=1)
