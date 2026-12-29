#!/usr/bin/env python3
"""Tests for stage 4 (fixes and decisions) and stage 5 (master database). Run: python3 code/test_fix_load.py"""
import sys
import test_check as T
from test_check import *
import decide as Z, load as L, openpyxl
MASTER = None
class Base2(T.Base):
    @classmethod
    def setUpClass(k):
        global MASTER
        super().setUpClass()
        if MASTER: return
        shutil.copy(HERE.parent / 'settings' / 'saved_fixes.json', T.BASE / 'settings'); k.history = L.Loader(T.BASE).build(T.DATA, D1); Base2.history = k.history; L.Loader(T.BASE, at(D1, '09:20')).run(); MASTER = True
    def setUp(s):                                                                                       # the big master file is shared until a test needs its own
        s.dir = Path(tempfile.mkdtemp()) / 'x'; shutil.copytree(T.BASE, s.dir, ignore=shutil.ignore_patterns('master.db', 'master_copy_*'))
    def with_master(s): shutil.copy(T.BASE / '5_master' / 'master.db', s.dir / '5_master' / 'master.db')
    def rule(s, **k): p = s.dir / 'settings' / 'saved_fixes.json'; d = json.loads(p.read_text()); d['fixes'].append({**dict(id=f"F-{len(d['fixes']) + 1:03d}", status='ACTIVE', approved_by='Test person', approved_on='2026-12-09', reason='Test rule'), **k}); p.write_text(json.dumps(d))
    def status(s, check): return [r[0] for r in s.q('SELECT status FROM _problems WHERE check_name=? AND last_day=?', check, '2026-12-09')]
    def desk(s, h='09:30', d=D2): return Z.Desk(s.dir, at(d, h))
    def again(s, h='09:40', d=D2): return s.run_(s.dir, d, h)
    def load(s, h='09:50', d=D2): return L.Loader(s.dir, at(d, h)).run()
    def m(s, sql, *a): c = sqlite3.connect(s.dir / '5_master' / 'master.db'); x = c.execute(sql, a).fetchall(); c.close(); return x
    def bad_customer(s, code='CUST01'):
        def ch(R): r = next(r for r in R if r['dispatch_date'][:10] == '2026-12-09'); s.key, s.true = r['dispatch_line_id'], r['customer_id']; r['customer_id'] = code
        s.edit(PUR, ch, 'dispatches'); s.new()
    def bad_cost(s):
        def ch(R): r = next(r for r in R if r['issued_at'][:10] == '2026-12-09'); s.key, s.true = r['consumption_id'], r['cost_inr']; r['cost_inr'] = round(r['cost_inr'] * 10, 2)
        s.edit(MAT, ch, 'material_consumption'); s.new()
class Rules(Base2):
    def test_saved_rule_repairs_and_is_logged(s):
        s.rule(match=dict(table='dispatches', check='BAD CODE', column='customer_id'), action={'type': 'map_value', 'from': 'CUST01', 'to': 'CUS-01'}); s.bad_customer(); s.assertEqual(s.status('BAD CODE'), ['FIXED BY SAVED RULE']); s.assertEqual(s.q('SELECT customer_id, _flags FROM dispatches WHERE dispatch_line_id=?', s.key), [('CUS-01', '["FIXED: customer_id"]')]); s.assertIn('approved by Test person', s.q('SELECT rule FROM _fixes WHERE row_key=?', s.key)[0][0]); s.assertEqual(s.res['repaired'], 1)
    def test_rule_without_a_name_is_not_used(s): s.rule(match=dict(table='dispatches', check='BAD CODE', column='customer_id'), action={'type': 'map_value', 'from': 'CUST01', 'to': 'CUS-01'}, approved_by=''); s.bad_customer(); s.assertEqual(s.status('BAD CODE'), ['OPEN']); s.assertIn('was not used', (s.dir / 'logs' / 'latest_check_report.md').read_text())
    def test_switched_off_rule_is_not_used(s): s.rule(match=dict(table='dispatches', check='BAD CODE', column='customer_id'), action={'type': 'map_value', 'from': 'CUST01', 'to': 'CUS-01'}, status='PAUSED'); s.bad_customer(); s.assertEqual(s.status('BAD CODE'), ['OPEN'])
    def test_quality_evidence_is_never_fixed(s): s.rule(match=dict(table='qc_results', check='PASS MARK IS WRONG', column='test_result'), action={'type': 'map_value', 'from': 'FAIL', 'to': 'PASS'}); s.one(LAB, 'qc_results', 'test_result', 'FAIL', 'PASS MARK IS WRONG', lambda r: r['test_result'] == 'PASS' and r['tested_at'][:10] == '2026-12-09')
    def test_wrong_fix_is_refused(s): s.rule(match=dict(table='dispatches', check='BAD CODE', column='customer_id'), action={'type': 'map_value', 'from': 'CUST01', 'to': 'CUS-99'}); s.bad_customer(); s.assertEqual(s.status('BAD CODE'), ['OPEN']); s.assertEqual(s.q('SELECT 1 FROM dispatches WHERE dispatch_line_id=?', s.key), [])
    def test_work_out_again(s): s.rule(match=dict(table='material_consumption', check='COST IS WRONG', column='cost_inr'), action={'type': 'calculate'}); s.bad_cost(); s.assertEqual(s.status('COST IS WRONG'), ['FIXED BY SAVED RULE']); s.assertAlmostEqual(s.q('SELECT cost_inr FROM material_consumption WHERE consumption_id=?', s.key)[0][0], s.true, delta=.05)
    def test_unclear_number_with_rule(s):
        s.rule(match=dict(table='purchase_orders', check='BAD NUMBER', column='ordered_qty'), action={'type': 'read_number', 'style': 'comma_is_thousands'})
        def ch(R): r = next(r for r in R if r['ordered_qty'] >= 1000 and r['ordered_qty'] % 1 == 0); s.key, s.true = r['purchase_order_id'], r['ordered_qty']; r['ordered_qty'] = f'{int(s.true):,}'
        s.edit(PUR, ch, 'purchase_orders'); s.new(); s.assertEqual(s.q('SELECT ordered_qty FROM purchase_orders WHERE purchase_order_id=?', s.key), [(s.true,)])
    def test_unit_turned_back(s): s.rule(match=dict(table='sensor_readings_15min', check='UNIT CHANGED', column='power_kw'), action={'type': 'convert_unit', 'times_too_big': 1000}); s.edit(SC, lambda R: [r.update(power_kw=f"{float(r['power_kw']) * 1000:.0f}") for r in R] and None); s.new(); s.assertEqual(s.status('UNIT CHANGED'), ['FIXED BY SAVED RULE']); s.assertLess(s.q("SELECT MAX(power_kw) FROM sensor_readings_15min WHERE _data_day='2026-12-09'")[0][0], 200)
    def test_stopped_table_recovers(s): s.rule(match=dict(table='dispatches', check='BAD CODE', column='customer_id'), action={'type': 'replace_text', 'find': 'C', 'with': 'CUS-'}); s.edit(PUR, lambda R: [r.update(customer_id=r['customer_id'].replace('CUS-', 'C')) for r in R] and None, 'dispatches'); s.new(); s.assertEqual((s.res['result'], s.res['held']), ('OK', 0))
    def test_rule_has_a_daily_limit(s): s.rule(match=dict(table='dispatches', check='BAD CODE', column='customer_id'), action={'type': 'replace_text', 'find': 'C', 'with': 'CUS-'}, most_rows_per_file=2); s.edit(PUR, lambda R: [r.update(customer_id=r['customer_id'].replace('CUS-', 'C')) for r in R] and None, 'dispatches'); s.new(); s.assertEqual(s.status('BAD CODE').count('FIXED BY SAVED RULE'), 2)
class People(Base2):
    def fill(s, **v):
        s.desk().form(); p = s.dir / '4_decisions' / 'problems_to_decide.xlsx'; wb = openpyxl.load_workbook(p); ws = wb['Decide']; hd = [c.value for c in ws[1]]
        for k, x in v.items(): ws.cell(2, hd.index({'decision': 'Your decision', 'value': 'Correct value', 'every': 'Every time? (yes)', 'name': 'Your name', 'reason': 'Reason'}[k]) + 1, x)
        wb.save(p); return s.desk('09:35').apply()
    def test_form_corrects_and_learns(s):
        s.bad_customer(); m, left = s.fill(decision='CORRECT', value='CUS-02', every='yes', name='Shreyas', reason='Old customer code'); s.assertEqual((m, left), ('1 decision(s) used', {})); s.again(); s.assertEqual(s.status('BAD CODE'), ['CORRECTED BY A PERSON']); s.assertEqual(s.q('SELECT customer_id FROM dispatches WHERE dispatch_line_id=?', s.key), [('CUS-02',)])
        f = json.loads((s.dir / 'settings' / 'saved_fixes.json').read_text())['fixes'][-1]; s.assertEqual((f['action'], f['approved_by'], f['status']), ({'type': 'map_value', 'from': 'CUST01', 'to': 'CUS-02'}, 'Shreyas', 'ACTIVE')); s.assertEqual(len(list((s.dir / '4_decisions' / 'used').glob('*.xlsx'))), 1)
        T.SRC.home = s.dir; d3 = dt.date(2026, 12, 10); T.SRC.deliver(d3); s.edit(PUR, lambda R: next(r for r in R if r['dispatch_date'][:10] == '2026-12-10').update(customer_id='CUST01'), 'dispatches'); r = s.run_(s.dir, d3); s.assertEqual((r['held'], r['repaired']), (0, 1))
    def test_suggestion(s): s.bad_cost(); m, left = s.fill(decision='USE SUGGESTION', name='Shreyas', reason='Quantity times price'); s.again(); s.assertEqual(left, {}); s.assertAlmostEqual(s.q('SELECT cost_inr FROM material_consumption WHERE consumption_id=?', s.key)[0][0], s.true, delta=.05)
    def test_no_name_no_change(s): s.bad_customer(); m, left = s.fill(decision='CORRECT', value='CUS-02', reason='Old customer code'); s.assertIn('name', list(left.values())[0]['msg']); s.again(); s.assertEqual(s.status('BAD CODE'), ['OPEN'])
    def test_person_cannot_change_a_lab_result(s): s.one(LAB, 'qc_results', 'test_result', 'FAIL', 'PASS MARK IS WRONG', lambda r: r['test_result'] == 'PASS' and r['tested_at'][:10] == '2026-12-09'); m, left = s.fill(decision='CORRECT', value='PASS', name='Shreyas', reason='I think it passed'); s.assertIn('Quality evidence', list(left.values())[0]['msg'])
    def test_true_rule_break_is_accepted_with_a_mark(s):
        def ch(R): r = next(r for r in R if r['issued_at'][:10] == '2026-12-09'); s.key = r['consumption_id']; r['issued_at'] = '2024-03-01 08:00:00'
        s.edit(MAT, ch, 'material_consumption'); s.new(); s.assertEqual(s.status('USED BEFORE RELEASE'), ['OPEN']); s.fill(decision='ACCEPT', name='QA manager', reason='Real event, deviation raised'); s.again(); s.assertEqual(s.q('SELECT _flags FROM material_consumption WHERE consumption_id=?', s.key), [('["ACCEPTED: issued_at"]',)])
    def test_reject(s): s.bad_customer(); s.fill(decision='REJECT', name='Shreyas', reason='Test entry by IT'); s.again(); s.assertEqual(s.status('BAD CODE'), ['ROW REJECTED']); s.assertEqual(s.q('SELECT 1 FROM dispatches WHERE dispatch_line_id=?', s.key), []); s.assertEqual(s.desk('09:45').groups(), [])
    def test_correction_that_breaks_a_rule_stays_held(s): s.bad_customer(); s.fill(decision='CORRECT', value='CUS-77', name='Shreyas', reason='Typing a wrong code'); s.again(); s.assertEqual(s.status('BAD CODE'), ['OPEN'])
    def test_followers_are_released(s):
        s.edit(PRO, lambda R: next(r for r in R if done(r)).update(verified_by=None, equipment_id='XX'), 'batch_steps') if False else s.edit(PRO, lambda R: next(r for r in R if done(r)).update(equipment_id='WBT-1'), 'batch_steps'); s.new(); s.assertGreater(s.res['waiting'], 0); r = s.desk().groups()[0][0]; raw = json.loads(r['row_json']); right = s.src_equipment(raw['batch_step_id']); s.fill(decision='CORRECT', value=right, name='Shreyas', reason='Machine number typed short'); x = s.again(); s.assertEqual((x['held'], x['waiting']), (0, 0))
    def src_equipment(s, k): d = T.SRC.table('batch_steps'); return d[d.batch_step_id == k].equipment_id.iloc[0]
    def test_decisions_cannot_be_changed(s):
        s.bad_customer(); s.fill(decision='REJECT', name='Shreyas', reason='Test entry by IT'); c = sqlite3.connect(s.dir / '4_decisions' / 'decisions.db')
        with s.assertRaises(sqlite3.DatabaseError): c.execute("UPDATE decisions SET decided_by='x'")
    def test_text_never_runs_as_a_formula(s): s.edit(HR, lambda R: R[0].update(employee_id='=1+1')); s.new(); s.desk().form(); ws = openpyxl.load_workbook(s.dir / '4_decisions' / 'problems_to_decide.xlsx')['Decide']; s.assertEqual(ws['G2'].value, '=1+1'); s.assertNotEqual(ws['G2'].data_type, 'f')
    def test_open_form_is_left_alone(s): s.bad_customer(); s.desk().form(); (s.dir / '4_decisions' / '~$problems_to_decide.xlsx').write_text(''); s.assertIn('open in Excel', s.desk().form()); s.assertIn('open in Excel', s.desk().apply()[0])
    def test_source_correction_wins(s): s.bad_customer(); s.fill(decision='CORRECT', value='CUS-02', name='Shreyas', reason='Old customer code'); s.again(); s.play(s.dir, dt.date(2026, 12, 10)); s.assertEqual(s.q('SELECT customer_id FROM dispatches WHERE dispatch_line_id=?', s.key), [(s.true,)])
class Master(Base2):
    def test_history_is_not_judged_by_later_days(s): s.assertEqual(s.history[1], 0); s.assertGreater(s.history[0], 630000)
    def test_load_and_load_again(s): s.with_master(); s.new(); n, _ = s.load(); s.assertGreater(n['new'], 2000); n, _ = s.load('10:00'); s.assertEqual(sum(n.values()), 0)
    def test_changes_are_logged(s): s.with_master(); s.new(); s.load(); x = s.m("SELECT old_value, new_value FROM _change_log WHERE table_name='batch_steps' AND column_name='step_status'"); s.assertIn(('IN PROGRESS', 'COMPLETED'), x)
    def test_held_rows_do_not_arrive_and_fixed_rows_do(s):
        s.with_master(); s.bad_customer(); s.load(); s.assertEqual(s.m('SELECT 1 FROM dispatches WHERE dispatch_line_id=?', s.key), []); g = s.desk().groups()[0]; s.desk().decide(g, 'CORRECT', s.true, 'Shreyas', 'Old customer code', False); s.again(); s.load('10:00'); s.assertEqual(s.m('SELECT customer_id FROM dispatches WHERE dispatch_line_id=?', s.key), [(s.true,)])
    def test_all_or_nothing(s):
        s.with_master(); s.new(); a = s.m('SELECT COUNT(*) FROM batch_steps'); k = L.Loader(s.dir, at(D2, '09:50')); c = sqlite3.connect(s.dir / '3_checked' / 'checked.db'); c.execute("UPDATE batch_steps SET equipment_id='NOPE-1' WHERE batch_step_id=(SELECT batch_step_id FROM batch_steps ORDER BY _rev DESC LIMIT 1)"); c.commit(); c.close()
        with s.assertRaises(I.Problem): k.run()
        s.assertEqual(s.m('SELECT COUNT(*) FROM batch_steps'), a); s.assertEqual(s.m('SELECT result FROM _load_log ORDER BY load_id DESC LIMIT 1'), [('FAILED',)])
    def test_failed_load_reaches_the_alarm(s):
        s.with_master(); s.new(); k = L.Loader(s.dir, at(D2, '09:50')); k.prove = lambda todo: 1 / 0
        with s.assertRaises(I.Problem): k.run()
        r = I.Intake(s.dir, at(D2, '09:55')).run(post=False); s.assertIn(('master_database', 'LOAD FAILED'), [(p['source'], p['state']) for p in r['problems']]); s.load('10:00'); s.assertEqual(I.Intake(s.dir, at(D2, '10:05')).run(post=False)['problems'], [])
    def test_corrected_file_removes_a_row(s):
        s.with_master(); s.new(); s.load(); p = s.path(SC); s.edit(SC, lambda R: R[1:]); os.utime(p, (at(D2, '09:55').timestamp(),) * 2); s.again('10:10'); n, _ = s.load('10:20'); s.assertEqual(n['removed'], 1)
    def test_backup_is_made(s): s.with_master(); s.new(); s.load(); s.assertTrue(list((s.dir / '5_master').glob('master_copy_*.db')))
    def test_no_backup_no_load(s):
        s.with_master(); s.new(); k = L.Loader(s.dir, at(D2, '09:50')); k.backup = lambda: 1 / 0; a = s.m('SELECT COUNT(*) FROM batch_steps')
        with s.assertRaises(I.Problem): k.run()
        s.assertEqual(s.m('SELECT COUNT(*) FROM batch_steps'), a); s.assertEqual(s.m('SELECT result FROM _load_log ORDER BY load_id DESC LIMIT 1'), [('FAILED',)])
    def test_views_work(s): s.with_master(); s.new(); s.load(); later = {'v_safety_open', 'v_waste_in_store', 'v_carbon_monthly', 'v_order_book', 'v_receivables', 'v_ledger_balance', 'v_campaign_results'}; [s.assertTrue(s.m(f'SELECT * FROM {v} LIMIT 1') or v in later, v) for v in L.VIEWS]      # the later ones have their own tests in test_business.py
if __name__ == '__main__':
    q = unittest.TestSuite(unittest.defaultTestLoader.loadTestsFromTestCase(k) for k in (Rules, People, Master)); sys.exit(not unittest.TextTestRunner(verbosity=1).run(q).wasSuccessful())
