#!/usr/bin/env python3
"""Tests for the daily feed. Run: python3 code/test_feed.py [feed folder] [published dataset]"""
import datetime as dt, json, os, shutil, sys, tempfile, unittest, warnings
from pathlib import Path
warnings.filterwarnings('ignore'); HERE = Path(__file__).resolve().parent; sys.path.insert(0, str(HERE)); sys.dont_write_bytecode = True; import feed as F, deliver_day as D, intake as I
arg = [a for a in sys.argv[1:] if not a.startswith('-')]; FEED = Path(arg[0]) if arg else HERE.parent / 'feed'; SETS = HERE.parent / 'settings'; DATA = Path(arg[1]) if len(arg) > 1 else HERE.parent / 'dataset'; T = dt.datetime
MAP = {'scada_equipment': 'sensor_readings_15min', 'scada_rooms': 'environmental_monitoring', 'utilities': 'utility_consumption', 'hr_attendance': 'shift_attendance'}
class Runs(unittest.TestCase):
    def setUp(s):
        s.h = Path(tempfile.mkdtemp()); (s.h / 'settings').mkdir(); (s.h / 'feed').mkdir(); shutil.copy(SETS / 'sources.json', s.h / 'settings')
        for f in FEED.glob('*'):
            if f.name != 'state.json': (s.h / 'feed' / f.name).symlink_to(f.resolve())
    def tearDown(s): shutil.rmtree(s.h, ignore_errors=True)
    def feed(s, t): return F.Feed(s.h, T.fromisoformat(t))
    def files(s, a='*'): return sorted(p.name for p in (s.h / '0_landing').rglob(a) if p.is_file())
    def test_normal_morning(s):
        s.assertIn('1 day(s) sent, up to 23 Dec 2026', s.feed('2026-12-24T06:35').run()); s.assertEqual(len(s.files()), 9); s.assertIn('nothing new', s.feed('2026-12-24T07:05').run()); r = I.Intake(s.h, T(2026, 12, 24, 7, 5)).run(post=False); s.assertEqual((r['files_received'], r['files_expected']), (9, 9))
    def test_too_early(s): s.assertIn('nothing new', s.feed('2026-12-24T03:00').run()); s.assertFalse((s.h / '0_landing').exists())
    def test_days_off_are_caught_up(s):
        s.assertIn('4 day(s) sent, up to 26 Dec 2026', s.feed('2026-12-27T09:00').run()); k = I.Intake(s.h, T(2026, 12, 27, 9, 5)); r = k.run(post=False); s.assertEqual(r['files_received'], r['files_expected'])
        n = k.db.execute("SELECT COUNT(*) FROM files WHERE status='ACCEPTED' AND source='scada_equipment'").fetchone()[0]; s.assertEqual(n, 4)                        # the replaced file of every day was kept
    def test_switch_off(s): (s.h / 'settings' / 'feed.json').write_text('{"on": false}'); s.assertIn('switched off', s.feed('2026-12-27T09:00').run()); s.assertFalse((s.h / '0_landing').exists())
    def test_fault_sends_the_day_again(s):
        old = D.Source.deliver; D.Source.deliver = lambda *a, **k: 1 / 0
        try: s.assertEqual(F.main(['--home', str(s.h), '--now', '2026-12-24T06:35', 'run']), 1)
        finally: D.Source.deliver = old
        s.assertIn('up to 23 Dec 2026', s.feed('2026-12-24T07:05').run())
    def test_end_of_the_data(s): f = s.feed('2028-02-01T09:00'); f.save(f.end); s.assertIn('data ends on 31 Dec 2027', s.feed('2028-02-01T09:00').run()); f.save(f.end - 3 * F.DAY); g = s.feed('2027-12-30T09:00'); s.assertIn('days of synthetic data are left', g.run())
    def test_month_end_files(s): f = s.feed('2027-01-01T09:00'); f.save(dt.date(2026, 12, 30)); s.feed('2027-01-01T09:00').run(); s.assertEqual(len(s.files('*finance_close*')), 1); s.feed('2027-01-02T09:00').run(); s.assertEqual(len(s.files('*finance_budget_2027-01-01*')), 1)
class Data(unittest.TestCase):
    @classmethod
    def setUpClass(c): c.s = D.Source(FEED, HERE.parent)
    def test_nothing_from_the_future(s):
        late = {'expiry_date', 'promised_date', 'due_date', 'planned_start', 'plan_month', 'month_start', 'installed_on', 'hire_date', 'needed_by', 'valid_until', 'requested_date', 'starts_on', 'ends_on', 'next_due'}
        for day in (dt.date(2026, 12, 23), dt.date(2027, 2, 10), dt.date(2027, 6, 30)):
            for f in s.s.cfg['sources']:
                if f['frequency'].startswith('monthly') or not s.s.due(f, day): continue
                for sh, spec in f['sheets'].items():
                    d = s.s.cut(MAP.get(f['name'], sh), spec, day, f['holds_days'])
                    for c in d.columns:
                        if c not in late and d[c].astype(str).str.match(r'\d{4}-\d\d-\d\d').any(): s.assertLessEqual(d[c].max()[:10], day.isoformat(), (sh, c))
    def test_every_record_is_linked(s):
        ids = lambda t, c: set(s.s.table(t)[c]) - {''}
        for a, c, b, k in (('batches', 'production_order_id', 'production_orders', 'production_order_id'), ('batch_steps', 'batch_id', 'batches', 'batch_id'), ('process_parameters', 'batch_step_id', 'batch_steps', 'batch_step_id'), ('material_consumption', 'material_lot_id', 'material_lots', 'material_lot_id'), ('material_consumption', 'batch_id', 'batches', 'batch_id'), ('dispatches', 'batch_id', 'batches', 'batch_id'), ('qc_results', 'inspection_id', 'qc_inspections', 'inspection_id'), ('capas', 'deviation_id', 'deviations', 'deviation_id'), ('breakdown_maintenance', 'order_id', 'maintenance_orders', 'order_id'), ('material_lots', 'purchase_order_id', 'purchase_orders', 'purchase_order_id'), ('batch_step_operators', 'operator_id', 'employees', 'employee_id')): s.assertFalse(ids(a, c) - ids(b, k), (a, c))
    def test_balances(s):
        q = lambda t, *c: s.s.table(t)[list(c)].copy(); m = q('inventory_movements', 'material_lot_id', 'quantity', 'posted_at'); m = m[m.material_lot_id != ''].sort_values('posted_at'); m['quantity'] = m.quantity.astype(float); m['left'] = m.groupby('material_lot_id').quantity.cumsum(); s.assertGreater(m[m.posted_at > '2024-04-02'].left.min(), -.01)
        b = q('batches', 'batch_id', 'batch_status', 'packed_tablets').set_index('batch_id'); d = q('dispatches', 'batch_id', 'tablets'); d['tablets'] = d.tablets.astype(float); d = d.groupby('batch_id').tablets.sum(); s.assertTrue((b.batch_status.reindex(d.index) == 'RELEASED').all()); s.assertTrue((d <= b.packed_tablets.reindex(d.index).astype(float)).all())
        k = s.s.table('batch_steps'); k = k[k.finished_at != ''].sort_values(['equipment_id', 'started_at']); s.assertFalse((k.started_at < k.groupby('equipment_id').finished_at.shift().fillna('')).any())
    def test_the_past_is_the_published_dataset(s):
        if not (DATA / '02 Data CSV').is_dir(): s.skipTest('published dataset not reachable')
        old = D.Source(DATA, HERE.parent)
        for t, k in (('batches', 'batch_id'), ('dispatches', 'dispatch_line_id'), ('deviations', 'deviation_id'), ('maintenance_orders', 'order_id'), ('purchase_orders', 'purchase_order_id'), ('qc_results', 'result_id'), ('process_parameters', 'parameter_id'), ('utility_consumption', 'utility_id'), ('shift_attendance', 'attendance_id')):
            a, b = old.table(t).set_index(k), s.s.table(t).set_index(k).reindex(old.table(t)[k])
            for c in a.columns:
                if c not in ('batch_status', 'root_cause_category', 'deviation_status', 'order_status'): s.assertFalse(((a[c] != '') & (a[c] != b[c])).any(), (t, c))
    def test_synthetic(s): s.assertEqual(json.loads((FEED / 'about.json').read_text())['data'], 'SYNTHETIC')
if __name__ == '__main__': unittest.main(argv=['x'], warnings='ignore')
