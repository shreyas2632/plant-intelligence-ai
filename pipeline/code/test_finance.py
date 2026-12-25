#!/usr/bin/env python3
"""Tests for Finance_MIS.xlsx. Run: python3 code/test_finance.py  (reads 5_master/master.db, or give another master.db as first argument)"""
import datetime as dt, json, re, shutil, sqlite3, subprocess, sys, tempfile, time, unittest, warnings
from pathlib import Path
warnings.filterwarnings('ignore'); HERE = Path(__file__).resolve().parent; sys.path.insert(0, str(HERE)); import finance as F, mis, openpyxl
DB = Path(sys.argv[1]) if len(sys.argv) > 1 else HERE.parent / '5_master' / 'master.db'; D = dt.date; VIEW = ['Dashboard', 'P&L', 'Budget vs Actual', 'Cost Sheet', 'Product Margin', 'Working Capital', 'Reconciliation']
class Base(unittest.TestCase):
    @classmethod
    def setUpClass(k):
        if hasattr(Base, 'm'): return
        Base.home = k.make(); Base.m = F.Finance(Base.home); Base.m.run(); Base.p = Base.home / '7_mis' / 'Finance_MIS.xlsx'; Base.v = openpyxl.load_workbook(Base.p, data_only=True); Base.f = openpyxl.load_workbook(Base.p)
    @staticmethod
    def make(copy=False): h = Path(tempfile.mkdtemp()); (h / '5_master').mkdir(); (shutil.copy if copy else lambda a, b: Path(b).symlink_to(Path(a).resolve()))(DB, h / '5_master' / 'master.db'); return h
    def one(s, sql, *a): return sqlite3.connect(DB).execute(sql, a).fetchone()[0] or 0
    def line(s, sheet, name, col): w = s.v[sheet]; c = next(c for c in range(4, 20) if w.cell(4, c).value == col or isinstance(w.cell(4, c).value, dt.datetime) and w.cell(4, c).value.date() == col); return next(w.cell(r, c).value for r in range(8, w.max_row + 1) if w.cell(r, 1).value == name)
class Numbers(Base):
    def test_all_checks_pass(s): s.assertEqual([c[0] for c in s.m.check if not c[4]], []); s.assertEqual(len(s.m.check), 26)
    def test_profit_and_loss_from_plain_sql(s):
        """October 2026 worked out again from the tables, without the workbook code."""
        g = lambda n: s.line('P&L', n, D(2026, 10, 1)); cost = lambda e: s.one(f"SELECT SUM(CAST(actual_inr AS REAL)) FROM monthly_costs WHERE month_start LIKE '2026-10%' AND cost_element IN ({e})") / 1e5; rev = s.one("SELECT SUM(revenue_inr) FROM dispatches WHERE dispatch_date LIKE '2026-10%'") / 1e5
        fg = lambda d: s.one('SELECT SUM(value_inr) FROM inventory_movements WHERE product_id IS NOT NULL AND date(posted_at)<=?', d) / 1e5; wip = lambda d: s.one('SELECT SUM(cost_inr) FROM material_consumption JOIN batches b USING(batch_id) JOIN production_orders o ON o.production_order_id=b.production_order_id WHERE date(issued_at)<=?1 AND (o.actual_finish IS NULL OR date(o.actual_finish)>?1)', d) / 1e5
        change = fg('2026-09-30') + wip('2026-09-30') - fg('2026-10-31') - wip('2026-10-31'); gm = rev - cost("'RAW MATERIAL','PACKAGING MATERIAL'") - change; e = gm - cost("'LABOUR','ELECTRICITY','FUEL AND WATER','MAINTENANCE','QUALITY AND LABORATORY','PLANT OVERHEAD'")
        for n, x in (('Revenue from Operations', rev), ('Changes in Inventories of FG & WIP', change), ('Gross Margin', gm), ('EBITDA', e), ('EBIT', e - cost("'DEPRECIATION'"))): s.assertAlmostEqual(g(n), x, 2, n)
    def test_months_add_up_to_the_year(s): [s.assertAlmostEqual(sum(s.line('P&L', n, D(2026, m, 1)) for m in range(4, 12)), s.line('P&L', n, 'YTD'), 4, n) for n in ('Revenue from Operations', 'Total Material Cost', 'EBITDA', 'EBIT')]
    def test_materials_statement_closes(s): g = lambda n: s.line('Cost Sheet', n, 'YTD'); s.assertAlmostEqual(g('Opening Stock - Materials') + g('Purchases (GRN)') - g('Less: Purchase Returns') - g('Less: Closing Stock - Materials'), s.line('P&L', 'Raw Material', 'YTD') + s.line('P&L', 'Packing Material', 'YTD'), 3); s.assertAlmostEqual(s.line('Cost Sheet', 'Opening Stock - Materials', D(2026, 6, 1)), s.line('Cost Sheet', 'Less: Closing Stock - Materials', D(2026, 5, 1)), 4)
    def test_dashboard_agrees_with_the_sheets(s): w = s.v['Dashboard']; q = {w.cell(r, 13).value: w.cell(r, 14).value for r in range(6, 30)}; [s.assertAlmostEqual(q[n], s.line('P&L', n, 'Month'), 6) for n in ('Revenue from Operations', 'Gross Margin', 'EBITDA', 'EBIT')]; s.assertAlmostEqual(q['Total Inventory'], s.line('Working Capital', 'Total Inventory', 'Month'), 6)
    def test_open_month_shows_no_profit(s):
        m = F.Finance(s.home); m.month = s.m.asof.replace(day=1); m.read(); S = m.spans(m.pick)
        if m.pick not in m.closed: s.assertEqual((m.value('Leb', *S['m']), m.value('zzrm', *S['m'])), ('', '')); s.assertEqual(S['ytd'][1], mis.month_end(m.closed[-1])); s.assertNotEqual(m.value('Lrv', *S['m']), '')
class File(Base):
    def test_sheets(s): s.assertEqual([(w.title, w.sheet_state) for w in s.f], [(n, 'visible') for n in VIEW + ['Master']]); s.assertEqual(s.f['Dashboard']['E2'].data_type, 'd')
    def test_figures_come_from_master(s): n = sum('Master!' in str(c.value) for x in VIEW for r in s.f[x].iter_rows() for c in r); s.assertGreater(n, 800); typed = [(x, c.coordinate) for x in VIEW for r in s.f[x].iter_rows() for c in r if isinstance(c.value, (int, float))]; s.assertEqual(typed, [])
    def test_no_errors(s): [s.assertFalse(isinstance(v, str) and v.startswith('#'), (w.title, v)) for w in s.v for r in w.iter_rows(values_only=True) for v in r]
    def test_every_month_in_a_second_program(s):
        """Other months chosen in the yellow box, against a file made for that month."""
        if not shutil.which('soffice'): s.skipTest('LibreOffice is not here')
        for m in (None, s.m.asof.replace(day=1), D(2026, 3, 1), D(2025, 8, 1), D(2024, 4, 1), D(2024, 11, 1)):
            d = Path(tempfile.mkdtemp()); w = openpyxl.load_workbook(s.p)
            if m: w['Dashboard']['E2'].value = dt.datetime(m.year, m.month, 1)
            w.save(d / 'x.xlsx'); subprocess.run(['soffice', '--headless', '--convert-to', 'xlsx', '--outdir', str(d / 'o'), str(d / 'x.xlsx')], capture_output=True, timeout=300); got = openpyxl.load_workbook(d / 'o' / 'x.xlsx', data_only=True); want = s.v
            if m: k = F.Finance(s.home); k.month = m; k.read(); k.build(d / 'w.xlsx'); want = openpyxl.load_workbook(d / 'w.xlsx', data_only=True)
            for n in VIEW:
                for r in want[n].iter_rows(min_row=5):
                    for c in r: x, y = [None if z == '' else (z - dt.datetime(1899, 12, 30)).days if isinstance(z, dt.datetime) else z for z in (c.value, got[n][c.coordinate].value)]; s.assertTrue(x == y or (isinstance(x, (int, float)) and isinstance(y, (int, float)) and abs(x - y) <= max(1e-5, abs(x) * 1e-6)), (m, n, c.coordinate, x, y))
class Faults(Base):
    def test_open_in_excel(s): h = s.make(); F.Finance(h).run(); (h / '7_mis' / '~$Finance_MIS.xlsx').write_text(''); s.assertIn('open in Excel', F.Finance(h).run())
    def test_fault_keeps_the_old_file_and_is_reported(s):
        h = s.make(); F.Finance(h).run(); p = h / '7_mis' / 'Finance_MIS.xlsx'; old = p.read_bytes(); q = h / '5_master' / 'master.db'; q.unlink(); q.write_text('x' * 5000); s.assertEqual(F.main(['--home', str(h), 'run']), 1); s.assertEqual(p.read_bytes(), old); import intake as I; i = I.Intake.__new__(I.Intake); i.home = h; s.assertEqual([x['state'] for x in i.questions(D(2026, 12, 22))], ['FINANCE FAILED'])
    def test_totals_that_do_not_agree(s): h = s.make(copy=True); c = sqlite3.connect(h / '5_master' / 'master.db'); c.execute("UPDATE material_consumption SET cost_inr=cost_inr+90000 WHERE consumption_id=(SELECT MIN(consumption_id) FROM material_consumption)"); c.commit(); c.close(); s.assertIn('FAILED: Material', F.Finance(h).run())
if __name__ == '__main__': unittest.main(argv=['x'])
