#!/usr/bin/env python3
"""Tests for the Power BI data and project. Run: python3 code/test_powerbi.py [master.db]"""
import csv, datetime as dt, json, re, shutil, sqlite3, sys, tempfile, unittest
from pathlib import Path
HERE = Path(__file__).resolve().parent; sys.path.insert(0, str(HERE)); sys.dont_write_bytecode = True; import powerbi as P, powerbi_build as B, powerbi_check as C
DB = Path(sys.argv.pop(1)) if len(sys.argv) > 1 else HERE.parent / '5_master' / 'master.db'; NOW = dt.datetime(2026, 12, 23, 12)
def home(copy=False):
    h = Path(tempfile.mkdtemp()); (h / '5_master').mkdir(); (h / 'settings').mkdir(); p = h / '5_master' / 'master.db'; shutil.copyfile(DB, p) if copy else p.symlink_to(DB.resolve()); t = DB.resolve().parent.parent / '6_analysis' / 'today.json'
    if t.exists(): (h / '6_analysis').mkdir(); shutil.copyfile(t, h / '6_analysis' / 'today.json')
    return h
class PowerBI(unittest.TestCase):
    @classmethod
    def setUpClass(c): c.h = home(); c.text = P.PowerBI(c.h, NOW).run(); c.built = B.build(c.h); c.o = c.h / '10_powerbi'; c.m = C.Model(c.o / 'data')
    @classmethod
    def tearDownClass(c): shutil.rmtree(c.h, ignore_errors=True)
    def test_measures_agree_with_the_workbooks(s): bad, n = C.compare(s.h); s.assertEqual(bad, []); s.assertGreaterEqual(n, 160)
    def test_every_measure_can_be_worked_out(s):
        for p in ('Latest closed month', 'Open month so far', 'Last financial year'):
            for n in B.ALL: s.m.measure(n, C.period(p))
    def test_every_field_on_the_pages_exists(s):
        cols = {(p.stem, c) for p in (s.o / 'data').glob('*.csv') for c in next(csv.reader(open(p, encoding='utf-8')))}; seen = 0
        def walk(x, src=()):
            nonlocal seen
            if isinstance(x, dict):
                src = {q['Name']: q['Entity'] for q in x['From']} if 'From' in x else src
                for k in ('Measure', 'Column'):
                    if k in x: r = x[k]['Expression']['SourceRef']; e = r.get('Entity') or dict(src)[r['Source']]; seen += 1; s.assertTrue(x[k]['Property'] in B.ALL if k == 'Measure' else (e, x[k]['Property']) in cols, x[k])
                for v in x.values(): walk(v, src)
            elif isinstance(x, list): [walk(v, src) for v in x]
        for f in (s.o / 'Plant PH01.Report').rglob('visual.json'): walk(json.loads(f.read_text(encoding='utf-8')))
        s.assertGreater(seen, 300)
    def test_colours_cover_every_series(s):
        for p in B.PAGES:
            for v in p['items']:
                if 'series' in v:
                    t, n = v['series'][1:3]; left = set(s.m.T[t][n]) - set(v['colors']); keep = [z for a, b, z in v.get('filters', []) if (a, b) == ('Closing Balances', 'Balance Group')]
                    if keep: left = {x for x in left if s.m.T[t]['Balance Group'][s.m.T[t][n].index(x)] in keep[0]}
                    s.assertFalse(left, v['title'])
    def test_nothing_overlaps_or_leaves_the_page(s):
        for p in B.PAGES:
            q = [(v['x'], v['y'], v['x'] + v['w'], v['y'] + v['h'], v['title']) for v in p['items']]
            for i, a in enumerate(q): s.assertTrue(a[0] >= 0 and a[2] <= 1280.5 and a[3] <= 690, a); s.assertFalse([b for b in q[i + 1:] if a[0] < b[2] - .5 and b[0] < a[2] - .5 and a[1] < b[3] and b[1] < a[3]], a)
    def test_columns_fit_their_box(s): [s.assertLessEqual(sum(v['widths']) if v['kind'] == 'tableEx' else v['widths'][0] + 12 * v['widths'][1], v['w'] - 20, v['title']) for p in B.PAGES for v in p['items'] if 'widths' in v]
    def test_no_real_names_and_labelled(s):
        t = ' '.join(f.read_text(encoding='utf-8') for f in s.o.rglob('*') if f.is_file()); s.assertIn('Synthetic data', t); s.assertIsNone(re.search(r'\(fictional\)|GMP compliant|certified|/Users/', t, re.I))
    def test_wrong_total_keeps_the_old_files(s):
        h = home(True); P.PowerBI(h, NOW).run(); f = h / '10_powerbi' / 'data' / 'Sales.csv'; old = f.read_bytes(); c = sqlite3.connect(h / '5_master' / 'master.db'); c.execute("UPDATE dispatches SET product_id='FG-999' WHERE dispatch_line_id=(SELECT MAX(dispatch_line_id) FROM dispatches)"); c.commit(); c.close()
        s.assertEqual(P.main(['--home', str(h), 'run']), 1); s.assertEqual(f.read_bytes(), old); s.assertEqual(json.loads((h / '10_powerbi' / 'powerbi_status.json').read_text())['result'], 'FAILED'); shutil.rmtree(h)
    def test_copy_to_a_shared_folder(s):
        h = home(); to = h / 'shared'; to.mkdir(); (h / 'settings' / 'powerbi.json').write_text(json.dumps({'copy_to': str(to)})); s.assertIn('copied', P.PowerBI(h, NOW).run()); s.assertEqual(len(list(to.glob('*.csv'))), 28); shutil.rmtree(h)
    def test_online_folder(s): h = home(); B.build(h, 'https://example.sharepoint.com/plant'); t = (h / '10_powerbi' / 'Plant PH01.SemanticModel' / 'definition' / 'tables' / 'Sales.tmdl').read_text(); s.assertIn('Web.Contents(DataFolder, [RelativePath = "Sales.csv"])', t); s.assertNotIn('File.Contents', t); shutil.rmtree(h)
if __name__ == '__main__': unittest.main(argv=['x'], warnings='ignore')
