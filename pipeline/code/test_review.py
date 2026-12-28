#!/usr/bin/env python3
"""Tests for the review packs. Run: python3 code/test_review.py [master.db]"""
import datetime as dt, json, re, shutil, sqlite3, sys, tempfile, unittest, warnings, zipfile
from pathlib import Path
warnings.filterwarnings('ignore'); HERE = Path(__file__).resolve().parent; sys.path.insert(0, str(HERE)); sys.dont_write_bytecode = True; import review as R, review_word as W, review_slides as S, openpyxl
DB = Path(sys.argv.pop(1)) if len(sys.argv) > 1 else HERE.parent / '5_master' / 'master.db'; D = dt.date; NOW = dt.datetime(2026, 12, 23, 9)
def home(): h = Path(tempfile.mkdtemp()); (h / '5_master').mkdir(); (h / 'settings').mkdir(); (h / '5_master' / 'master.db').symlink_to(DB.resolve()); return h
def words(p): return re.sub(r'\s+', ' ', ' '.join(re.sub(r'<[^>]+>', ' ', re.sub(r'</a:p>|</w:p>', ' ', zipfile.ZipFile(p).read(n).decode())) for n in zipfile.ZipFile(p).namelist() if re.match(r'(ppt/slides/slide|word/document|word/header|word/footer|ppt/slideLayouts/)[^/]*\.?xml?$|(ppt/slides/slide\d+|ppt/slideLayouts/slideLayout\d+|word/(document|header\d*|footer\d*))\.xml$', n)))
class Pack(unittest.TestCase):
    @classmethod
    def setUpClass(c): c.h = home(); c.text = R.Review(c.h, NOW).run(); c.s = R.Review(c.h, NOW); c.s.read(); c.p = {k: c.s.pack(k, c.s.last(k)) for k in R.KINDS}; c.f = {(k, e): c.s.file(k, c.s.last(k), e) for k in R.KINDS for e in ('xlsx', 'pptx', 'docx')}
    @classmethod
    def tearDownClass(c): shutil.rmtree(c.h, ignore_errors=True)
    def sql(s, q, r): return sqlite3.connect(DB).execute(q, (r[0].isoformat(), (r[1] + dt.timedelta(1)).isoformat())).fetchone()[0] or 0
    def test_all_files_are_made(s): s.assertIn('4 pack(s) made', s.text); [s.assertGreater(f.stat().st_size, 40000, f) for f in s.f.values()]
    def test_figures_from_plain_sql(s):
        for k, p in s.p.items():
            q = {'packed': 'SELECT SUM(b.packed_tablets)/1e5 FROM batches b JOIN (SELECT batch_id, MAX(finished_at) f FROM packaging_operations GROUP BY 1) USING(batch_id) WHERE f>=? AND f<?', 'rev': 'SELECT SUM(revenue_inr)/1e5 FROM dispatches WHERE dispatch_date>=? AND dispatch_date<?', 'd1': "SELECT COUNT(*) FROM deviations WHERE severity='CRITICAL' AND raised_at>=? AND raised_at<?", 'dop': "SELECT COUNT(*) FROM deviations WHERE ?<>'' AND raised_at<?2 AND (closed_at IS NULL OR closed_at>=?2)", 'otp': 'SELECT AVG(days_late<=0)*100 FROM purchase_orders WHERE received_date>=? AND received_date<?', 'rej': "SELECT COUNT(*) FROM batches WHERE batch_status='REJECTED' AND qa_decision_at>=? AND qa_decision_at<?"}
            for n, t in q.items(): s.assertAlmostEqual(p['rows'][n]['actual'], s.sql(t, p['r']), 4, (k, n))
    def test_bridge_closes(s): [s.assertAlmostEqual(b['start'] + sum(v for _, v in b['steps']), b['end'], 6) for b in (p['bridge'] for p in s.p.values()) if b]
    def test_same_figures_in_all_three_files(s):
        for k, p in s.p.items():
            wb = openpyxl.load_workbook(s.f[k, 'xlsx'], data_only=True)['Summary']; x = {r[0].value: r[3].value for r in wb.iter_rows(min_row=6) if r[0].value}; a, b = words(s.f[k, 'pptx']), words(s.f[k, 'docx'])
            for z in p['score']: t = s.s.text(z['k'], z['actual'], False); s.assertIn(t, a, (k, z['name'])); s.assertIn(t, b, (k, z['name'])); s.assertAlmostEqual(x[z['name']], z['actual'], 6, (k, z['name']))
    def test_excel_is_live(s): w = openpyxl.load_workbook(s.f['monthly', 'xlsx']); n = sum(str(c.value).startswith('=') for q in w for r in q.iter_rows(max_row=60) for c in r); s.assertGreater(n, 800); s.assertTrue(str(w['Summary']['D7'].value).startswith('='))
    def test_colours_follow_the_target(s):
        for p in s.p.values():
            for z in p['rows'].values():
                if z.get('status') == 2 and z['target'] != '': s.assertNotIn(z['k'], [m['k'] for m in p['misses']])
                if z['k'] in ('d1', 'rejp', 'dop') and z['status'] is not None: s.assertEqual(z['status'] == 2, z['actual'] <= z['target'])
    def test_synthetic_label(s): [s.assertIn('Synthetic data', words(s.f[k, e]), (k, e)) for k in R.KINDS for e in ('pptx', 'docx')]; s.assertIn('Synthetic', openpyxl.load_workbook(s.f['weekly', 'xlsx'])['Summary'].oddFooter.left.text)
    def test_no_claims_and_no_real_names(s):
        for f in s.f.values(): t = b' '.join(zipfile.ZipFile(f).read(n) for n in zipfile.ZipFile(f).namelist() if n.endswith('.xml')).decode('utf-8', 'ignore'); s.assertIsNone(re.search(r'\bRNG\b|\(fictional\)|EMP-\d', t, re.I), f); s.assertIsNone(re.search(r'(is|are|fully|GMP|WHO|FDA) (compliant|certified|approved)', re.sub(r'<[^>]+>', ' ', t), re.I), f)
    def test_missing_topics_are_named(s): t = words(s.f['monthly', 'docx']); [s.assertIn(x, t) for x, _ in W.TOPICS]; s.assertIn('holds no records on these topics', t)
    def test_word_parts(s):
        import docx; d = docx.Document(str(s.f['quarterly', 'docx'])); h = [q.text for q in d.paragraphs if q.style.name == 'Heading 1']; [s.assertIn(x, h) for x in ('Purpose and Scope', 'Executive Summary', 'Actions from the Previous Review', 'Quality', 'Risk and Compliance', 'Action Plan', 'Annexures')]; s.assertGreaterEqual(sum('/charts/chart' in n for n in zipfile.ZipFile(s.f['quarterly', 'docx']).namelist()), 8)
    def test_nothing_runs_off_the_slide(s):
        for k in R.KINDS:
            p = S.Presentation(str(s.f[k, 'pptx'])); [s.assertTrue(x.left >= 0 and x.left + x.width <= p.slide_width and x.top + x.height <= p.slide_height, (k, x.name)) for q in p.slides for x in q.shapes]; s.assertTrue(all(q.shapes.title.text for q in p.slides))
    def test_finished_pack_is_kept(s): old = {f: f.read_bytes() for f in s.f.values()}; s.assertIn('nothing new, 4', R.Review(s.h, NOW).run()); [s.assertEqual(f.read_bytes(), b) for f, b in old.items()]
class Rules(unittest.TestCase):
    def setUp(s): s.h = home()
    def tearDown(s): shutil.rmtree(s.h, ignore_errors=True)
    def test_open_period_is_refused(s):
        d = D.fromisoformat(sqlite3.connect(DB).execute('SELECT MAX(usage_date) FROM utility_consumption').fetchone()[0][:10]) + dt.timedelta(1)      # the first day without data
        for k in ('weekly', 'monthly', 'yearly'):
            with s.assertRaises(RuntimeError): R.Review(s.h, NOW).run(k, d)
    def test_remarks_go_to_the_next_pack(s):
        R.Review(s.h, NOW).run('weekly', D(2026, 12, 10)); e = R.Review(s.h, NOW); f = e.file('weekly', e.span('weekly', D(2026, 12, 10)), 'xlsx'); w = openpyxl.load_workbook(f); q = w['Action Plan']; hd = next(r for r in q.iter_rows() if any(c.value == 'Remarks' for c in r)); c = next(c for c in hd if c.value == 'Remarks'); q.cell(c.row + 1, c.column).value = 'Vendor visit done on Friday'; w.save(f)
        R.Review(s.h, NOW).run('weekly', D(2026, 12, 17)); g = R.Review(s.h, NOW); g = g.file('weekly', g.span('weekly', D(2026, 12, 17)), 'xlsx'); s.assertIn('Vendor visit done on Friday', [c.value for r in openpyxl.load_workbook(g)['Action Taken'].iter_rows() for c in r])
    def test_fault_is_noted(s): p = s.h / '5_master' / 'master.db'; p.unlink(); p.write_text('x' * 5000); s.assertEqual(R.main(['--home', str(s.h), 'run']), 1); s.assertEqual(json.loads((s.h / '8_reviews' / 'review_status.json').read_text())['result'], 'FAILED')
if __name__ == '__main__': unittest.main(argv=["x"], warnings="ignore")
