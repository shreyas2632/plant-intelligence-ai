#!/usr/bin/env python3
"""Tests for the CSV tables. Run: python3 code/test_tables.py"""
import csv, sqlite3, sys, tempfile, unittest
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parent)); sys.dont_write_bytecode = True
import tables as T
class Tables(unittest.TestCase):
    def setUp(s):
        s.h = Path(tempfile.mkdtemp())
        for d, f in (('3_checked', 'checked.db'), ('5_master', 'master.db')):
            (s.h / d).mkdir(); c = sqlite3.connect(s.h / d / f); c.executescript("CREATE TABLE lots(lot TEXT, qty REAL, _rev INT); INSERT INTO lots VALUES('A, \"1\"',2.5,1),(NULL,0,1); CREATE TABLE _problems(x); INSERT INTO _problems VALUES(1); CREATE TABLE empty_one(a,b);"); c.close()
    def rows(s, d, t): return list(csv.reader(open(s.h / d / 'tables' / f'{t}.csv', encoding='utf-8-sig')))
    def test_same_rows(s): s.assertEqual(T.main(['--home', str(s.h), 'run']), 0); s.assertEqual(s.rows('3_checked', 'lots'), [['lot', 'qty'], ['A, "1"', '2.5'], ['', '0.0']])
    def test_program_tables_stay_out(s): T.main(['--home', str(s.h), 'run']); s.assertEqual(sorted(p.name for p in (s.h / '5_master/tables').iterdir()), ['empty_one.csv', 'lots.csv'])
    def test_empty_table_keeps_headings(s): T.main(['--home', str(s.h), 'run']); s.assertEqual(s.rows('5_master', 'empty_one'), [['a', 'b']])
    def test_one_missing_database_does_not_stop_the_other(s): (s.h / '3_checked/checked.db').unlink(); s.assertEqual(T.main(['--home', str(s.h), 'run']), 1); s.assertTrue((s.h / '5_master/tables/lots.csv').exists()); s.assertFalse((s.h / '3_checked/checked.db').exists())
    def test_database_is_not_changed(s): b = (s.h / '5_master/master.db').read_bytes(); T.main(['--home', str(s.h), 'run']); s.assertEqual(b, (s.h / '5_master/master.db').read_bytes())
if __name__ == '__main__': unittest.main()
