"""Wide tables: orientation, role-based widths and retained native content."""
from pathlib import Path
import unittest
import sys
sys.path.insert(0,str(Path(__file__).resolve().parent))
import test_layout

class WideTableFit(unittest.TestCase):
    def convert(self,source):
        return test_layout.LayoutRegression.convert(self,source)

    def test_compact_numeric_stays_portrait(self):
        source='# Data\n\n| ردیف | A | B | C | D | E | F |\n|---|---|---|---|---|---|---|\n| 1 | 2 | 3 | 4 | 5 | 6 | 7 |\n| 8 | 9 | 10 | 11 | 12 | 13 | 14 |\n'
        d=self.convert(source)
        self.assertEqual(len(d.sections),1)
        self.assertLess(d.sections[0].page_width,d.sections[0].page_height)
        self.assertEqual(len(d.tables[0].columns),7)
        self.assertEqual(d.tables[0].rows[2].cells[-1].text,'14')

    def test_dense_widths_and_no_loss(self):
        source='# Data\n\nInitial note.\n\n| No | Equipment | Description | Criterion | P | T | Status | Notes |\n|---|---|---|---|---|---|---|---|\n| 1 | TEST-01-AB | Review records and investigate missing measurement details | $P_{in}>P_{out}$ | 12.5 bar | 70 °C | Pass | Review complete |\n| 2 | TEST-02-CD | Check each measurement and verify report with operator | $x>y$ | 13.1 bar | 71 °C | Pass | Review complete |\n'
        d=self.convert(source); t=d.tables[0]
        self.assertEqual(len(d.sections),1)  # all initial content belongs to the wide table
        self.assertGreater(d.sections[-1].page_width,d.sections[-1].page_height)
        self.assertGreater(t.columns[2].width,t.columns[0].width*1.35)
        self.assertGreater(t.columns[1].width,t.columns[0].width)
        self.assertEqual(len(t._tbl.xpath('.//m:oMath')),2)
        self.assertIn('TEST-01-AB',t.rows[1].cells[1].text)
        self.assertIn('12.5 bar',t.rows[1].cells[4].text)
        self.assertTrue(t.rows[0]._tr.xpath('./w:trPr/w:tblHeader'))
        self.assertLess(abs(sum(c.width for c in t.columns)-(d.sections[-1].page_width-d.sections[-1].left_margin-d.sections[-1].right_margin)),4000)

if __name__=='__main__': unittest.main()
