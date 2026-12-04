"""Portable reproductions of typography operations, not a Word COM test."""
from pathlib import Path
import sys
import tempfile
import unittest
from zipfile import ZipFile
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import etree

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import converter as c


class RecordingRange:
    def __init__(self):
        self.Start = 100
        self.edits = []

    @property
    def Duplicate(self):
        return self

    def SetRange(self, start, end):
        self.span = (start, end)

    @property
    def Text(self):
        return ''

    @Text.setter
    def Text(self, value):
        self.edits.append((*self.span, value))


class WordTypography(unittest.TestCase):
    def test_com_numeric_commas_not_retyped(self):
        text = '🧪 مقدار ۱۲,۳۴۵ و 12,345 و ۱۲, ۳۴۵ ثبت شد, نتیجه نهایی.'
        r = RecordingRange()
        count = c._word_convert_persian_commas(r, text)
        position = text.index(', نتیجه')
        offset = c._utf16_units(text[:position])
        self.assertEqual(count, 1)
        self.assertEqual(r.edits, [(100 + offset, 101 + offset, '،')])

    def test_ellipsis_and_numeric_only_not_persian_sentence(self):
        for text in ('نتیجه ...', 'Result ۱۲۳.', 'Result ١٢٣.', 'مقدار 5.6'):
            with self.subTest(text=text):
                self.assertEqual(c._persian_sentence_final_period_positions(text), [])
        self.assertEqual(c._persian_sentence_final_period_positions('نتیجه 5.6 bar(g).'), [len('نتیجه 5.6 bar(g).') - 1])

    def test_ooxml_patch_preserves_ellipsis_and_fields(self):
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / 'probe.docx'
            d = Document()
            d.add_paragraph('نتیجه ...')
            d.add_paragraph('Result ۱۲۳.')
            d.add_paragraph('نتیجه 5.6 bar(g).')
            f = d.add_paragraph('شماره صفحه: ')
            c.set_page_number_field(f, 'PAGE')
            f.add_run('.')
            complex_p = d.add_paragraph('شماره صفحه: ')
            for kind in ('begin','separate','end'):
                r = complex_p.add_run()
                fc = OxmlElement('w:fldChar'); fc.set(qn('w:fldCharType'), kind); r._r.append(fc)
                if kind == 'begin':
                    instr = OxmlElement('w:instrText'); instr.text = ' PAGE '; r._r.append(instr)
                elif kind == 'separate': complex_p.add_run('1')
            complex_p.add_run('.')
            d.save(p)
            def paragraphs():
                with ZipFile(p) as z:
                    root = etree.fromstring(z.read('word/document.xml'))
                return root.xpath('.//w:body/w:p', namespaces={'w': c.qn('w:p').split('}')[0][1:]})
            before = [etree.tostring(x) for x in paragraphs()]
            self.assertEqual(c._patch_docx_persian_sentence_periods(p), 1)
            after = [etree.tostring(x) for x in paragraphs()]
            for i in (0,1,3,4): self.assertEqual(before[i], after[i])
            self.assertNotEqual(before[2], after[2])
            self.assertEqual([x.text for x in Document(p).paragraphs], ['نتیجه ...','Result ۱۲۳.','نتیجه 5.6 bar(g).','شماره صفحه: .','شماره صفحه: 1.'])


if __name__ == '__main__':
    unittest.main()
