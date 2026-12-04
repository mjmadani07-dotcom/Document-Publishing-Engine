"""Structure and digit diagnostic tests; no actual Microsoft Word required."""
from pathlib import Path
import tempfile
import unittest
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn
from word_numbering_qa import make_probe, inspect_number_tokens

class NumberingQA(unittest.TestCase):
    def test_exact_persian_not_arabic_or_latin(self):
        self.assertTrue(inspect_number_tokens('صفحه ۴ تعداد ۶', 4, 6)['exact_persian'])
        for tokens in ('4 6', '٤ ٦', '۴ 6'):
            r = inspect_number_tokens(tokens, 4, 6)
            self.assertTrue(r['numeric_match']); self.assertFalse(r['exact_persian'])
        self.assertFalse(inspect_number_tokens('۵ ۶', 4, 6)['numeric_match'])
        self.assertFalse(inspect_number_tokens('۴ ۶ ۶', 4, 6)['numeric_match'])

    def test_probe_native_fields_and_sections(self):
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp)/'probe.docx'; make_probe(p); d = Document(p)
            self.assertEqual([s.orientation for s in d.sections], [WD_ORIENT.PORTRAIT, WD_ORIENT.LANDSCAPE, WD_ORIENT.PORTRAIT])
            for sec in d.sections:
                self.assertFalse(sec._sectPr.xpath('./w:pgNumType/@w:start'))
                for story, rtl in ((sec.header, '0'), (sec.footer, '1')):
                    fields = story._element.xpath('.//w:fldSimple')
                    self.assertEqual([f.get(qn('w:instr')).strip() for f in fields], ['PAGE','NUMPAGES'])
                    self.assertTrue(all(f.get(qn('w:fldLock'))=='false' for f in fields))
                    self.assertEqual(story._element.xpath('.//w:fldSimple/w:r/w:rPr/w:rtl/@w:val'), [rtl, rtl])
            self.assertTrue(any('TOC' in t for t in d._element.xpath('.//w:instrText/text()')))
            with self.assertRaises(FileExistsError): make_probe(p)

if __name__=='__main__': unittest.main()
