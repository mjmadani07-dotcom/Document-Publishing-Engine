"""Preserve technical values and identifiers in ordinary text and Word tables."""
from pathlib import Path
import sys, tempfile, subprocess, unittest
from docx import Document
ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT))
import converter as c

class TextIntegrity(unittest.TestCase):
    def test_date_normalization_requires_context(self):
        for text in ('شناسه P-01-02-2024','مقدار 1/2/2024','نسبت P/1/2/2024','فایل file-1-2-2024.txt','کد 12۳۴'):
            with self.subTest(text=text):self.assertEqual(c.normalize_mixed_text(text),text)
        self.assertEqual(c.normalize_mixed_text('تاریخ ۱۳/۰۹/۱۴۰۵'),'تاریخ ۱۴۰۵/۰۹/۱۳')
        self.assertEqual(c.normalize_persian_date_order('13/09/1405'),'1405/09/13')
        self.assertEqual(c.normalize_persian_date_order('31/99/1405'),'31/99/1405')
        self.assertEqual(c.normalize_persian_date_order('P-01-02-2024'),'P-01-02-2024')

    def test_numeric_and_unit_runs(self):
        samples=('12۳۴','۱۲34','12,345 kg/h','5.6 bar(g)','70 °C','H₂O','E-1231','SAIEXWA0010','۱۲٬۳۴۵')
        for sample in samples:
            with self.subTest(sample=sample):
                rendered=c.normalize_mixed_text(sample)
                self.assertEqual(rendered,sample)
                self.assertEqual(''.join(t for t,_ in c.split_bidi_runs(rendered)).replace('\u200e',''),sample)
        self.assertEqual(len(c.split_bidi_runs('12۳۴')),1)

    def test_real_docx_values(self):
        values=['P-01-02-2024','1/2/2024','12۳۴','12,345 kg/h','5.6 bar(g)','70 °C','H₂O','E-1231','SAIEXWA0010']
        body='# آزمون تمامیت داده\n\n'+ '\n\n'.join('نمونه: '+v+' پایان' for v in values)+'\n\n| مورد | مقدار |\n|---|---|\n'+''.join('| نمونه | '+v+' |\n' for v in values)
        with tempfile.TemporaryDirectory() as td:
            source=Path(td)/'source.md';out=Path(td)/'out.docx';source.write_text(body,encoding='utf-8')
            args=[sys.executable,str(ROOT/'converter.py'),str(source),'--config',str(ROOT/'document_config.json'),'--profile','technical','--no-word-postprocess','--strict-content','--strict-math','--output',str(out)]
            result=subprocess.run(args,cwd=ROOT,capture_output=True,encoding='utf-8',timeout=120)
            self.assertEqual(result.returncode,0,result.stdout+result.stderr)
            doc=Document(out);visible='\n'.join(p.text for p in doc.paragraphs).replace('\u200e','').replace('\u200f','')
            for v in values:self.assertIn(v,visible)
            self.assertEqual([row.cells[1].text.replace('\u200e','').replace('\u200f','') for row in doc.tables[0].rows[1:]],values)

if __name__=='__main__':unittest.main()
