"""Structural layout regressions; PDF inspection remains a separate QA step."""
from pathlib import Path
import sys, tempfile, subprocess, unittest
from docx import Document
from docx.oxml.ns import qn
ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT))
import converter

class LayoutRegression(unittest.TestCase):
    def convert(self,source):
        tmp=tempfile.TemporaryDirectory();self.addCleanup(tmp.cleanup)
        folder=Path(tmp.name); path=folder/'source.md'; path.write_text(source,encoding='utf-8'); out=folder/'out.docx'
        run=subprocess.run([sys.executable,str(ROOT/'converter.py'),str(path),'--config',str(ROOT/'document_config.json'),'--profile','technical','--strict-math','--no-word-postprocess','--output',str(out)],capture_output=True,encoding='utf-8',errors='replace',timeout=90)
        self.assertEqual(run.returncode,0,run.stdout+run.stderr)
        return Document(out)

    def wide(self,body):
        return '| '+ ' | '.join('Column '+str(i) for i in range(8))+' |\n| '+' | '.join(['---']*8)+' |\n| '+' | '.join(body)+' |\n'

    def test_terminal_landscape_has_no_empty_portrait_section(self):
        d=self.convert('# Report\n\n'+('Prior portrait content. '*60)+'\n\n## Measurements\n\n**Table 1 — Measurements**\n\n'+self.wide(['data']*8))
        self.assertEqual(len(d.sections),2)
        self.assertGreater(d.sections[-1].page_width,d.sections[-1].page_height)
        self.assertEqual(len(d.tables),1)

    def test_landscape_followed_by_text_restores_portrait(self):
        d=self.convert('# Report\n\n'+('Prior portrait content. '*60)+'\n\n## Measurements\n\n**Table 1 — Measurements**\n\n'+self.wide(['data']*8)+'\n## Follow up\n\nAdditional text.\n')
        self.assertEqual(len(d.sections),3)
        self.assertLess(d.sections[-1].page_width,d.sections[-1].page_height)
        self.assertTrue(any('Additional text' in p.text for p in d.paragraphs))

    def test_blank_wide_form_stays_portrait_with_writing_room(self):
        d=self.convert('# Logsheet\n\n**Table 1 — Form**\n\n'+self.wide(['']*8))
        self.assertEqual(len(d.sections),1)
        self.assertLess(d.sections[0].page_width,d.sections[0].page_height)
        self.assertGreaterEqual(d.tables[0].rows[1].height.inches,.299)
        self.assertEqual(len(d.tables[0].columns),8)

    def test_short_checklist_and_unrelated_preceding_prose(self):
        d=self.convert('# Report\n\nUnrelated text.\n\n- independent list item\n\n## Inspection\n\nShort introduction.\n\n**Table 1 — Checklist**\n\n| No | Description | Status | Remarks |\n|---|---|---|---|\n| 1 | Verify equipment and records | [ ] OK | |\n| 2 | Check pressure | [ ] OK | |\n')
        for p in d.paragraphs:
            if 'independent list item' in p.text:
                self.assertIsNot(p.paragraph_format.keep_with_next,True)
        t=d.tables[0];self.assertTrue(all(c.paragraphs[0].paragraph_format.keep_with_next for c in t.rows[1].cells))
        self.assertNotEqual(t.columns[0].width,t.columns[1].width)
        self.assertTrue(t.rows[0]._tr.xpath('./w:trPr/w:tblHeader'))

    def test_long_checklist_not_atomic(self):
        rows=''.join(f'| {i} | verify item {i} | [ ] OK |\n' for i in range(1,21))
        d=self.convert('# Report\n\n| No | Description | Status |\n|---|---|---|\n'+rows)
        self.assertIsNot(d.tables[0].rows[1].cells[0].paragraphs[0].paragraph_format.keep_with_next,True)

if __name__=='__main__':unittest.main()
