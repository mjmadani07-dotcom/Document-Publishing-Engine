"""Authoring scaffold rejection and filled template smoke tests."""
from pathlib import Path
import subprocess, sys, tempfile, unittest
from docx import Document
ROOT=Path(__file__).resolve().parents[1]
class Templates(unittest.TestCase):
    def test_scaffolds_blocked_and_filled_examples_convert(self):
        types={'sop':'sop','technical-report':'technical_report','technical-proposal':'technical_proposal','training-guide':'training_guide'}
        with tempfile.TemporaryDirectory() as tmp:
            for name,kind in types.items():
                for filled in (False,True):
                    with self.subTest(name=name,filled=filled):
                        source=(ROOT/'tests/fixtures/templates' if filled else ROOT/'templates')/(name+'.md')
                        out=Path(tmp)/(name+str(filled)+'.docx')
                        run=subprocess.run([sys.executable,str(ROOT/'converter.py'),str(source),'--output',str(out),'--profile','technical','--strict-content','--strict-math','--no-word-postprocess'],capture_output=True,text=True,encoding='utf-8',timeout=120)
                        self.assertEqual(run.returncode==0,filled,run.stdout+run.stderr)
                        self.assertEqual(out.exists(),filled)
                        if filled:
                            d=Document(out)
                            self.assertIn('DocumentType='+kind,d.core_properties.keywords)
                            self.assertTrue(d.tables)
                            self.assertNotIn('{{',' '.join(p.text for p in d.paragraphs))
if __name__=='__main__':unittest.main()
