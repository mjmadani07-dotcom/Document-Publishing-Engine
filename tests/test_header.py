"""Structural header checks, with synthetic logos; actual Word rendering is separate."""
from pathlib import Path
import sys, tempfile, json, unittest, warnings
from docx import Document
from docx.oxml.ns import qn
from docx.enum.section import WD_SECTION, WD_ORIENT
from docx.shared import Cm
from PIL import Image
ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import converter as c

class HeaderRegression(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory(); self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)
        cfg = json.loads((ROOT/'document_config.json').read_text(encoding='utf-8'))
        cfg['profiles']['technical']['header']['enabled'] = True
        self.config = self.root/'config.json'
        self.config.write_text(json.dumps(cfg), encoding='utf-8')
        c.set_document_profile('technical', self.config)
        self.addCleanup(c.set_document_profile, 'technical', ROOT/'document_config.json')
        for name in ('one','two'):
            Image.new('RGB',(240,110),'#336699').save(self.root/f'{name}.png')
        self.title = 'پیشنهاد فنی بررسی مبدل E-1231 و گزارش کامل نتایج'
        c.CURRENT_DOCUMENT_METADATA = {'code':'PRG-E-1231-TECH-01','revision':'۰۲'}

    def build(self, employer=None, contractor=None):
        c.LOGO_Employer=employer; c.LOGO_Contractor=contractor
        d=Document(); c.configure_document(d)
        c.build_header(d.sections[0], self.title, '۱۴۰۵/۰۹/۱۳', '')
        return d

    def test_valid_logo_count_and_widths(self):
        for employer, contractor, count in [(None,None,0),(self.root/'one.png',None,1),(self.root/'one.png',self.root/'two.png',2)]:
            with self.subTest(count=count):
                d=self.build(employer,contractor); h=d.sections[0].header
                self.assertEqual(len(h.tables),1)
                self.assertEqual(len(h.tables[0].columns),1+count)
                self.assertEqual(len(h._element.xpath('.//w:drawing')),count)
                self.assertEqual(h._element.xpath('.//w:fldSimple/@w:instr'),[' PAGE ',' NUMPAGES '])
                self.assertTrue(all(f.get(qn('w:fldLock'))=='false' for f in h._element.xpath('.//w:fldSimple')))
                self.assertIn('PRG-E-1231-TECH-01',''.join(h._element.xpath('.//w:t/text()')))
                for image in h._element.xpath('.//wp:inline/wp:extent'):
                    self.assertLessEqual(int(image.get('cx')),int(.71*914400))

    def test_invalid_images_do_not_reserve_column(self):
        bad=self.root/'corrupt.png';bad.write_text('not image')
        with warnings.catch_warnings(record=True) as caught:
            warnings.simplefilter('always');d=self.build(bad,self.root/'missing.png')
        self.assertEqual(len(d.sections[0].header.tables[0].columns),1)
        self.assertEqual(len(caught),2)

    def test_short_title_is_opt_in_and_rebuild_idempotent(self):
        d=self.build();h=d.sections[0].header
        norm=lambda x: ''.join(x.replace('\u200e','').replace('\u200f','').split())
        self.assertIn(norm(self.title),norm(''.join(h._element.xpath('.//w:t/text()'))))
        c.DOCUMENT_SETTINGS['header']['short_title']='عنوان کوتاه مصوب'
        c.build_header(d.sections[0],self.title,'','')
        self.assertEqual(len(h.tables),1)
        text=norm(''.join(h._element.xpath('.//w:t/text()')))
        self.assertIn(norm('عنوان کوتاه مصوب'),text);self.assertNotIn(norm(self.title),text)

    def test_mixed_orientation_native_fields(self):
        d=self.build();d.add_paragraph('Body 5.6 bar(g) E-1231');s=d.add_section(WD_SECTION.NEW_PAGE)
        s.orientation=WD_ORIENT.LANDSCAPE;s.page_width=Cm(29.7);s.page_height=Cm(21)
        c.build_header(s,self.title,'','');d.add_paragraph('Second section')
        for sec in d.sections:
            self.assertEqual(sec.header._element.xpath('.//w:fldSimple/@w:instr'),[' PAGE ',' NUMPAGES '])
            width=sum(col.width for col in sec.header.tables[0].columns)
            self.assertLess(abs(width-(sec.page_width-sec.left_margin-sec.right_margin)),1000)
        self.assertIn('5.6 bar(g) E-1231',' '.join(p.text for p in d.paragraphs))

    def test_tender_identity_and_footer(self):
        c.set_document_profile('tender', ROOT/'document_config.json')
        c.LOGO_Employer=c.LOGO_Contractor=None
        d=Document();c.configure_document(d);s=d.sections[0]
        c.build_header(s,self.title,'۱۴۰۵/۰۹/۱۳','');c.build_footer(s)
        self.assertIn('PRG-E-1231-TECH-01',''.join(s.header._element.xpath('.//w:t/text()')))
        self.assertEqual(len(s.header.tables[0].columns),1)
        self.assertEqual(s.header._element.xpath('.//w:fldSimple/@w:instr'),[])
        self.assertEqual(s.footer._element.xpath('.//w:fldSimple/@w:instr'),[' PAGE ',' NUMPAGES '])

if __name__=='__main__':unittest.main()
