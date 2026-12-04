"""Built-in profile parity, partial override and configuration diagnostics."""
from pathlib import Path
import json, tempfile, unittest, sys
from unittest.mock import patch
ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT))
import converter as c

class Profiles(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory();self.addCleanup(self.tmp.cleanup)
        self.root=Path(self.tmp.name)
        self.addCleanup(c.set_document_profile,'general',ROOT/'document_config.json')
    def config(self,raw):
        p=self.root/'config.json';p.write_text(json.dumps(raw),encoding='utf-8');return p
    def test_builtin_parity(self):
        for name in ('general','technical','formal','academic','tender'):
            with self.subTest(name=name):
                c.set_document_profile(name,ROOT/'document_config.json')
                expected=c.DOCUMENT_SETTINGS
                with patch.object(c,'DEFAULT_CONFIG_PATH',self.root/'missing.json'):
                    c.set_document_profile(name)
                    self.assertEqual(c.DOCUMENT_SETTINGS,expected)
    def test_partial_override_inherits_tender(self):
        p=self.config({'config_version':1,'default_profile':'tender','profiles':{'tender':{'fonts':{'body_size_pt':12},'cover':{'enabled':False}}}})
        c.set_document_profile(None,p)
        self.assertEqual(c.ACTIVE_DOCUMENT_PROFILE,'tender');self.assertEqual(c.BODY_FONT_SIZE,12)
        self.assertTrue(c.TOC_ENABLED);self.assertTrue(c.HEADER_ENABLED);self.assertFalse(c.COVER_ENABLED)
    def test_alias_and_explicit_selection(self):
        p=self.config({'default_profile':'academic'})
        c.set_document_profile('standard',p);self.assertEqual(c.ACTIVE_PROFILE_NAME,'general')
        c.set_document_profile(None,p);self.assertEqual(c.ACTIVE_PROFILE_NAME,'academic');self.assertEqual(c.BODY_FONT_SIZE,12)
    def test_reject_invalid_config_envelope(self):
        for raw in ([], {'config_version':99}, {'profiles':[]}, {'default_profile':123}, {'profiles':{'technical':None}}):
            with self.subTest(raw=raw):
                with self.assertRaises(ValueError):c.set_document_profile('technical',self.config(raw))
if __name__=='__main__':unittest.main()
