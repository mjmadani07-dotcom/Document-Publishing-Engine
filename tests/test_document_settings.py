"""Nested JSON and optional front matter regressions (offline)."""
from pathlib import Path
import json, tempfile, subprocess, sys, unittest
from zipfile import ZipFile
from docx import Document
ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT))
import converter as c
from document_settings import split_front_matter

META='''---
title: گزارش آزمایشی
short_title: گزارش کوتاه
code: SAMPLE-001
revision: 002
date: 1405/09/13
language: fa-IR
document_type: technical_report
---
# گزارش آزمایشی

## ۱. هدف

مقدار آزمایشی 5.6 bar(g) و شناسه E-1231.
'''

class DocumentSettings(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory();self.addCleanup(self.tmp.cleanup)
        self.root=Path(self.tmp.name)
        self.addCleanup(c.set_document_profile,'general',ROOT/'document_config.json')
    def config(self,raw):
        p=self.root/'config.json';p.write_text(json.dumps(raw),encoding='utf-8');return p
    def test_nested_config_rejections(self):
        for override in ({'header':{'enabled':'false'}}, {'fonts':{'body_size_pt':-1}}, {'theme':{'navy':'#123456'}}, {'page':{'margins_cm':{'top':15,'bottom':15}}}, {'fonts':{'body_size_pt':float('nan')}}, {'heading_styles':{'8':{}}}, {'header':{'enabeld':True}}, {'branding':{'employer_logo':12}}):
            with self.subTest(override=override),self.assertRaises(ValueError):
                c.set_document_profile('general',self.config({'profiles':{'general':override}}))
    def test_duplicate_json_key(self):
        p=self.root/'duplicate.json';p.write_text('{"profiles":{}, "profiles":{}}')
        with self.assertRaisesRegex(ValueError,'duplicate JSON key'):c.set_document_profile('general',p)
    def test_legacy_and_delimiters(self):
        for source in ('# عنوان\n\n---\n\nمتن\n','---\n# عنوان\n\nNote: text\n---\n','---\nمتن عادی\n'):
            self.assertEqual(c.prepare_document_source(source),(source,{}))
    def test_structured_values_and_conflicts(self):
        body,meta=c.prepare_document_source(META)
        self.assertEqual(meta['revision'],'002');self.assertEqual(meta['code'],'SAMPLE-001')
        self.assertIn('**ویرایش:** 002',body);self.assertNotIn('document_type:',body)
        for source in (META.replace('# گزارش آزمایشی','# عنوان متفاوت'),META.replace('## ۱. هدف','**کد سند:** OTHER\n\n## ۱. هدف'),META.replace('revision: 002','revision: 002\nrevision: 003'),META.replace('revision: 002','revision: [002]'),META.replace('language: fa-IR','language: invalid'),META.replace('technical_report','invalid'),META.replace('---\n#','\n#'), META.replace('code: SAMPLE-001','unknown_key: 001')):
            with self.subTest(source=source),self.assertRaises(ValueError):c.prepare_document_source(source)
    def test_matching_legacy_identity_not_duplicated(self):
        body,meta=c.prepare_document_source(META.replace('## ۱. هدف','**کد سند:** SAMPLE-001\n\n## ۱. هدف'))
        self.assertEqual(body.count('SAMPLE-001'),1)
    def test_title_synthesized(self):
        body,meta=c.prepare_document_source(META.replace('# گزارش آزمایشی\n',''))
        self.assertIn('# گزارش آزمایشی\n',body)
    def cli(self,source,profile=None,config=None):
        p=self.root/'source.md';p.write_text(source,encoding='utf-8');out=self.root/'output.docx'
        if out.exists():out.unlink()
        args=[sys.executable,str(ROOT/'converter.py'),str(p),'--output',str(out),'--strict-math','--strict-content','--no-word-postprocess']
        if profile:args+=['--profile',profile]
        if config:args+=['--config',str(config)]
        run=subprocess.run(args,capture_output=True,text=True,encoding='utf-8',timeout=120)
        return run,out
    def test_type_independent_of_profile_and_cli_precedence(self):
        cfg=self.config({'default_profile':'formal','profiles':{'formal':{'header':{'enabled':True,'short_title':'JSON title'}}}})
        for profile,name in ((None,'formal'),('technical','technical'),('tender','tender')):
            with self.subTest(profile=profile):
                run,out=self.cli(META,profile,cfg);self.assertEqual(run.returncode,0,run.stdout+run.stderr)
                doc=Document(out);self.assertIn(f'Profile={name}',doc.core_properties.keywords)
                self.assertIn('DocumentType=technical_report',doc.core_properties.keywords);self.assertEqual(doc.core_properties.language,'fa-IR')
                with ZipFile(out) as z:
                    xml=z.read('word/document.xml').decode();self.assertNotIn('document_type:',xml);self.assertIn('SAMPLE-001',xml);self.assertIn('002',xml)
                    if name=='formal':
                        h=''.join(z.read(n).decode() for n in z.namelist() if n.startswith('word/header') and n.endswith('.xml'));self.assertIn('گزارش کوتاه',h);self.assertNotIn('JSON title',h)
    def test_tender_without_cover_preserves_title_identity(self):
        cfg=self.config({'profiles':{'tender':{'cover':{'enabled':False},'toc':{'enabled':False}}}})
        run,out=self.cli(META,'tender',cfg);self.assertEqual(run.returncode,0,run.stdout+run.stderr)
        doc=Document(out);self.assertIn('گزارش آزمایشی',' '.join(p.text for p in doc.paragraphs));self.assertIn('SAMPLE-001',' '.join(p.text for p in doc.paragraphs))
    def test_metadata_leakage_and_conflict_stop_publication(self):
        for source in (META.replace('short_title: گزارش کوتاه','short_title: "{{short_title}}"'),META.replace('revision: 002','revision: 002\nrevision: 003')):
            run,out=self.cli(source,'general');self.assertNotEqual(run.returncode,0,run.stdout);self.assertFalse(out.exists())

if __name__=='__main__':unittest.main()
