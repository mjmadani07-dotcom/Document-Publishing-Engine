from pathlib import Path
import json, subprocess, tempfile, sys, unittest
from unittest.mock import patch
from docx import Document
ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT))
import content_gate as gate
import converter

class ContentGate(unittest.TestCase):
    def test_real_original_and_separate_revision(self):
        original=(ROOT/'tests/fixtures/real/e1231-technical-proposal.md').read_text()
        revised=(ROOT/'tests/fixtures/real/e1231-content-review.md').read_text()
        findings=gate.inspect_markdown(original)
        self.assertEqual([(f.rule,f.location) for f in findings if f.severity=='error'], [('C-REF','line 199')])
        self.assertEqual(sum(f.rule=='C-TEMPLATE' for f in findings),3)
        self.assertEqual(gate.inspect_markdown(revised),[])
        # No equation or source graph data changed in the separate editorial revision.
        def math(s):return [s[a:b] for a,b,_ in converter._strict_math_source_spans(s)]
        self.assertEqual(len(math(original)),58)
        self.assertEqual(math(original),math(revised))
        self.assertEqual(original[original.index('```text diagram=process_flow'):original.index('## ۸.')],revised[revised.index('```text diagram=process_flow'):revised.index('## ۸.')])

    def test_legitimate_references_and_empty_form(self):
        s='''# گزارش کنترل

مطابق دستورالعمل سازنده و بند ۵.۴ استاندارد API، فشار بررسی شد.

سامانه Markdown و هوش مصنوعی در مستندسازی استفاده می‌شوند.

نام و نام خانوادگی: ..........

| ردیف | وضعیت | امضاء |
|---|---|---|
| ۱ | [ ] تأیید شد  [ ] تأیید نشد | |

[نام سازمان](https://example.org) و [1] و [NaCl] داده هستند.
'''
        self.assertEqual(gate.inspect_markdown(s),[])

    def test_context_not_broad_bypass(self):
        s='# راهنمای نرم‌افزار\n\nمطابق بند ۵.۴.۱ دستورالعمل نگارش Markdown، جدول تنظیم می‌شود.'
        self.assertTrue(gate.blocked(gate.inspect_markdown(s,'audience')))
        f=gate.inspect_markdown(s,'technical-documentation')
        self.assertEqual([(x.rule,x.severity) for x in f],[('C-REF','review')])
        self.assertTrue(gate.blocked(gate.inspect_markdown(s+'\n\n[نام شرکت]','technical-documentation')))

    def test_placeholders_and_internal_notes_in_table_and_graph(self):
        s='''# گزارش

| عنوان | مقدار |
|---|---|
| واحد | [عنوان واحد را وارد کنید] |

یادداشت نویسنده: این بخش را تغییر بدهید.

```text diagram=process_flow direction=TB
node x: [نام سازمان]
```
'''
        f=gate.inspect_markdown(s)
        self.assertEqual([x.rule for x in f],['C-PLACEHOLDER','C-INTERNAL','C-PLACEHOLDER'])
        self.assertTrue(all(x.severity=='error' for x in f))

    def test_code_example_review_and_html_comment(self):
        s='# نمونه\n\n```text\n[نام سازمان]\n```\n\n<!-- TODO: بررسی منبع -->\n'
        f=gate.inspect_markdown(s)
        self.assertEqual([(x.rule,x.severity) for x in f],[('C-PLACEHOLDER','review'),('C-COMMENT','review')])

    def test_docx_scans_split_runs_and_headers(self):
        with tempfile.TemporaryDirectory() as tmp:
            path=Path(tmp)/'test.docx';d=Document();p=d.add_paragraph();p.add_run('[نام ');p.add_run('شرکت]');d.sections[0].header.paragraphs[0].text='یادداشت نویسنده: تکمیل شود.';d.save(path)
            f=gate.inspect_docx(path)
            self.assertEqual({x.rule for x in f},{'C-PLACEHOLDER','C-INTERNAL'})
            self.assertTrue(any('header' in x.location for x in f))

    def test_blocked_preflight_preserves_existing_docx(self):
        with tempfile.TemporaryDirectory() as tmp:
            base=Path(tmp);src=base/'source.md';out=base/'out.docx';src.write_text('# سند\n\n[نام شرکت]',encoding='utf-8');old=b'previous file sentinel';out.write_bytes(old)
            run=subprocess.run([sys.executable,str(ROOT/'converter.py'),str(src),'--output',str(out),'--strict-content','--no-word-postprocess'],capture_output=True,text=True,encoding='utf-8',errors='replace',timeout=45)
            self.assertEqual(run.returncode,2,run.stderr+run.stdout)
            self.assertEqual(out.read_bytes(),old)
            report=json.loads(out.with_suffix('.content-qa.json').read_text())
            self.assertEqual((report['stage'],report['status']),('source','BLOCKED'))

    def test_postprocess_leakage_does_not_replace_output(self):
        with tempfile.TemporaryDirectory() as tmp:
            base=Path(tmp);src=base/'source.md';out=base/'out.docx';src.write_text('# گزارش\n\nمتن تأیید شده.',encoding='utf-8');old=b'previous file sentinel';out.write_bytes(old)
            def inject(path):
                d=Document(path);d.add_paragraph('یادداشت نویسنده: اصلاح شود.');d.save(path)
            args=['converter.py',str(src),'--output',str(out),'--strict-content','--no-word-postprocess','--profile','technical']
            with patch.object(sys,'argv',args),patch.object(converter,'_patch_docx_persian_sentence_periods',inject):
                self.assertNotEqual(converter.main(),0)
            self.assertEqual(out.read_bytes(),old)
            report=json.loads(out.with_suffix('.content-qa.json').read_text())
            self.assertEqual((report['stage'],report['status']),('postprocess','BLOCKED'))
            self.assertTrue(any(x['rule']=='C-INTERNAL' for x in report['output_findings']))

    def test_clean_word_with_empty_form(self):
        with tempfile.TemporaryDirectory() as tmp:
            base=Path(tmp);src=base/'source.md';out=base/'out.docx';src.write_text('# فرم کنترل\n\n| ردیف | شرح | وضعیت |\n|---|---|---|\n| ۱ | بررسی | [ ] تأیید شد |\n',encoding='utf-8')
            run=subprocess.run([sys.executable,str(ROOT/'converter.py'),str(src),'--output',str(out),'--strict-content','--strict-math','--profile','technical','--no-word-postprocess'],capture_output=True,text=True,encoding='utf-8',errors='replace',timeout=45)
            self.assertEqual(run.returncode,0,run.stderr+run.stdout)
            self.assertTrue(out.exists());report=json.loads(out.with_suffix('.content-qa.json').read_text());self.assertEqual((report['stage'],report['status']),('postprocess','SCREEN_PASS'))
            self.assertEqual(len(Document(out).tables),1)

if __name__=='__main__':unittest.main()
