"""Optional QA: render 3 native-page-field formats without modifying global settings.
The expected observation in LibreOffice is Latin numerals; this is a probe, not a passing acceptance test.
"""
from pathlib import Path
import argparse, json, shutil, subprocess, tempfile
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


def make_probe(path, fmt):
    doc=Document();section=doc.sections[0]
    pg=OxmlElement('w:pgNumType');pg.set(qn('w:fmt'),fmt)
    if fmt=='custom':pg.set(qn('w:format'),'۰۱۲۳۴۵۶۷۸۹')
    section._sectPr.insert_element_before(pg,'w:cols','w:docGrid')
    footer=section.footer.paragraphs[0]
    footer._p.get_or_add_pPr().append(OxmlElement('w:bidi'))
    for name in ('PAGE','NUMPAGES'):
        footer.add_run('صفحه ')
        field=OxmlElement('w:fldSimple');field.set(qn('w:instr'),' '+name+' ')
        field.set(qn('w:dirty'),'true');field.set(qn('w:fldLock'),'false')
        run=OxmlElement('w:r');rp=OxmlElement('w:rPr');rp.append(OxmlElement('w:rtl'))
        lang=OxmlElement('w:lang');lang.set(qn('w:val'),'fa-IR');lang.set(qn('w:bidi'),'fa-IR');rp.append(lang)
        run.append(rp);text=OxmlElement('w:t');text.text='۱';run.append(text);field.append(run);footer._p.append(field)
    for i in range(3):
        if i:doc.add_page_break()
        doc.add_paragraph('Test 123 E-1231 5.6 bar(g)')
    doc.save(path)


def main():
    ap=argparse.ArgumentParser(description=__doc__);ap.add_argument('output',type=Path);args=ap.parse_args()
    root=args.output.resolve();root.mkdir(parents=True,exist_ok=True)
    docs=[]
    for fmt in ('decimal','hindiNumbers','custom'):
        path=root/f'{fmt}.docx';make_probe(path,fmt);docs.append(path)
    office=shutil.which('libreoffice') or shutil.which('soffice')
    if not office:raise RuntimeError('LibreOffice unavailable; generated DOCX probes can be opened in Word')
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run([office,'-env:UserInstallation='+Path(tmp).as_uri(),'--headless','--convert-to','pdf','--outdir',str(root),*map(str,docs)],check=True,timeout=60)
    import fitz
    report={}
    for path in docs:
        with fitz.open(path.with_suffix('.pdf')) as pdf:
            report[path.stem]=[p.get_text(clip=fitz.Rect(0,p.rect.height-72,p.rect.width,p.rect.height)).strip() for p in pdf]
    (root/'page-number-probe.json').write_text(json.dumps(report,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
    print(json.dumps(report,ensure_ascii=False,indent=2))

if __name__=='__main__':main()
