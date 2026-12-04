"""Opt-in end-to-end synthetic long-document QA (local LibreOffice; not Word certification)."""
from pathlib import Path
from collections import Counter
from zipfile import ZipFile
import argparse, json, re, shutil, subprocess, sys, time
from lxml import etree
import fitz
ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT))
from long_fixture import make
from layout_qa import inspect_pdf
W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
M = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
NS = {'w': W, 'm': M}


def require(condition, message):
    if not condition:
        raise RuntimeError(message)


def run(folder, count=120):
    folder = Path(folder).resolve()
    folder.mkdir(parents=True,exist_ok=True)
    source=folder/'long.md'; output=folder/'long.docx'; pdf=folder/'long.pdf'
    source.write_text(make(count),encoding='utf-8')
    start=time.monotonic()
    subprocess.run([sys.executable,str(ROOT/'converter.py'),str(source),'--config',str(ROOT/'document_config.json'),'--profile','technical','--strict-math','--strict-content','--no-word-postprocess','--output',str(output)],cwd=ROOT,check=True,timeout=300)
    elapsed=round(time.monotonic()-start,2)
    expected=[f'TEST-{i:03d}-{j:02d}' for i in range(1,count+1) for j in range(1,5)]
    with ZipFile(output) as z: root=etree.fromstring(z.read('word/document.xml'))
    text=''.join(root.xpath('.//w:t/text()',namespaces=NS))
    ids=re.findall(r'TEST-\d{3}-\d{2}',text)
    require(ids==expected,'DOCX identifier sequence differs')
    tables=root.xpath('.//w:body/w:tbl',namespaces=NS)
    require(len(tables)==count and all(len(t.xpath('./w:tr',namespaces=NS))==5 for t in tables),'Table/row count mismatch')
    require(all(t.xpath('./w:tr[1]/w:trPr/w:tblHeader',namespaces=NS) for t in tables),'Missing repeated header')
    maths=len(root.xpath('.//m:oMath',namespaces=NS));require(maths==count//10,'Equation count mismatch')
    office=shutil.which('libreoffice') or shutil.which('soffice')
    require(office,'LibreOffice required for optional visual QA; do not treat as passed')
    if pdf.exists(): pdf.unlink()
    subprocess.run([office,'-env:UserInstallation='+ (folder/'lo-profile').as_uri(),'--headless','--convert-to','pdf','--outdir',str(folder),str(output)],check=True,timeout=180)
    require(pdf.exists(),'No rendered PDF')
    with fitz.open(pdf) as doc:
        page_count=len(doc); pdfids=re.findall(r'TEST-\d{3}-\d{2}','\n'.join(p.get_text() for p in doc))
    require(Counter(pdfids)==Counter(expected),'PDF identifier multiset differs')
    page_report=inspect_pdf(pdf);flags=[p for p in page_report if p['status']!='body_present']
    result={'sections':count,'pages':page_count,'elapsed_conversion_seconds':elapsed,'tables':len(tables),'rows_per_table':5,'equations':maths,'docx_identifiers':len(ids),'pdf_identifiers':len(pdfids),'min_body_extent_pct':min(p['body_extent_from_top_pct'] for p in page_report),'flags':flags,'visual_acceptance':'manual review required; no Word certification'}
    (folder/'long-report.json').write_text(json.dumps(result,indent=2)+'\n',encoding='utf-8')
    print(json.dumps(result,indent=2))
    if count==120:require(80<=page_count<=100,'Fixture fell outside target page range; inspect pagination')
    require(not any(p['status']=='blank_body' for p in flags),'Blank body pages require review')
    return result

if __name__=='__main__':
    p=argparse.ArgumentParser(description=__doc__);p.add_argument('folder',type=Path);p.add_argument('--sections',type=int,default=120);a=p.parse_args();run(a.folder,a.sections)
