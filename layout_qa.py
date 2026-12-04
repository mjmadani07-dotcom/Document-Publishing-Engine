"""Optional QA utility: screen rendered PDFs for empty/sparse body areas.
Not a production publishing engine. Requires PyMuPDF and NumPy for QA only.
Manually review flagged pages; margins must match the rendered document.
"""
import argparse, json
from pathlib import Path
import fitz
import numpy as np


def inspect_pdf(path, top_cm=2.4, bottom_cm=2.0, left_cm=2.0, right_cm=2.0):
    report=[]
    pt=72/2.54
    with fitz.open(path) as pdf:
        for i,p in enumerate(pdf):
            body=fitz.Rect(left_cm*pt,top_cm*pt,p.rect.width-right_cm*pt,p.rect.height-bottom_cm*pt)
            if body.is_empty:raise ValueError('Body margins exceed page size')
            px=p.get_pixmap(matrix=fitz.Matrix(1,1),clip=body,colorspace=fitz.csGRAY,alpha=False)
            a=np.frombuffer(px.samples,dtype=np.uint8).reshape(px.height,px.width)
            # Ignore a few stray pixels; include image-only figures and table rules.
            active=(a<220).sum(axis=1)>=max(2,round(px.width*.005))
            indices=np.flatnonzero(active)
            extent=(int(indices[-1])+1)/px.height if len(indices) else 0.
            state='blank_body' if not len(indices) else ('review_sparse' if extent<.55 else 'body_present')
            report.append({'page':i+1,'orientation':'landscape' if p.rect.width>p.rect.height else 'portrait',
                           'body_extent_from_top_pct':round(100*extent,1),'status':state})
    return report

if __name__=='__main__':
    ap=argparse.ArgumentParser(description=__doc__);ap.add_argument('pdf',type=Path);ap.add_argument('--top-cm',type=float,default=2.4);ap.add_argument('--bottom-cm',type=float,default=2.0);ap.add_argument('--left-cm',type=float,default=2.0);ap.add_argument('--right-cm',type=float,default=2.0);ap.add_argument('--output',type=Path)
    a=ap.parse_args();r=inspect_pdf(a.pdf,a.top_cm,a.bottom_cm,a.left_cm,a.right_cm)
    s=json.dumps({'source':str(a.pdf),'scope':'heuristic body occupancy, not visual acceptance','pages':r},indent=2)
    if a.output:a.output.write_text(s+'\n',encoding='utf-8')
    else:print(s)
