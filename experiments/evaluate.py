from pathlib import Path
import re, json, sys
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from PIL import Image
sys.path.insert(0,str(Path(__file__).resolve().parents[1]))
from experiments.general_svg import render,converter
ROOT=Path(__file__).resolve().parents[1]
real=(ROOT/'tests/fixtures/real/e1231-technical-proposal.md').read_text();m=re.search(r'^```([^\n]*diagram=process_flow[^\n]*)\n(.*?)^```',real,re.M|re.S)
branch='''node a [shape=terminator]: شروع
node b [shape=decision]: نیاز به اصلاح؟
node c: اصلاح مستندات (Review)
node d: ثبت درخواست
node e: کنترل نهایی
node f [shape=terminator]: پایان
edge a -> b
edge b -> c [label="بله"]
edge b -> d [label="خیر"]
edge c -> e
edge d -> e
edge e -> f'''
org='''node a: مدیرعامل
node b: مدیر عملیات
node c: مدیر مالی
node d: کارشناس فرآیند
node e: کارشناس تعمیرات
node f: کارشناس حسابداری
edge a -> b
edge a -> c
edge b -> d
edge b -> e
edge c -> f'''
concept='''node a: اطلاعات ورودی (Input)
node b: ارزیابی کیفیت
node c: خروجی نهایی
node d: بازخورد کاربر
edge a -> b
edge b -> c
edge c -> d
edge d -> b [label="بازبینی"; style=dashed]'''
fixtures={'e1231':(m[2],m[1]),'branch-tb':(branch,'text diagram=process_flow direction=TB'),'branch-lr':(branch,'text diagram=process_flow direction=LR'),'cycle':(branch.replace('edge c -> e','edge c -> b [label="بازگشت"]'),'text diagram=process_flow direction=TB'),'org':(org,'text diagram=organization_chart direction=TB'),'concept':(concept,'text diagram=conceptual_model direction=LR')}
# Fail fast on a structural or visual-bounds failure; do not mark a skipped case as accepted.
for name,(body,info) in fixtures.items():
    spec,error=converter._parse_declared_diagram(body.splitlines(),info)
    if error:raise ValueError(error)
    result=render(spec,ROOT/'output'/name)
    expected=(len(spec['nodes']),len(spec['edges']),sum(bool(e['label']) for e in spec['edges']))
    if tuple(result[k] for k in ('nodes','edges','labels'))!=expected:
        raise ValueError(f'{name}: topology mismatch')
    print(name,result,flush=True)

# QA gallery only. The existing production converter is not modified.
doc=Document();sec=doc.sections[0]
sec.page_width=Inches(8.27);sec.page_height=Inches(11.69)
sec.left_margin=sec.right_margin=sec.top_margin=sec.bottom_margin=Inches(.85)
results=[]
titles=['E-1231','Vertical branch and merge','Horizontal branch and merge','Process with feedback','Organization chart','Conceptual model']
for i,(name,title) in enumerate(zip(fixtures,titles)):
    if i:doc.add_page_break()
    p=doc.add_paragraph(title);p.alignment=WD_ALIGN_PARAGRAPH.CENTER;p.runs[0].bold=True;p.runs[0].font.size=Pt(12)
    p=doc.add_paragraph();p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    image=ROOT/'output'/name/'flow.png'
    with Image.open(image) as im:w,h=im.size
    scale=min(1.,6.57/(w/350),8.0/(h/350))
    mode=json.loads((image.parent/'audit.json').read_text())['mode']
    base_font=15*72/96 if mode=='compact_svg' else 10
    if base_font*scale<8:raise ValueError(f'{name}: nominal print text below 8 pt')
    p.add_run().add_picture(str(image),width=Inches(w/350*scale),height=Inches(h/350*scale))
    results.append({'fixture':name,'width_in':round(w/350*scale,3),'height_in':round(h/350*scale,3),'nominal_min_font_pt':round(base_font*scale,2),'effective_dpi':round(350/scale)})
    doc.add_paragraph('Design preview / experimental — structural checks passed; visual acceptance pending.')
    print(results[-1])
doc.save(ROOT/'diagram-gallery-preview.docx')
(ROOT/'gallery-fit.json').write_text(json.dumps(results,indent=2))
