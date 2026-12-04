"""General ungrouped diagram design trial: Graphviz layout + SVG + Inkscape.
No production dependency or converter changes. Reject unsupported semantics.
"""
from collections import Counter
from pathlib import Path
import argparse, json, re, shutil, subprocess, sys, tempfile
import xml.etree.ElementTree as ET
from PIL import Image
ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import graphviz_backend as g
import converter
from experiments.diagram_design import svg_chain, audit_svg

SVG = 'http://www.w3.org/2000/svg'
ET.register_namespace('', SVG)
TYPES = {'process_flow', 'organization_chart', 'hierarchy', 'conceptual_model'}
COLORS = {'decision': ('#FFF5DB','#B19254'), 'terminator': ('#E7F2EC','#67907B')}

def add(parent, tag, **attrs):
    return ET.SubElement(parent, '{'+SVG+'}'+tag, {k.replace('_','-'):str(v) for k,v in attrs.items()})


def plan(spec, font):
    if spec['type'] not in TYPES or spec['direction'] not in {'TB','LR'}:
        raise ValueError('unsupported graph type or direction')
    if spec['groups'] or spec['lanes'] or spec['notes']:
        raise ValueError('group/lane/note semantics not supported in this trial')
    nodes, edges = spec['nodes'], spec['edges']
    if not nodes or len(nodes)>60 or len(edges)>150:
        raise ValueError('graph exceeds trial limits')
    if any(n['shape'] not in ('process','decision','terminator') or n['attrs'] or n['rank'] is not None for n in nodes):
        raise ValueError('unsupported node shape/rank/attribute')
    if any(e['kind']!='directed' or e['style'] not in g.STYLES or e['attrs'] for e in edges):
        raise ValueError('unsupported edge semantics')
    ids = {n['id']:f'n{i}' for i,n in enumerate(nodes)}
    if len(ids)!=len(nodes): raise ValueError('duplicate node ID')
    if any(e['source'] not in ids or e['target'] not in ids for e in edges): raise ValueError('unknown endpoint')
    duplicates={k for k,v in Counter(n['label'] for n in nodes).items() if v>1}
    q=g._quoted
    horizontal=spec['direction']=='LR'
    gap='0.25' if horizontal else '0.43'
    minwidth='0.92' if horizontal else '1.7'
    routing='polyline' if any(e['label'] for e in edges) else 'ortho'
    lines=['digraph DPE {',f'graph [rankdir={spec["direction"]}, nodesep="0.27", ranksep="{gap}", splines={routing}, outputorder=edgesfirst];',
           f'node [fontname={q(font)}, fontsize=11, margin="0.13,0.10", height="0.47", width="{minwidth}", style=filled];',
           f'edge [fontname={q(font)}, fontsize=10, arrowsize=0.7];']
    en, ee = {}, {}
    for i,n in enumerate(nodes):
        label=n['label']+(f'\n[{n["id"]}]' if n['label'] in duplicates else '')
        shape=g.SHAPES[n['shape']]
        label=g._wrap(label,(14 if horizontal else 20) if n['shape']=='decision' else (16 if horizontal else 29))
        ident=f'dpe_n{i}'; name=ids[n['id']]
        lines.append(f'{name} [id="{ident}",shape={shape},label={q(label)}];')
        en[ident]=(name,label,shape)
    for i,e in enumerate(edges):
        ident=f'dpe_e{i}';a,b=ids[e['source']],ids[e['target']];label=g._wrap(e['label'],22)
        lines.append(f'{a} -> {b} [id="{ident}",label={q(label)},style={e["style"]}];')
        ee[ident]=(a,b,label,e['style'])
    lines.append('}')
    dot=shutil.which('dot')
    if not dot: raise RuntimeError('Graphviz dot not available')
    # First layout measures the actual node geometry. Apply one common minimum
    # width to process cards in the same graph, without forcing clipped text.
    raw='\n'.join(lines)
    first=json.loads(g._run(dot,raw,'json'))
    common=max((float(n['width']) for n in first['objects'] if n['shape']=='box'),default=1.7)
    common=min(common,1.35 if horizontal else 3.2)
    for i,n in enumerate(nodes):
        if n['shape']=='process':
            prefix=f'{ids[n["id"]]} [id='
            lines=[line[:-2]+f',width="{common:.4f}"];' if line.startswith(prefix) else line for line in lines]
    result=json.loads(g._run(dot,'\n'.join(lines),'json'))
    counts=g.audit_layout(result,en,ee)
    return result, counts


def layout_svg(spec,font):
    layout,counts=plan(spec,font)
    x0,y0,x1,y1=map(float,layout['bb'].split(',')); pad=12
    w,h=x1-x0+2*pad,y1-y0+2*pad
    root=ET.Element('{'+SVG+'}svg',{'width':f'{w}pt','height':f'{h}pt','viewBox':f'0 0 {w} {h}'})
    add(root,'rect',width=w,height=h,fill='white')
    def xy(p):return p[0]-x0+pad,y1-p[1]+pad
    def pts(points):return ' '.join(f'{x:.3f},{y:.3f}' for x,y in map(xy,points))
    def text(parent,items,prefix,fill='#20354A'):
        size=11; k=0
        for item in items:
            if item['op']=='F':size=item['size']
            if item['op']!='T':continue
            x,y=xy(item['pt']);t=add(parent,'text',id=f'{prefix}-{k}',x=x,y=y,font_family=font,font_size=size,fill=fill,text_anchor={'c':'middle','l':'start','r':'end'}[item['align']],direction='rtl' if re.search('[\u0600-\u06ff]',item['text']) else 'ltr');t.text=item['text'];k+=1
    # Use Graphviz's exact routed geometry, not inferred connections.
    for e in layout.get('edges',[]):
        i=int(e['id'][5:]);src=spec['edges'][i];group=add(root,'g',id=f'edge-{i}',data_source=src['source'],data_target=src['target'],data_style=src['style'])
        for item in e['_draw_']:
            if item['op'] not in ('b','B','L'):continue
            points=list(map(xy,item['points'])); d=f'M{points[0][0]:.3f},{points[0][1]:.3f}'
            if item['op']=='L':d+=''.join(f'L{x:.3f},{y:.3f}' for x,y in points[1:])
            else:
                if (len(points)-1)%3:raise ValueError('unexpected spline geometry')
                for j in range(1,len(points),3):d+='C'+' '.join(f'{x:.3f},{y:.3f}' for x,y in points[j:j+3])
            attrs={'stroke_dasharray':'5 3'} if src['style']=='dashed' else ({'stroke_dasharray':'1 3'} if src['style']=='dotted' else {})
            add(group,'path',d=d,stroke='#536C82',stroke_width=1.8 if src['style']=='bold' else 1.15,fill='none',**attrs)
        arrows=[a for a in e['_hdraw_'] if a['op']=='P']
        if not arrows:raise ValueError('missing arrow polygon')
        for a in arrows:add(group,'polygon',points=pts(a['points']),fill='#536C82',data_arrow='true')
        text(group,e.get('_ldraw_',[]),f'edge-{i}-text')
    for obj in layout['objects']:
        i=int(obj['id'][5:]);n=spec['nodes'][i];shape=n['shape'];group=add(root,'g',id=f'node-{i}',data_node=n['id'],data_shape=shape)
        x,y=xy(list(map(float,obj['pos'].split(','))));nw,nh=float(obj['width'])*72,float(obj['height'])*72
        fill,stroke=COLORS.get(shape,('#F0F5F9','#90A8BC'))
        common=dict(id=f'node-{i}-shape',fill=fill,stroke=stroke,stroke_width=1)
        if shape=='decision':add(group,'polygon',points=f'{x},{y-nh/2} {x+nw/2},{y} {x},{y+nh/2} {x-nw/2},{y}',**common)
        elif shape=='terminator':add(group,'ellipse',cx=x,cy=y,rx=nw/2,ry=nh/2,**common)
        else:add(group,'rect',x=x-nw/2,y=y-nh/2,width=nw,height=nh,rx=4,**common)
        text(group,obj.get('_ldraw_',[]),f'node-{i}-text')
    return root,counts


def audit(spec,root,path):
    ns={'s':SVG};groups=root.findall('s:g',ns)
    norm=lambda s:''.join(s.replace('\u200f','').split())
    duplicate={k for k,v in Counter(n['label'] for n in spec['nodes']).items() if v>1}
    actual={x.get('data-node'):(x.get('data-shape'),norm(''.join(t.text or '' for t in x.findall('s:text',ns)))) for x in groups if x.get('data-node')}
    expected={n['id']:(n['shape'],norm(n['label']+(f'[{n["id"]}]' if n['label'] in duplicate else ''))) for n in spec['nodes']}
    if actual!=expected:raise ValueError('node text or shape mismatch')
    ae=Counter((x.get('data-source'),x.get('data-target'),norm(''.join(t.text or '' for t in x.findall('s:text',ns))),x.get('data-style')) for x in groups if x.get('data-source'))
    ee=Counter((e['source'],e['target'],norm(e['label']),e['style']) for e in spec['edges'])
    if ae!=ee:raise ValueError('edge text, style or endpoint mismatch')
    run=subprocess.run(['inkscape',str(path),'--query-all'],capture_output=True,text=True,check=True,timeout=30)
    bounds={s[0]:list(map(float,s[1:])) for line in run.stdout.splitlines() if len(s:=line.split(','))==5}
    shapes={x.get('id'):bounds[x.get('id')+'-shape'] for x in groups if x.get('data-node')}
    count=0
    for group in groups:
        for t in group.findall('s:text',ns):
            x,y,w,h=bounds[t.get('id')]; gid=group.get('id'); count+=1
            if gid in shapes:
                a,b,c,d=shapes[gid]
                if min(x-a,a+c-x-w,y-b,b+d-y-h)<1:raise ValueError('node text outside shape bounds: '+gid)
                if group.get('data-shape')=='decision' and any(abs((xx-a-c/2)/(c/2))+abs((yy-b-d/2)/(d/2))>1.02 for xx in (x,x+w) for yy in (y,y+h)):
                    raise ValueError('node text outside decision diamond: '+gid)
            else:
                if any(min(x+w,a+c)-max(x,a)>1 and min(y+h,b+d)-max(y,b)>1 for a,b,c,d in shapes.values()):raise ValueError('edge label overlaps a node: '+gid)
    return count


def render(spec,out,font='Noto Sans Arabic',prefer_compact=True):
    out=Path(out);out.mkdir(parents=True,exist_ok=True)
    if not shutil.which('inkscape'):raise RuntimeError('Inkscape CLI unavailable')
    mode='general_svg'; svg=out/'flow.svg';png=out/'flow.png'
    if prefer_compact:
        try:root=svg_chain(spec,font)
        except ValueError:pass
        else:mode='compact_svg'
    if mode=='general_svg':root,counts=layout_svg(spec,font)
    ET.ElementTree(root).write(svg,encoding='utf-8',xml_declaration=True)
    if mode=='compact_svg':counts=audit_svg(spec,root,svg)
    else:counts['text_lines_checked']=audit(spec,root,svg)
    subprocess.run(['inkscape',str(svg),'--export-type=png','--export-dpi=350','--export-filename='+str(png)],check=True,capture_output=True,timeout=30)
    with Image.open(png) as im: counts['pixels']=list(im.size)
    counts['mode']=mode
    (out/'audit.json').write_text(json.dumps(counts,ensure_ascii=False,indent=2),encoding='utf-8')
    return counts
