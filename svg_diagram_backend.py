"""Optional offline SVG diagram renderer; based on the audited design experiments.

Word embeds PNG only. No imports from the converter or installation at runtime.
"""
from collections import Counter
from pathlib import Path
import xml.etree.ElementTree as ET
import json, math, re, shutil, subprocess, tempfile
from io import BytesIO
from PIL import Image, ImageOps
import graphviz_backend as g

SVG='http://www.w3.org/2000/svg';ET.register_namespace('',SVG)
def svg_chain(spec,font='Noto Sans Arabic'):
    if spec['type']!='process_flow' or spec['direction']!='TB' or spec['groups'] or spec['lanes'] or spec['notes']: raise ValueError('only simple TB process flows')
    nodes={n['id']:n for n in spec['nodes']};edges=spec['edges']; indeg=Counter(e['target'] for e in edges); outdeg={n:[] for n in nodes}
    if len(nodes)!=len(spec['nodes']) or not nodes or len(nodes)>30 or len(edges)!=len({(e['source'],e['target']) for e in edges}): raise ValueError('unsupported graph size or duplicate ID/edge')
    for e in edges:
        if e['source'] not in nodes or e['target'] not in nodes or e['kind']!='directed' or e['attrs'] or e['style']!='solid':raise ValueError('unsupported edge')
        outdeg[e['source']].append(e['target'])
    queue=[n for n in nodes if not indeg[n]];order=[]
    while queue:
        if len(queue)!=1: raise ValueError('not a uniquely ordered chain')
        n=queue.pop();order.append(n)
        for v in outdeg[n]:
            indeg[v]-=1
            if not indeg[v]:queue.append(v)
    if len(order)!=len(nodes) or any(b not in outdeg[a] for a,b in zip(order,order[1:])):raise ValueError('not a chain')
    ix={n:i for i,n in enumerate(order)}
    shortcuts=[e for e in edges if ix[e['target']]-ix[e['source']]>1]
    if any(nodes[e['source']]['shape']!='decision' or nodes[e['target']]['shape'] not in ('process','terminator') for e in shortcuts):raise ValueError('unsupported shortcut endpoints')
    # Each overlapping shortcut has its own routing channel. Cap width in trial.
    channels=[];routes={}
    for e in sorted(shortcuts,key=lambda e:(ix[e['source']],ix[e['target']])):
        a,b=ix[e['source']],ix[e['target']]; c=next((i for i,end in enumerate(channels) if end<a),len(channels))
        if c==len(channels):channels.append(b)
        else:channels[c]=b
        routes[id(e)]=c
    if len(channels)>1:raise ValueError('overlapping shortcuts are not supported in this trial')
    if any(len(e['label'])>5 for e in edges):raise ValueError('long edge labels are not supported in this trial')
    W=520+len(channels)*96; CX=260; Y=18; positions={}; textlines={}; mainw=460
    for n in order:
        shape=nodes[n]['shape']
        if shape not in ('process','decision','terminator') or nodes[n]['attrs'] or nodes[n]['rank'] is not None:raise ValueError('unsupported node')
        # preserve parenthesized English expressions and mixed text; no lexical change.
        lines=g._wrap(nodes[n]['label'],28 if shape=='decision' else 49).splitlines(); textlines[n]=lines
        if ''.join(''.join(lines).replace('\u200f','').split())!=''.join(nodes[n]['label'].split()):raise ValueError('label changed')
        h=(max(88,42+len(lines)*23) if shape=='decision' else max(50,14+len(lines)*23)); w=350 if shape=='decision' else mainw
        positions[n]=(CX-w/2,Y,w,h);Y+=h+24
    H=Y-24+18
    root=ET.Element('{'+SVG+'}svg',{'width':str(W),'height':str(H),'viewBox':f'0 0 {W} {H}'})
    def add(parent,tag,**a):return ET.SubElement(parent,'{'+SVG+'}'+tag,{k.replace('_','-'):str(v) for k,v in a.items()})
    add(root,'rect',width=W,height=H,fill='white'); defs=add(root,'defs');marker=add(defs,'marker',id='arrow',markerWidth=7,markerHeight=7,refX=6.4,refY=3.5,orient='auto',markerUnits='userSpaceOnUse'); add(marker,'path',d='M0 0 L7 3.5 L0 7Z',fill='#536C82')
    def label(parent,lines,x,y,size=19,weight='normal',prefix=''):
        for k,line in enumerate(lines):
            rtl=bool(re.search('[\u0600-\u06ff]',line)); t=add(parent,'text',id=prefix+str(k),x=x,y=y+(k-(len(lines)-1)/2)*23,font_family=font,font_size=size,font_weight=weight,text_anchor='middle',direction='rtl' if rtl else 'ltr',fill='#20354A');t.text=line
    # Draw orthogonal connectors first; route shortcuts outside main boxes.
    for k,e in enumerate(edges):
        a,b=e['source'],e['target'];x,y,w,h=positions[a]; X,Y2,W2,H2=positions[b];eid=f'edge-{k}'; group=add(root,'g',id=eid,data_source=a,data_target=b)
        if ix[b]==ix[a]+1:
            p=f'M{CX} {y+h} V{Y2}';lx,ly=CX+29,(y+h+Y2)/2+4
        else:
            rx=520+routes[id(e)]*96+34; p=f'M{x+w} {y+h/2} H{rx} V{Y2+H2/2} H{X+W2}';lx,ly=rx-23,y+h/2-9
        add(group,'path',d=p,fill='none',stroke='#536C82',stroke_width=1.6,stroke_linejoin='round',marker_end='url(#arrow)')
        if e['label']:
            add(group,'rect',x=lx-21,y=ly-16,width=42,height=21,rx=4,fill='white');label(group,[e['label']],lx,ly,15,prefix=eid+'-label-')
    for k,n in enumerate(order):
        x,y,w,h=positions[n];shape=nodes[n]['shape'];group=add(root,'g',id=f'node-{k}',data_node=n,data_shape=shape)
        if shape=='decision':add(group,'polygon',points=f'{CX},{y} {x+w},{y+h/2} {CX},{y+h} {x},{y+h/2}',fill='#FFF5DB',stroke='#B19254',stroke_width=1.4)
        else:add(group,'rect',x=x,y=y,width=w,height=h,rx=h/2 if shape=='terminator' else 5,fill='#E7F2EC' if shape=='terminator' else '#F0F5F9',stroke='#67907B' if shape=='terminator' else '#90A8BC',stroke_width=1.4)
        label(group,textlines[n],CX,y+h/2+6,19,prefix=f'node-{k}-text-')
    return root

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


def audit_svg_geometry(spec, root, path, mode):
    """Check emitted labels and geometry; human review of routed paths remains mandatory."""
    ns = {'s': SVG}
    groups = root.findall('s:g', ns)
    node_groups = [x for x in groups if x.get('data-node')]
    edge_groups = [x for x in groups if x.get('data-source')]
    norm = lambda s: ' '.join(s.replace('\u200f', '').split())
    label = lambda x: norm(' '.join(t.text or '' for t in x.findall('s:text', ns)))
    duplicates = {k for k, v in Counter(n['label'] for n in spec['nodes']).items() if v > 1}
    expected_nodes = Counter((n['id'], n['shape'], norm(n['label'] + (f' [{n["id"]}]' if n['label'] in duplicates else ''))) for n in spec['nodes'])
    actual_nodes = Counter((x.get('data-node'), x.get('data-shape'), label(x)) for x in node_groups)
    if actual_nodes != expected_nodes:
        raise ValueError('SVG node identity, shape or text mismatch')
    expected_edges = Counter((e['source'], e['target'], norm(e['label']), e['style']) for e in spec['edges'])
    actual_edges = Counter((x.get('data-source'), x.get('data-target'), label(x), x.get('data-style', 'solid')) for x in edge_groups)
    if actual_edges != expected_edges:
        raise ValueError('SVG edge endpoints, labels or styles differ')
    for x in edge_groups:
        paths = x.findall('s:path', ns)
        if not paths or not all(p.get('d') for p in paths):
            raise ValueError('missing edge path')
        if mode == 'compact_svg':
            if not any(p.get('marker-end') == 'url(#arrow)' for p in paths):
                raise ValueError('missing arrow marker')
        elif not any(p.get('data-arrow') == 'true' for p in x.findall('s:polygon', ns)):
            raise ValueError('missing arrow geometry')
    run = subprocess.run(['inkscape', str(path), '--query-all'], capture_output=True, text=True, encoding='utf-8', check=True, timeout=30)
    bounds = {s[0]: list(map(float, s[1:])) for line in run.stdout.splitlines() if len(s := line.split(',')) == 5}
    def box(ident):
        b = bounds[ident]
        if not all(math.isfinite(v) for v in b) or min(b[2:]) <= 0:
            raise ValueError('invalid SVG bounds: ' + ident)
        return b
    # Inkscape reports CSS pixels, consistently for all element bounds.
    shapes = {x.get('id'): box(x.get('id') if mode == 'compact_svg' else x.get('id')+'-shape') for x in node_groups}
    def overlaps(p, q):
        x,y,w,h = p; a,b,c,d = q
        return min(x+w,a+c)-max(x,a)>1 and min(y+h,b+d)-max(y,b)>1
    for i, p in enumerate(shapes.values()):
        if any(overlaps(p, q) for q in list(shapes.values())[i+1:]):
            raise ValueError('overlapping SVG node bounds')
    text_boxes = []
    for group in node_groups + edge_groups:
        gid = group.get('id')
        for t in group.findall('s:text', ns):
            if not (t.text or '').strip():
                continue
            x,y,w,h = b = box(t.get('id'))
            if gid in shapes:
                a,c,nw,nh = shapes[gid]
                if min(x-a,a+nw-x-w,y-c,c+nh-y-h)<1:
                    raise ValueError('SVG node text outside bounds: '+gid)
                if group.get('data-shape') == 'decision' and any(abs((xx-a-nw/2)/(nw/2))+abs((yy-c-nh/2)/(nh/2))>1.02 for xx in (x,x+w) for yy in (y,y+h)):
                    raise ValueError('SVG decision text outside diamond: '+gid)
            elif any(overlaps(b, q) for q in shapes.values()):
                raise ValueError('SVG edge label overlaps node: '+gid)
            if any(overlaps(b,q) for q in text_boxes):
                raise ValueError('overlapping SVG text bounds: '+gid)
            text_boxes.append(b)
    return {'nodes':len(node_groups), 'edges':len(edge_groups), 'labels':sum(bool(e['label']) for e in spec['edges']), 'text_lines_checked':len(text_boxes)}


def render(spec, font, max_width, max_height, grayscale=False):
    """Rasterize the existing DSL, with fit and text checks before Word insertion."""
    if not shutil.which('inkscape'):
        raise RuntimeError('optional Inkscape CLI unavailable')
    if sum(len(n['label']) for n in spec['nodes'] + spec['edges']) > 12000:
        raise ValueError('SVG label budget exceeded')
    root = None
    if len({n['label'] for n in spec['nodes']}) == len(spec['nodes']):
        try:
            root = svg_chain(spec, font)
        except ValueError:
            pass
    if root is not None:
        mode = 'compact_svg'
        base_pt = (15 if any(e['label'] for e in spec['edges']) else 19)*72/96
        units_per_in = 96
    else:
        root, _ = layout_svg(spec, font)
        mode = 'general_svg'
        base_pt = 10 if any(e['label'] for e in spec['edges']) else 11
        units_per_in = 72
    _, _, vw, vh = map(float, root.get('viewBox').split())
    if not all(math.isfinite(x) and x > 0 for x in (vw,vh,max_width,max_height)):
        raise ValueError('invalid SVG or page dimensions')
    natural_w, natural_h = vw/units_per_in, vh/units_per_in
    scale = min(1., max_width/natural_w, max_height/natural_h)
    if base_pt*scale < 8:
        raise ValueError('SVG diagram would require nominal text below 8 pt')
    if natural_w*natural_h*350**2 > 30_000_000:
        raise ValueError('SVG raster exceeds pixel budget')
    with tempfile.TemporaryDirectory(prefix='dpe-svg-') as td:
        svg, png = Path(td)/'flow.svg', Path(td)/'flow.png'
        ET.ElementTree(root).write(svg, encoding='utf-8', xml_declaration=True)
        counts = audit_svg_geometry(spec, root, svg, mode)
        subprocess.run(['inkscape',str(svg),'--export-type=png','--export-dpi=350','--export-filename='+str(png)],check=True,capture_output=True,timeout=30)
        with Image.open(png) as im:
            im.load()
            w,h = im.size
            if not w or not h or w*h > 30_000_000:
                raise ValueError('invalid SVG raster dimensions')
            if grayscale:
                buffer = BytesIO()
                ImageOps.grayscale(im.convert('RGB')).save(buffer,format='PNG')
                data = buffer.getvalue()
            else:
                data = png.read_bytes()
    return {'png':data, 'width':natural_w*scale, 'height':natural_h*scale,
            'effective_font_pt':round(base_pt*scale,2), 'counts':counts,
            'pixel_size':[w,h], 'font':font, 'layout_strategy':mode,
            'effective_dpi':round(min(w/(natural_w*scale), h/(natural_h*scale))), 'grayscale':bool(grayscale)}
