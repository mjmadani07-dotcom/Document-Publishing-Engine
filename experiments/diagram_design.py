"""Experimental compact SVG for a chain with forward shortcut edges.
General within this topology; other graphs are deliberately rejected.
"""
from collections import Counter
from pathlib import Path
import xml.etree.ElementTree as ET
import argparse, re, json, shutil, subprocess, sys
ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import converter, graphviz_backend as g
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
def audit_svg(spec, root, svg_path):
    """Check actual SVG node/edge payload and Inkscape-rendered glyph bounds."""
    ns={'s':SVG}
    groups=root.findall('s:g',ns)
    expected={n['id']:(n['shape'],n['label']) for n in spec['nodes']}
    norm=lambda text: ''.join(text.replace('\u200f','').split())
    actual={x.get('data-node'):(x.get('data-shape'),norm(''.join(t.text or '' for t in x.findall('s:text',ns)))) for x in groups if x.get('data-node')}
    assert actual=={k:(v[0],norm(v[1])) for k,v in expected.items()},'node labels or shapes differ'
    expected_edges=Counter((e['source'],e['target'],norm(e['label'])) for e in spec['edges'])
    actual_edges=Counter((x.get('data-source'),x.get('data-target'),norm(''.join(t.text or '' for t in x.findall('s:text',ns)))) for x in groups if x.get('data-source'))
    assert actual_edges==expected_edges,'edge labels or topology differ'
    for x in groups:
        if x.get('data-source'):
            assert x.find('s:path',ns).get('marker-end')=='url(#arrow)','missing arrow'
    run=subprocess.run(['inkscape',str(svg_path),'--query-all'],check=True,capture_output=True,text=True,timeout=30)
    boxes={row.split(',')[0]:list(map(float,row.split(',')[1:])) for row in run.stdout.splitlines() if len(row.split(','))==5}
    count=0
    for x in groups:
        if not x.get('data-node'):continue
        a,b,w,h=boxes[x.get('id')]
        for t in x.findall('s:text',ns):
            X,Y,W,H=boxes[t.get('id')]
            assert min(X-a,a+w-X-W,Y-b,b+h-Y-H)>=4, 'text outside safe rectangular bounds'
            if x.get('data-shape')=='decision':
                assert all(abs((xx-a-w/2)/(w/2))+abs((yy-b-h/2)/(h/2))<1 for xx in (X,X+W) for yy in (Y,Y+H)), 'text may extend outside diamond'
            count+=1
    return {'nodes':len(actual),'edges':sum(actual_edges.values()),'labels':sum(bool(e[2])*n for e,n in actual_edges.items()),'text_lines_checked':count}


def main():
    ap=argparse.ArgumentParser(description=__doc__)
    ap.add_argument('source',type=Path);ap.add_argument('output',type=Path);ap.add_argument('--font',default='Noto Sans Arabic')
    a=ap.parse_args();a.output.mkdir(parents=True,exist_ok=True)
    if not shutil.which('inkscape'):raise RuntimeError('Inkscape CLI required for this experiment')
    src=a.source.read_text(encoding='utf-8'); m=re.search(r'^```([^\n]*diagram=process_flow[^\n]*)\n(.*?)^```',src,re.M|re.S)
    if not m:raise ValueError('no process_flow found')
    spec,error=converter._parse_declared_diagram(m[2].splitlines(),m[1]);assert not error,error
    tree=svg_chain(spec,a.font);svg=a.output/'flow.svg';png=a.output/'flow.png';ET.ElementTree(tree).write(svg,encoding='utf-8',xml_declaration=True)
    audit=audit_svg(spec,tree,svg)
    subprocess.run(['inkscape',str(svg),'--export-type=png','--export-dpi=350','--export-filename='+str(png)],check=True,capture_output=True,timeout=30)
    (a.output/'audit.json').write_text(json.dumps(audit,ensure_ascii=False,indent=2),encoding='utf-8');print(audit)

if __name__=='__main__':main()
