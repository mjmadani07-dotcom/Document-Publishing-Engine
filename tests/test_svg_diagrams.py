"""Opt-in SVG backend and strict embedded-image publication regressions."""
from pathlib import Path
from unittest.mock import patch
import sys, tempfile, unittest, json, zipfile, shutil
from io import BytesIO
from PIL import Image
from lxml import etree
ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT))
import converter as c
import svg_diagram_backend as svg
import diagram_gate as gate
from test_process_graphviz import MERGE, CYCLE, parse

FONT='Noto Sans Arabic'
BRANCH='''node a [shape=terminator]: شروع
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
ORG='''node a: مدیرعامل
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
CONCEPT='''node a: اطلاعات ورودی (Input)
node b: ارزیابی کیفیت
node c: خروجی نهایی
node d: بازخورد کاربر
edge a -> b
edge b -> c
edge c -> d
edge d -> b [label="بازبینی"; style=dashed]'''


def make_spec(body,kind='process_flow',direction='TB'):
    spec,error=c._parse_declared_diagram(body.splitlines(),f'text diagram={kind} direction={direction}')
    if error:raise ValueError(error)
    return spec


class SVGDiagrams(unittest.TestCase):
    def test_graph_families(self):
        for body,kind,direction in [(MERGE,'process_flow','TB'),(BRANCH,'process_flow','TB'),(BRANCH,'process_flow','LR'),(CYCLE,'process_flow','TB'),(CYCLE,'process_flow','LR'),(ORG,'organization_chart','TB'),(ORG,'hierarchy','TB'),(CONCEPT,'conceptual_model','LR')]:
            with self.subTest(kind=kind,direction=direction,body=body[:20]):
                spec=make_spec(body,kind,direction)
                r=svg.render(spec,FONT,6.69,7.76)
                self.assertEqual((r['counts']['nodes'],r['counts']['edges'],r['counts']['labels']),(len(spec['nodes']),len(spec['edges']),sum(bool(e['label']) for e in spec['edges'])))
                self.assertGreaterEqual(r['effective_font_pt'],8)
                self.assertGreaterEqual(r['effective_dpi'],349)
                self.assertLessEqual(r['width'],6.69)
                self.assertLessEqual(r['height'],7.76)
    def test_grayscale(self):
        r=svg.render(parse(MERGE),FONT,6.69,7.76,grayscale=True)
        with Image.open(BytesIO(r['png'])) as im:
            self.assertEqual(im.mode,'L')
    def test_unsupported_semantics_and_print_fit(self):
        spec=parse(MERGE)
        with self.assertRaisesRegex(ValueError,'below 8 pt'):
            svg.render(spec,FONT,.5,.5)
        spec['notes']=['unsupported note']
        with self.assertRaisesRegex(ValueError,'group/lane/note'):
            svg.render(spec,FONT,6.69,7.76)
    def test_independent_mutation_rejected(self):
        spec=parse(MERGE);root=svg.svg_chain(spec,FONT);ns={'s':svg.SVG}
        edge=next(x for x in root.findall('s:g',ns) if x.get('data-source'))
        edge.remove(edge.find('s:polygon[@data-arrow="end"]',ns))
        with self.assertRaisesRegex(ValueError,'missing arrow'):
            svg.audit_svg_geometry(spec,root,Path('unused.svg'),'compact_svg')
        root=svg.svg_chain(spec,FONT)
        node=next(x for x in root.findall('s:g',ns) if x.get('data-node'))
        node.find('s:text',ns).text='wrong'
        with self.assertRaisesRegex(ValueError,'node identity'):
            svg.audit_svg_geometry(spec,root,Path('unused.svg'),'compact_svg')
    def test_shortcut_direction_geometry(self):
        spec=parse(MERGE);ns={'s':svg.SVG}
        root=svg.svg_chain(spec,FONT)
        edge=next(x for x in root.findall('s:g',ns) if x.get('data-source')=='b' and x.get('data-target')=='d')
        self.assertIsNotNone(edge.find('s:polygon[@data-arrow="departure"]',ns))
        self.assertIsNotNone(edge.find('s:polygon[@data-arrow="end"]',ns))
        svg.audit_compact_directions(root)
        path=edge.find('s:path',ns);points=svg.compact_path_points(path.get('d'))
        rev=list(reversed(points))
        path.set('d',f'M{rev[0][0]} {rev[0][1]}' + ''.join(f' H{b[0]}' if a[1]==b[1] else f' V{b[1]}' for a,b in zip(rev,rev[1:])))
        with self.assertRaisesRegex(ValueError,'direction'):
            svg.audit_compact_directions(root)

    def test_reversed_arrowhead_rejected(self):
        spec=parse(MERGE);ns={'s':svg.SVG};root=svg.svg_chain(spec,FONT)
        edge=next(x for x in root.findall('s:g',ns) if x.get('data-source')=='b' and x.get('data-target')=='d')
        arrow=edge.find('s:polygon[@data-arrow="end"]',ns)
        points=[tuple(map(float,p.split(','))) for p in arrow.get('points').split()]
        # Reflect the arrow around its tip; metadata and path unchanged.
        tx,ty=points[0];arrow.set('points',' '.join(f'{2*tx-x},{2*ty-y}' for x,y in points))
        with self.assertRaisesRegex(ValueError,'direction'):
            svg.audit_compact_directions(root)

    def cli(self,base,source,output,strict=True):
        args=['converter.py',str(source),'--config',str(ROOT/'document_config.json'),'--profile','technical','--no-word-postprocess','--diagram-renderer','svg','--diagram-font',FONT,'--output',str(output)]
        return args+(['--strict-diagrams'] if strict else [])
    def test_missing_inkscape_strict_blocks_and_legacy_warns(self):
        with tempfile.TemporaryDirectory() as td:
            base=Path(td);source=base/'input.md';source.write_text('# نمونه\n\n```text diagram=process_flow direction=TB\n'+MERGE+'```\n',encoding='utf-8');out=base/'existing.docx';out.write_bytes(b'old')
            original_which=shutil.which
            with patch.object(svg.shutil,'which',side_effect=lambda name: None if name=='inkscape' else original_which(name)),patch.object(sys,'argv',self.cli(base,source,out)):
                self.assertNotEqual(c.main(),0)
            self.assertEqual(out.read_bytes(),b'old')
            self.assertFalse(list(base.glob('.dpe-publication-*')))
            with patch.object(svg.shutil,'which',side_effect=lambda name: None if name=='inkscape' else original_which(name)),patch.object(sys,'argv',self.cli(base,source,out,False)):
                self.assertEqual(c.main(),0)
            report=json.loads(out.with_suffix('.diagram-report.json').read_text(encoding='utf-8'))['diagrams'][0]
            self.assertTrue(any('SVG visual renderer unavailable' in x for x in report['warnings']))
            self.assertNotEqual(report['mode'],'svg_png')
    def test_unknown_declared_type_strict_blocks(self):
        with tempfile.TemporaryDirectory() as td:
            base=Path(td);source=base/'input.md';source.write_text('# نمونه\n\n```text diagram=unknown\nnode a: x\n```\n',encoding='utf-8');out=base/'existing.docx';out.write_bytes(b'old')
            with patch.object(sys,'argv',self.cli(base,source,out)):
                self.assertNotEqual(c.main(),0)
            self.assertEqual(out.read_bytes(),b'old')
    def test_postprocess_corruption_preserves_old_output(self):
        with tempfile.TemporaryDirectory() as td:
            base=Path(td);source=base/'input.md';source.write_text('# نمونه\n\n```text diagram=process_flow direction=TB\n'+MERGE+'```\n',encoding='utf-8');out=base/'existing.docx';out.write_bytes(b'old')
            def corrupt(path):
                with zipfile.ZipFile(path) as z:entries=[(i,z.read(i.filename)) for i in z.infolist()]
                with zipfile.ZipFile(path,'w') as z:
                    for i,data in entries:
                        if i.filename=='word/document.xml':
                            root=etree.fromstring(data);d=root.xpath('.//*[local-name()="drawing"]')[0];d.getparent().remove(d);data=etree.tostring(root,encoding='utf-8',xml_declaration=True)
                        z.writestr(i,data)
            with patch.object(sys,'argv',self.cli(base,source,out)),patch.object(c,'_patch_docx_persian_sentence_periods',corrupt):
                self.assertNotEqual(c.main(),0)
            self.assertEqual(out.read_bytes(),b'old')
            self.assertFalse(list(base.glob('.dpe-publication-*')))
    def test_strict_real_e1231(self):
        with tempfile.TemporaryDirectory() as td:
            base=Path(td);out=base/'sample.docx';source=ROOT/'tests/fixtures/real/e1231-content-review.md'
            args=self.cli(base,source,out)+['--strict-math','--strict-content','--no-math-cache']
            with patch.object(sys,'argv',args):self.assertEqual(c.main(),0)
            r=json.loads(out.with_suffix('.diagram-report.json').read_text(encoding='utf-8'))['diagrams']
            self.assertEqual((r[0]['mode'],r[0]['nodes_rendered'],r[0]['edges_rendered'],r[0]['labels_rendered']),('svg_png',10,10,2))
            gate.verify_embedded_images(out,r)
            with zipfile.ZipFile(out) as z:
                root=etree.fromstring(z.read('word/document.xml'));self.assertEqual(len(root.xpath('.//*[local-name()="oMath"]')),58)

    def tearDown(self):
        # main's module state is used by other tests; retain default behavior.
        c.DIAGRAM_RENDERER='graphviz';c.DIAGRAM_FONT=None;c.STRICT_DIAGRAMS=False;c.STRICT_MATH_MODE=False

if __name__=='__main__':unittest.main()
