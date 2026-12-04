"""Independent mutation checks for general-layout SVG paths and arrows."""
from pathlib import Path
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import svg_diagram_backend as svg
from test_svg_diagrams import BRANCH, FONT, make_spec

NS = {'s': svg.SVG}

class GeneralDirections(unittest.TestCase):
    def mutate_and_audit(self, change, message):
        spec = make_spec(BRANCH)
        root, _ = svg.layout_svg(spec, FONT)
        edge = next(g for g in root.findall('s:g', NS) if g.get('data-source')=='b' and g.get('data-target')=='c')
        change(edge, root)
        with tempfile.TemporaryDirectory() as td:
            path = Path(td)/'graph.svg'
            ET.ElementTree(root).write(path, encoding='utf-8', xml_declaration=True)
            with self.assertRaisesRegex(ValueError, message):
                svg.audit_svg_geometry(spec, root, path, 'general_svg')

    def test_reflected_general_arrow_rejected(self):
        def reflect(edge, root):
            arrow = edge.find('s:polygon', NS)
            pts = [tuple(map(float,p.split(','))) for p in arrow.get('points').split()]
            # Keep the actual target tip and metadata fixed; reflect the base.
            tx,ty = pts[1]
            arrow.set('points', ' '.join(f'{2*tx-x},{2*ty-y}' for x,y in pts))
        self.mutate_and_audit(reflect, 'general arrowhead direction')

    def test_disconnected_general_source_rejected(self):
        def disconnect(edge, root):
            path = edge.find('s:path', NS)
            path.set('d', 'M0,0'+path.get('d')[path.get('d').index('C'):])
        self.mutate_and_audit(disconnect, 'general route endpoint')

    def test_route_through_unrelated_node_rejected(self):
        def detour(edge, root):
            path = edge.find('s:path', NS)
            node = next(g for g in root.findall('s:g', NS) if g.get('data-node')=='d')
            rect = node.find('s:rect', NS)
            x,y,w,h = (float(rect.get(k)) for k in ('x','y','width','height'))
            d = path.get('d')
            path.set('d',d[:d.index('C')]+f'L{x+w/2},{y+h/2}L'+d[1:d.index('C')]+d[d.index('C'):])
        self.mutate_and_audit(detour, 'general route intersects unrelated node')

if __name__ == '__main__':
    unittest.main()
