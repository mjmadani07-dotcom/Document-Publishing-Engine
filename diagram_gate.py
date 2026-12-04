"""Strict policy and verification of images embedded by the declared diagram renderer."""
from hashlib import sha256
import posixpath
from zipfile import ZipFile
from lxml import etree


def require_audited_diagrams(reports, renderer):
    expected = 'svg_png' if renderer == 'svg' else 'graphviz_png'
    for index, item in enumerate(reports, 1):
        if (item.get('status') != 'converted' or item.get('mode') != expected
                or item.get('integrity') != 'PASS' or item.get('nodes') != item.get('nodes_rendered')
                or item.get('edges') != item.get('edges_rendered') or not item.get('image_sha256')
                or not item.get('image_name')):
            detail = item.get('message') or '; '.join(item.get('warnings', [])) or item.get('mode') or item.get('status')
            raise RuntimeError(f'Strict diagrams blocked: diagram {index} ({item.get("type")}): {detail}')


def verify_embedded_images(path, reports):
    """Follow each actual drawing's relationship, not merely media-file counts."""
    expected = {r['image_name']: r['image_sha256'] for r in reports}
    if len(expected) != len(reports):
        raise RuntimeError('Duplicate audited diagram image names')
    ns = {'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
          'wp':'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
          'a':'http://schemas.openxmlformats.org/drawingml/2006/main',
          'r':'http://schemas.openxmlformats.org/officeDocument/2006/relationships'}
    parser = etree.XMLParser(resolve_entities=False, no_network=True)
    actual = {}
    with ZipFile(path) as archive:
        root = etree.fromstring(archive.read('word/document.xml'), parser)
        rels = etree.fromstring(archive.read('word/_rels/document.xml.rels'), parser)
        targets = {r.get('Id'):r for r in rels}
        for drawing in root.xpath('.//w:drawing', namespaces=ns):
            props = drawing.xpath('.//wp:docPr', namespaces=ns)
            if not props or props[0].get('name') not in expected:
                continue
            name = props[0].get('name')
            if name in actual:
                raise RuntimeError('Duplicate diagram drawing: '+name)
            embed = drawing.xpath('.//a:blip/@r:embed', namespaces=ns)
            if len(embed) != 1:
                raise RuntimeError('Missing/ambiguous embedded diagram: '+name)
            rel = targets.get(embed[0])
            if rel is None or rel.get('TargetMode') == 'External' or not rel.get('Type','').endswith('/image'):
                raise RuntimeError('Invalid diagram image relationship: '+name)
            target = rel.get('Target','')
            member = posixpath.normpath(target.lstrip('/') if target.startswith('/') else posixpath.join('word',target))
            if not member.startswith('word/media/'):
                raise RuntimeError('Diagram image outside media directory: '+name)
            actual[name] = sha256(archive.read(member)).hexdigest()
    if actual != expected:
        raise RuntimeError('Strict diagrams blocked: embedded image missing or changed')
