"""Process layout regression, requires optional local Graphviz with cairo support."""
from pathlib import Path
from unittest.mock import patch
import json
import shutil
import subprocess
import sys
import tempfile
import unittest
from zipfile import ZipFile
from lxml import etree
ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import converter
import graphviz_backend as backend

MERGE = """title: بررسی نمونه
node a [shape=terminator]: شروع
node b [shape=decision]: پذیرش؟
node c [shape=process]: اصلاح (Review Step)
node d [shape=process]: ثبت نتیجه
node e [shape=terminator]: پایان
edge a -> b
edge b -> c [label="خیر"]
edge b -> d [label="بله"]
edge c -> d
edge d -> e
"""
CYCLE = MERGE.replace("edge c -> d", "edge c -> b [label=بازگشت]")


def parse(source, direction="TB"):
    spec, error = converter._parse_declared_diagram(source.splitlines(), "text diagram=process_flow direction=" + direction)
    if error:
        raise AssertionError(error)
    return spec


@unittest.skipUnless(shutil.which("dot"), "optional Graphviz unavailable")
class ProcessGraphviz(unittest.TestCase):
    def test_merge_and_cycle_both_directions(self):
        for source in (MERGE, CYCLE):
            for direction in ("TB", "LR"):
                with self.subTest(cycle=source==CYCLE, direction=direction):
                    spec = parse(source, direction)
                    result = backend.render(spec, "DejaVu Sans", 6.7, 8.0)
                    self.assertEqual(result["counts"], {"nodes":5,"edges":5,"labels":3 if source==CYCLE else 2})
                    self.assertLessEqual(result["width"], 6.7)
                    self.assertLessEqual(result["height"], 8.0)
                    self.assertGreaterEqual(result["effective_font_pt"], 8.0)

    def test_audit_rejects_changed_edge(self):
        spec = parse(MERGE)
        payload, nodes, edges = backend.build_dot(spec, "DejaVu Sans")
        layout = json.loads(backend._run(shutil.which("dot"), payload, "json"))
        backend.audit_layout(layout, nodes, edges)
        layout["edges"][0]["head"] = layout["edges"][0]["tail"]
        with self.assertRaisesRegex(ValueError, "differs"):
            backend.audit_layout(layout, nodes, edges)

    def test_real_docx_graph_and_math(self):
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp)/"output.docx"
            source = ROOT/"tests/fixtures/real/e1231-technical-proposal.md"
            args = [sys.executable,str(ROOT/"converter.py"),str(source),"--output",str(out),"--config",str(ROOT/"document_config.json"),"--profile","technical","--strict-math","--no-word-postprocess","--no-math-cache"]
            run = subprocess.run(args,cwd=ROOT,capture_output=True,encoding="utf-8",errors="replace",timeout=180)
            self.assertEqual(run.returncode,0,run.stderr+run.stdout)
            report = json.loads(out.with_suffix(".diagram-report.json").read_text(encoding="utf-8"))["diagrams"][0]
            self.assertEqual(report["mode"],"graphviz_png")
            self.assertEqual((report["nodes_rendered"],report["edges_rendered"],report["labels_rendered"]),(10,10,2))
            with ZipFile(out) as archive:
                root = etree.fromstring(archive.read("word/document.xml"))
                ns = {"m":converter._MATH_NS,"w":"http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
                self.assertEqual(len(root.xpath(".//m:oMath",namespaces=ns)),58)
                self.assertEqual(len(root.xpath(".//w:drawing",namespaces=ns)),1)

class OptionalFallback(unittest.TestCase):
    def test_missing_dot_explicitly_reported(self):
        spec = parse(MERGE)
        doc = converter.Document()
        with patch.object(backend.shutil,"which",return_value=None):
            report = converter._render_declared_diagram(doc,spec)
        self.assertEqual(report["visual_layout"],"fallback_matrix")
        self.assertTrue(any("Graphviz visual renderer unavailable" in item for item in report["warnings"]))
        self.assertEqual((report["nodes_rendered"],report["edges_rendered"]),(5,5))

    def test_label_wrap_preserves_nonwhitespace(self):
        label = 'متن نمونه (Review Step) و E-1234 و (X Y)adjacent'
        self.assertEqual("".join(backend._wrap(label,14).replace("\u200f", "").split()),"".join(label.split()))

if __name__ == "__main__":
    unittest.main()
