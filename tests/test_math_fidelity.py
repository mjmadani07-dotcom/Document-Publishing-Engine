"""Compare rendered math with direct conversion of source LaTeX (not Word visuals)."""
from collections import Counter
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from zipfile import ZipFile
from lxml import etree

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import converter

M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"m": M, "w": W}


def signature(element):
    """Preserve math tree, operands, operators and math attributes; omit fonts/styles."""
    q = etree.QName(element)
    if q.namespace != M or q.localname in {"rPr", "ctrlPr"}:
        return None
    attrs = tuple(sorted((etree.QName(k).localname, v) for k, v in element.attrib.items()
                         if etree.QName(k).namespace == M))
    children = tuple(s for child in element if (s := signature(child)) is not None)
    return q.localname, attrs, element.text if q.localname == "t" else None, children


class MathFidelity(unittest.TestCase):
    def check_fixture(self, relative_path, expected_count, literal_code=None):
        source = ROOT / "tests" / "fixtures" / relative_path
        raw = source.read_text(encoding="utf-8")
        spans = converter._find_latex_math_spans(raw)
        self.assertEqual(len(spans), expected_count)
        with tempfile.TemporaryDirectory() as tmp:
            work = Path(tmp)
            output = work / "output.docx"
            command = [sys.executable, str(ROOT / "converter.py"), str(source),
                       "--config", str(ROOT / "document_config.json"), "--profile", "technical",
                       "--strict-math", "--no-word-postprocess", "--no-repair-corrupted-latex-escapes",
                       "--no-math-cache", "--output", str(output)]
            run = subprocess.run(command, cwd=ROOT, capture_output=True, encoding="utf-8", errors="replace", timeout=180)
            self.assertEqual(run.returncode, 0, run.stdout + run.stderr)
            with ZipFile(output) as archive:
                root = etree.fromstring(archive.read("word/document.xml"))
            actual = [signature(e) for e in root.xpath(".//m:oMath", namespaces=NS)]
            previous_cache = converter.ENABLE_PERSISTENT_MATH_CACHE
            try:
                converter.ENABLE_PERSISTENT_MATH_CACHE = False
                expected = [signature(converter._extract_omml_from_pandoc(raw[a+len(k):b-len(k)], work))
                            for a,b,k in spans]
            finally:
                converter.ENABLE_PERSISTENT_MATH_CACHE = previous_cache
            self.assertEqual(len(actual), expected_count)
            self.assertEqual(Counter(actual), Counter(expected))
            self.assertEqual(actual, expected)
            if literal_code:
                self.assertIn(literal_code, "".join(root.xpath(".//w:t/text()", namespaces=NS)))

    def test_synthetic(self):
        self.check_fixture("math-regression.md", 9, "$a_b$")

    def test_real_e1231(self):
        self.check_fixture("real/e1231-technical-proposal.md", 58)


if __name__ == "__main__":
    unittest.main()
