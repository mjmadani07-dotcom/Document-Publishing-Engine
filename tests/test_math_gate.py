"""Strict math gate regressions. Requires Pandoc; no Word COM."""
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

NS = {"m": converter._MATH_NS, "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}

class StrictMathGate(unittest.TestCase):
    def run_source(self, source, *, profile="technical", preflight=False):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "source.md"
            output = Path(tmp) / "output.docx"
            path.write_text(source, encoding="utf-8")
            args = [sys.executable, str(ROOT / "converter.py"), str(path),
                    "--config", str(ROOT / "document_config.json"), "--profile", profile,
                    "--strict-math", "--no-word-postprocess", "--no-repair-corrupted-latex-escapes",
                    "--no-math-cache", "--output", str(output)]
            if preflight:
                args.append("--preflight-only")
            run = subprocess.run(args, cwd=ROOT, capture_output=True, encoding="utf-8", errors="replace", timeout=120)
            if not output.is_file():
                return run, None
            with ZipFile(output) as archive:
                return run, etree.fromstring(archive.read("word/document.xml"))

    def test_literal_dollars_and_code(self):
        source = r"""# Test

Price \$20 and \$30; `literal $a_b$`; actual $a_b > c_d$.

```text
$not_math$
```

$$x^2 + y^2 = z^2$$
"""
        run, root = self.run_source(source)
        self.assertEqual(run.returncode, 0, run.stderr + run.stdout)
        self.assertEqual(len(root.xpath(".//m:oMath", namespaces=NS)), 2)
        visible = "".join(root.xpath(".//w:t/text()", namespaces=NS))
        self.assertIn("$20", visible)
        self.assertIn("$30", visible)
        self.assertIn("literal $a_b$", visible)
        self.assertIn("$not_math$", visible)

    def test_malformed_delimiters_preflight(self):
        for source in ("Text $x\n", "Text $x$$\n", "Text $$$x$$$\n",
                       "Text $$x$$\n", "Text $ $\n", "Text $x\nnext $y$\n"):
            with self.subTest(source=source):
                run, root = self.run_source("# Test\n\n" + source, preflight=True)
                self.assertNotEqual(run.returncode, 0)
                self.assertIn("Math source line", run.stderr)
                self.assertIsNone(root)

    def test_zero_equations(self):
        run, root = self.run_source("# Test\n\nNo formulas.\n")
        self.assertEqual(run.returncode, 0, run.stderr)
        self.assertEqual(len(root.xpath(".//m:oMath", namespaces=NS)), 0)
        self.assertIn("Math integrity (pre-save): PASS (0 equations)", run.stdout)

    def test_table_math_pipes_preserved(self):
        source = r"""# Test

| Term | Note |
|---|---|
| $\left|x\right|$ | absolute |
| $\|v\|$ | norm |
"""
        run, root = self.run_source(source)
        self.assertEqual(run.returncode, 0, run.stderr + run.stdout)
        self.assertEqual(len(root.xpath(".//m:oMath", namespaces=NS)), 2)
        self.assertIn("Math integrity (postprocess): PASS (2 equations)", run.stdout)
        self.assertEqual(len(root.xpath(".//w:tbl/w:tr", namespaces=NS)), 3)

    def test_mutated_math_operator_detected(self):
        with tempfile.TemporaryDirectory() as tmp:
            source = "$a > b$"
            spans = converter._strict_math_source_spans(source)
            node = converter._extract_omml_from_pandoc("a < b", Path(tmp))
            root = etree.Element("root")
            root.append(node)
            with self.assertRaisesRegex(RuntimeError, r"line 1, column 1: OMML differs"):
                converter._verify_math_integrity(root, source, spans, Path(tmp))

    def test_tender_profile(self):
        run, root = self.run_source("# Test\n\n## ۱. Test\n\nValue $x_1 > x_2$.\n", profile="tender")
        self.assertEqual(run.returncode, 0, run.stderr + run.stdout)
        self.assertEqual(len(root.xpath(".//m:oMath", namespaces=NS)), 1)

if __name__ == "__main__":
    unittest.main()
