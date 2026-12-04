"""Regression tests for staged publication and independent cache verification."""
from pathlib import Path
from unittest.mock import patch
import subprocess
import tempfile
import unittest
import sys
from zipfile import ZipFile
from lxml import etree

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import converter

class MathPublication(unittest.TestCase):
    def test_poisoned_persistent_cache_rejected(self):
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            with patch.object(converter, "MATH_CACHE_DIR", base / "cache"), patch.object(converter, "ENABLE_PERSISTENT_MATH_CACHE", True):
                for name in ("original", "wrong", "verification", "render"):
                    (base/name).mkdir()
                converter._extract_omml_from_pandoc("x>y", base/"original")
                wrong = converter._extract_omml_from_pandoc("x<y", base/"wrong", use_persistent_cache=False)
                entries = list((base/"cache").rglob("*.xml"))
                self.assertEqual(len(entries), 1)
                entries[0].write_bytes(etree.tostring(wrong))
                rendered = converter._extract_omml_from_pandoc("x>y", base/"render")
                self.assertEqual(converter._math_tree_signature(rendered), converter._math_tree_signature(wrong))
                root = etree.Element("root")
                root.append(rendered)
                source = "$x>y$"
                with self.assertRaisesRegex(RuntimeError, "OMML differs"):
                    converter._verify_math_integrity(root, source, converter._strict_math_source_spans(source), base/"verification")

    def test_postprocess_corruption_preserves_previous_output(self):
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            source = base/"input.md"
            source.write_text("# Test\n\n$x>y$\n", encoding="utf-8")
            output = base/"existing.docx"
            previous = b"previous output sentinel"
            output.write_bytes(previous)
            def corrupt(path):
                with ZipFile(path) as archive:
                    entries = [(item, archive.read(item.filename)) for item in archive.infolist()]
                with ZipFile(path, "w") as archive:
                    for item, data in entries:
                        if item.filename == "word/document.xml":
                            root = etree.fromstring(data)
                            math = next(root.iter(f"{{{converter._MATH_NS}}}oMath"))
                            math.getparent().remove(math)
                            data = etree.tostring(root, encoding="UTF-8", xml_declaration=True)
                        archive.writestr(item, data)
            args = ["converter.py", str(source), "--output", str(output), "--config", str(ROOT/"document_config.json"), "--profile", "technical", "--strict-math", "--no-word-postprocess", "--no-math-cache"]
            with patch.object(sys, "argv", args), patch.object(converter, "_patch_docx_persian_sentence_periods", corrupt):
                self.assertNotEqual(converter.main(), 0)
            self.assertEqual(output.read_bytes(), previous)
            self.assertFalse(list(base.glob(".dpe-publication-*")))

if __name__ == "__main__":
    unittest.main()
