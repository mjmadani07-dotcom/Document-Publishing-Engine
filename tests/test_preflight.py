"""Pure preflight module regressions, without DOCX rendering."""
from pathlib import Path
import sys
import tempfile
import unittest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import markdown_preflight as p
import converter as c


class Preflight(unittest.TestCase):
    def test_converter_compatibility_exports(self):
        for name in ('_find_latex_math_spans', '_strict_math_source_spans',
                     'inspect_markdown_source', 'read_markdown_with_preflight',
                     'MarkdownPreflightError', '_protect_math_table_pipes'):
            self.assertIs(getattr(c, name), getattr(p, name))

    def test_invalid_controls_report_exact_location(self):
        findings = p.inspect_markdown_source('Title\nABC\x01DEF')
        self.assertEqual(len(findings), 1)
        self.assertEqual((findings[0]['line'], findings[0]['column'], findings[0]['codepoint']), (2, 4, 'U+0001'))
        self.assertFalse(findings[0]['repairable'])

    def test_explicit_repair_does_not_change_source(self):
        raw = b'# Sample\n\n$\x0crac{1}{2}$\n'
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / 'source.md'
            path.write_bytes(raw)
            with self.assertRaises(p.MarkdownPreflightError):
                p.read_markdown_with_preflight(path)
            repaired, count = p.read_markdown_with_preflight(path, repair_corrupted_latex_escapes=True)
            self.assertEqual(count, 1)
            self.assertIn(r'$\frac{1}{2}$', repaired)
            self.assertEqual(path.read_bytes(), raw)

    def test_math_mask_respects_code_and_escaped_dollar(self):
        source = 'Price \\$20; `literal $a_b$`; actual $a_b > c_d$.\n\n```text\n$code$\n```\n'
        spans = p._strict_math_source_spans(source)
        self.assertEqual([source[a:b] for a, b, _ in spans], ['$a_b > c_d$'])


if __name__ == '__main__':
    unittest.main()
