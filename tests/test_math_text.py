"""Independent expected text assertions: do not normalize the oracle with converter."""
from pathlib import Path
import sys
import tempfile
import unittest
from lxml import etree

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import converter as c

NS = {'m': c._MATH_NS}

class MathText(unittest.TestCase):
    def test_text_labels_keep_spaces_and_unicode(self):
        with tempfile.TemporaryDirectory() as tmp:
            for latex, expected in (
                (r'\text{Pressure}_{\text{Shell + Combined Feed}} > \text{Pressure}_{\text{Effluent Side}}',
                 ['Pressure', 'Shell + Combined Feed', '>', 'Pressure', 'Effluent Side']),
                (r'\text{سلام جهان}', ['سلام جهان']),
                (r'\text{diff, max}', ['diff, max']),
            ):
                with self.subTest(latex=latex):
                    node = c._extract_omml_from_pandoc(latex, Path(tmp), use_persistent_cache=False)
                    self.assertEqual(node.xpath('.//m:t/text()', namespaces=NS), expected)

    def test_named_operator_not_rewritten_as_letters(self):
        with tempfile.TemporaryDirectory() as tmp:
            latex = r'\operatorname{lim inf}_{x\to 0} f(x)'
            self.assertEqual(c.normalize_math(latex), latex)
            node = c._extract_omml_from_pandoc(latex, Path(tmp), use_persistent_cache=False)
            self.assertIn('liminf', node.xpath('.//m:t/text()', namespaces=NS))
            self.assertTrue(node.xpath('.//m:sSub | .//m:limLow', namespaces=NS))

    def test_real_formula_subscripts(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            latex = r'\text{Pressure}_{\text{Shell + Combined Feed}} > \text{Pressure}_{\text{Effluent Side}}'
            node = c._extract_omml_from_pandoc(latex, root, use_persistent_cache=False)
            self.assertEqual(len(node.xpath('.//m:sSub', namespaces=NS)), 2)
            self.assertIn('Shell + Combined Feed', node.xpath('.//m:t/text()', namespaces=NS))
            self.assertIn('Effluent Side', node.xpath('.//m:t/text()', namespaces=NS))

if __name__ == '__main__':
    unittest.main()
