"""Diagram font selection must not silently claim an unavailable family."""
from pathlib import Path
import json
import sys
import tempfile
import unittest
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import converter as c
import diagram_fonts as fonts
from test_process_graphviz import MERGE, parse


class DiagramFonts(unittest.TestCase):
    def test_preferred_font_independent_of_body_font(self):
        with patch.object(fonts, 'installed_family', side_effect=lambda n: n if n in ('Vazirmatn', 'B Nazanin') else None):
            self.assertEqual(fonts.select_font(None, 'B Nazanin')['font_selected'], 'Vazirmatn')
            self.assertEqual(fonts.select_font('B Nazanin', 'B Nazanin')['font_selected'], 'B Nazanin')

    def test_missing_preferred_reports_fallback(self):
        with patch.object(fonts, 'installed_family', side_effect=lambda n: n if n == 'Noto Sans Arabic' else None):
            choice = fonts.select_font(None, 'B Nazanin')
            self.assertEqual((choice['font_requested'], choice['font_selected'], choice['font_selection']),
                             ('Vazirmatn', 'Noto Sans Arabic', 'automatic_fallback'))
            self.assertIn('unavailable', choice['font_warning'])
            with self.assertRaisesRegex(ValueError, 'No installed diagram font'):
                fonts.select_font('Vazirmatn', 'B Nazanin')

    def test_fontconfig_default_substitute_is_not_a_match(self):
        with patch.object(fonts.shutil, 'which', return_value='/usr/bin/fc-match'), patch.object(fonts.subprocess, 'run') as run:
            run.return_value.stdout = 'Noto Sans Arabic,Noto Sans Arabic Regular\n'
            self.assertIsNone(fonts.installed_family('Vazirmatn'))
            self.assertEqual(fonts.installed_family('noto sans arabic'), 'Noto Sans Arabic')

    def test_actual_diagram_report_and_missing_explicit_blocks(self):
        # Force the availability decision, but use the actual installed Noto family and real SVG renderer.
        self.assertIsNotNone(fonts.installed_family('Noto Sans Arabic'))
        with tempfile.TemporaryDirectory() as td:
            base = Path(td); source = base/'input.md'; out = base/'output.docx'
            source.write_text('# نمونه\n\n```text diagram=process_flow direction=TB\n'+MERGE+'```\n', encoding='utf-8')
            args = ['converter.py', str(source), '--config', str(ROOT/'document_config.json'), '--profile', 'technical', '--no-word-postprocess', '--diagram-renderer', 'svg', '--strict-diagrams', '--output', str(out)]
            with patch.object(fonts, 'installed_family', side_effect=lambda n: n if n == 'Noto Sans Arabic' else None):
                with patch.object(sys, 'argv', args):
                    self.assertEqual(c.main(), 0)
                report = json.loads(out.with_suffix('.diagram-report.json').read_text(encoding='utf-8'))['diagrams'][0]
                self.assertEqual(report['font_selected'], 'Noto Sans Arabic')
                self.assertEqual(report['font_requested'], 'Vazirmatn')
                self.assertEqual(report['font_selection'], 'automatic_fallback')
                self.assertTrue(any('Vazirmatn' in w for w in report['warnings']))
                old = out.read_bytes()
                with patch.object(sys, 'argv', args+['--diagram-font', 'Vazirmatn']):
                    self.assertNotEqual(c.main(), 0)
                self.assertEqual(out.read_bytes(), old)

    def tearDown(self):
        c.DIAGRAM_RENDERER = 'graphviz'; c.DIAGRAM_FONT = None; c.STRICT_DIAGRAMS = False; c.STRICT_MATH_MODE = False


if __name__ == '__main__':
    unittest.main()
