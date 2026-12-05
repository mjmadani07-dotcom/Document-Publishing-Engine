"""Launcher-specific tests; real conversion uses the unchanged engine."""
from pathlib import Path
import json
import shutil
import subprocess
import sys
import tempfile
import unittest
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import start as launcher


class LauncherTests(unittest.TestCase):
    def test_output_choices_and_no_overwrite(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp); launcher.prepare_folders(root)
            src = root/'input'/'گزارش نمونه.md'; src.write_text('# عنوان', encoding='utf-8')
            self.assertEqual(launcher.output_path(src, 'beside', root), src.with_suffix('.docx'))
            out = launcher.output_path(src, 'output', root)
            self.assertEqual(out.parent, root/'output')
            out.write_bytes(b'old')
            out.with_name(out.stem+'-01.conversion.log').touch()
            self.assertEqual(launcher.output_path(src, 'output', root).name, 'گزارش نمونه-02.docx')
            self.assertEqual(out.read_bytes(), b'old')

    def test_logo_names_and_conflict(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp); launcher.prepare_folders(root)
            folder = root/'logos'
            (folder/'random.png').touch()
            self.assertIsNone(launcher.find_logo(folder, 'employer'))
            (folder/'Employer.PNG').touch()
            self.assertEqual(launcher.find_logo(folder, 'employer'), folder/'Employer.PNG')
            (folder/'employer.jpg').touch()
            with self.assertRaises(ValueError): launcher.find_logo(folder, 'employer')

    def test_config_preservation_and_relative_paths(self):
        from PIL import Image
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp); launcher.prepare_folders(root)
            config = json.loads((ROOT/'document_config.json').read_text(encoding='utf-8'))
            config['profiles']['technical']['fonts']['font_file'] = 'assets/font.ttf'
            path = root/'document_config.json'; path.write_text(json.dumps(config), encoding='utf-8')
            old = path.read_bytes()
            logo = root/'logos'/'employer.png'; Image.new('RGB',(100,50),'white').save(logo)
            session = launcher.session_config(root, 'technical', str(logo))
            self.assertEqual(session['profiles']['technical']['branding']['employer_logo'], str(logo))
            self.assertTrue(session['profiles']['technical']['header']['enabled'])
            self.assertEqual(session['profiles']['technical']['fonts']['font_file'], str(root/'assets'/'font.ttf'))
            self.assertEqual(path.read_bytes(), old)
            self.assertIsNone(launcher.session_config(root,'technical')['profiles']['technical']['branding']['employer_logo'])
            invalid = root/'logos'/'bad.png'; invalid.write_text('invalid', encoding='utf-8')
            with self.assertRaises(Exception): launcher.validate_logo(str(invalid))

    def test_command_preserves_paths_as_separate_arguments(self):
        args = launcher.engine_command(Path('a b.md'), Path('نتیجه.docx'), Path('settings.json'), 'technical','svg',False)
        self.assertIn('a b.md', args); self.assertIn('نتیجه.docx', args)
        self.assertIn('--strict-content', args); self.assertIn('--strict-diagrams', args)
        self.assertIn('--no-word-postprocess', args)
        self.assertEqual(args[0], sys.executable)

    def test_real_conversion_with_logo_and_unicode_paths(self):
        from PIL import Image
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp); launcher.prepare_folders(root)
            shutil.copyfile(ROOT/'document_config.json',root/'document_config.json')
            source = root/'input'/'گزارش آزمایشی.md'
            source.write_text('# گزارش آزمایشی\n\n## بررسی نمونه\n\nمقدار 12,345 kg/h و $x>y$.\n',encoding='utf-8')
            logo = root/'logos'/'employer.png'; Image.new('RGB',(100,50),'#2d4d69').save(logo)
            cfg = root/'session.json'; cfg.write_text(json.dumps(launcher.session_config(root,'technical',str(logo)),ensure_ascii=False),encoding='utf-8')
            out = launcher.output_path(source,'output',root)
            command = launcher.engine_command(source,out,cfg,'technical','graphviz',False)
            result = subprocess.run(command,cwd=ROOT,capture_output=True,encoding='utf-8',errors='replace',timeout=90)
            self.assertEqual(result.returncode,0,result.stdout+result.stderr)
            with ZipFile(out) as z:
                self.assertTrue(any(p.startswith('word/media/') for p in z.namelist()))
                self.assertIn('m:oMath', z.read('word/document.xml').decode())
                headers = [z.read(p) for p in z.namelist() if p.startswith('word/header') and p.endswith('.xml')]
                self.assertTrue(any(b'w:drawing' in p for p in headers))
            self.assertTrue(out.with_suffix('.content-qa.json').is_file())


if __name__ == '__main__':
    unittest.main()
