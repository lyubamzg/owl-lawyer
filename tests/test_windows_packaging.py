"""Static checks that required files are present in Windows distributions."""
from pathlib import Path
import unittest

ROOT = Path(__file__).resolve().parents[1]


class WindowsPackagingTests(unittest.TestCase):
    def test_inno_setup_extracts_model_before_installing_it(self):
        text = (ROOT / 'packaging/windows/installer.iss').read_text(encoding='utf-8')
        self.assertIn('Source: "build\\windows\\rus.traineddata"; Flags: dontcopy', text)
        self.assertIn("ExtractTemporaryFile('rus.traineddata')", text)

    def test_all_active_section_assets_are_installed(self):
        text = (ROOT / 'packaging/windows/installer.iss').read_text(encoding='utf-8')
        for source in ('app\\pretension-templates\\*.docx',
                       'app\\iss-templates\\*.docx', 'app\\data\\postal_*.gz'):
            self.assertIn(f'Source: "{source}"', text)

    def test_source_zip_contains_windows_packaging_and_active_templates(self):
        text = (ROOT / 'packaging/build-package.sh').read_text(encoding='utf-8')
        self.assertIn('"$ROOT/packaging"', text)
        self.assertIn('"$ROOT/app/iss-templates"', text)


if __name__ == '__main__':
    unittest.main()
