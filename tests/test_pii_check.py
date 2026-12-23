"""Проверка инструмента pii_check: ловит персональные данные и не ругается на чистое."""
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / 'tools'))

import pii_check  # noqa: E402


class PiiCheckTests(unittest.TestCase):
    """Тестовые значения вымышленные; контрольные суммы подобраны так,
    чтобы инструмент считал их настоящими идентификаторами."""

    def test_inn_checksum(self):
        self.assertTrue(pii_check.inn_checksum_ok('4700000003'))
        self.assertFalse(pii_check.inn_checksum_ok('4700000000'))
        self.assertTrue(pii_check.ogrn_checksum_ok('1104700000008'))
        self.assertFalse(pii_check.ogrn_checksum_ok('1104700000000'))

    def test_placeholder_numbers(self):
        self.assertTrue(pii_check.is_placeholder_number('40700000000000000000'))
        self.assertFalse(pii_check.is_placeholder_number('99998888777766665555'))

    def test_clean_folder_is_clean(self):
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            (folder / 'readme.txt').write_text(
                'Контакты: info@example.ru\nСчёт: 40700000000000000000\n',
                encoding='utf-8')
            (folder / 'app.py').write_text('BASE = Path(__file__).parent\n',
                                           encoding='utf-8')
            self.assertEqual(pii_check.main([str(folder)]), 0)

    def test_service_path_is_found(self):
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            (folder / 'settings.py').write_text(
                'OUT = "/home/ivanov/Desktop/work"\n', encoding='utf-8')
            self.assertEqual(pii_check.main([str(folder)]), 1)

    def test_foreign_email_is_found(self):
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            (folder / 'mail.txt').write_text('почта: lawyer@firmowa.pl\n',
                                             encoding='utf-8')
            self.assertEqual(pii_check.main([str(folder)]), 1)

    def test_real_id_with_checksum_is_found(self):
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            (folder / 'settings.py').write_text("ИНН = '4700000003'\n",
                                                encoding='utf-8')
            self.assertEqual(pii_check.main([str(folder)]), 1)

    def test_repository_itself_is_clean(self):
        """Публикуемая копия не должна содержать персональных данных."""
        self.assertEqual(pii_check.main([str(ROOT)]), 0)


if __name__ == '__main__':
    unittest.main()
