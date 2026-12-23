#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Проверка чтения документов: Сова должна брать любой формат и папки.

Запуск: python3 tests/test_doc_formats.py
"""
import shutil
import sys
import tempfile
import unittest
from pathlib import Path

APP = Path(__file__).resolve().parent.parent / 'app'
sys.path.insert(0, str(APP))

import doc_formats as df          # noqa: E402


class DocFormatsTest(unittest.TestCase):
    def setUp(self):
        self.dir = Path(tempfile.mkdtemp(prefix='sova-formats-'))

    def tearDown(self):
        shutil.rmtree(self.dir, ignore_errors=True)

    def test_supported_extensions(self):
        """Сова читает сканы, фото, Word, Excel и текст."""
        for name in ('a.pdf', 'a.jpg', 'a.jpeg', 'a.png', 'a.tif', 'a.tiff',
                     'a.bmp', 'a.webp', 'a.docx', 'a.doc', 'a.rtf', 'a.odt',
                     'a.xlsx', 'a.xlsm', 'a.xls', 'a.ods', 'a.csv', 'a.txt'):
            self.assertTrue(df.is_document(name), name)
        for name in ('a.zip', 'a.exe', 'a', 'a.pages'):
            self.assertFalse(df.is_document(name), name)

    def test_collect_reads_folder(self):
        """Папка целиком: все документы из неё — в списке, лишнее — в пропущенных."""
        for name in ('приказ.pdf', 'фото.jpg', 'шаблон.docx', 'реестр.xlsx',
                     'текст.txt', 'заметки.zip'):
            (self.dir / name).write_bytes(b'x')
        docs, skipped = df.collect([str(self.dir)])
        names = sorted(p.name for p in docs)
        self.assertEqual(names, ['приказ.pdf', 'реестр.xlsx', 'текст.txt',
                                 'фото.jpg', 'шаблон.docx'])
        self.assertEqual([p.name for p, _ in skipped], ['заметки.zip'])
        self.assertIn('не читает', skipped[0][1])

    def test_collect_reports_missing_file(self):
        docs, skipped = df.collect([str(self.dir / 'нет-такого.pdf')])
        self.assertEqual(docs, [])
        self.assertEqual(skipped[0][1], 'файл не найден')

    def test_csv_becomes_xlsx(self):
        """Реестр в CSV читается так же, как в Excel."""
        source = self.dir / 'реестр.csv'
        source.write_text('ФИО;адрес;сумма\nИванов;Ленинградская;100,50\n',
                          encoding='utf-8')
        target = df.to_xlsx(source, self.dir)
        self.assertTrue(target.exists())
        import openpyxl
        wb = openpyxl.load_workbook(target, data_only=True)
        rows = list(wb.active.iter_rows(values_only=True))
        wb.close()
        self.assertEqual(rows[0][0], 'ФИО')
        self.assertEqual(rows[1][0], 'Иванов')

    def test_text_is_read_as_is(self):
        source = self.dir / 'письмо.txt'
        source.write_text('Текст письма', encoding='utf-8')
        self.assertIn('Текст письма', df.read_text(source, self.dir))

    def test_image_is_read_by_ocr(self):
        """Фотография судебного приказа распознаётся так же, как PDF."""
        if not shutil.which('tesseract'):
            self.skipTest('tesseract не установлен')
        try:
            from PIL import Image, ImageDraw
        except ImportError:
            self.skipTest('PIL не установлен')
        image = Image.new('RGB', (1200, 400), 'white')
        draw = ImageDraw.Draw(image)
        draw.text((40, 120), 'СУДЕБНЫЙ ПРИКАЗ 2-1705/2026', fill='black')
        photo = self.dir / 'приказ.jpg'
        image.save(photo)
        pages = df.ocr_pages(photo, self.dir)
        self.assertEqual(len(pages), 1)
        self.assertTrue(pages[0].strip())


if __name__ == '__main__':
    unittest.main(verbosity=2)
