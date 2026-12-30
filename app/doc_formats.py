#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Единые правила чтения документов для всех разделов Сова-юриста.

Сова читает ЛЮБЫЕ документы, которые приносит юрист:
  * сканы и фотографии — pdf, jpg/jpeg, png, tif/tiff, bmp, webp (OCR tesseract);
  * Word — docx, doc, rtf, odt;
  * Excel — xlsx, xlsm, xls, ods, csv;
  * текст — txt.

Здесь собрано всё, что нужно разным разделам: список поддержанных
форматов, чтение текста из любого файла и приведение офисных форматов
(.doc/.rtf/.odt → .docx, .xls/.ods/.csv → .xlsx) к понятному приложению.
"""
import csv
import re
import subprocess
import tempfile
from pathlib import Path

import platform_utils

BASE = Path(__file__).resolve().parent
OUT_DIR = BASE / 'output' / 'read'

IMAGE_EXT = {'.jpg', '.jpeg', '.png', '.tif', '.tiff', '.bmp', '.webp'}
PDF_EXT = {'.pdf'}
SCAN_EXT = IMAGE_EXT | PDF_EXT
WORD_EXT = {'.docx', '.doc', '.rtf', '.odt'}
EXCEL_EXT = {'.xlsx', '.xlsm', '.xls', '.ods', '.csv'}
TEXT_EXT = {'.txt'}

# Все форматы, которые Сова умеет читать.
DOC_EXT = SCAN_EXT | WORD_EXT | EXCEL_EXT | TEXT_EXT

# Офисные форматы, которые LibreOffice приводит к docx/xlsx.
WORD_CONV_EXT = {'.doc', '.rtf', '.odt'}
EXCEL_CONV_EXT = {'.xls', '.ods'}

# Человеческие названия групп — для подсказок в интерфейсе и журнале.
GROUPS = (
    ('сканы и фото', SCAN_EXT),
    ('Word', WORD_EXT),
    ('Excel', EXCEL_EXT),
    ('текст', TEXT_EXT),
)


def ext_of(path):
    """Расширение файла в нижнем регистре (с точкой)."""
    return Path(path).suffix.lower()


def is_document(path):
    """Файл в формате, который Сова умеет читать."""
    return ext_of(path) in DOC_EXT


def describe(path):
    """Человеческое название формата — для журнала и подсказок."""
    ext = ext_of(path)
    for name, group in GROUPS:
        if ext in group:
            return name
    return ext.lstrip('.') or 'без расширения'


def collect(paths):
    """Разбирает список выбранных путей.

    Возвращает (документы, пропущенные): папки раскрываются, из каждого
    файла берётся содержимое. Пропущенные — (путь, причина), их видно
    в журнале: ни один выбранный файл не исчезает молча.
    """
    docs, skipped = [], []
    for raw in paths:
        path = Path(raw)
        if not path.exists():
            # имя файла рядом с программой (как в папке раздела)
            path = BASE / raw
        if path.is_dir():
            for item in sorted(path.iterdir()):
                if item.name.startswith('.') or item.name.startswith('~'):
                    continue
                if item.is_dir():
                    continue
                if is_document(item):
                    docs.append(item)
                else:
                    skipped.append((item, 'формат %s Сова не читает'
                                    % describe(item)))
            continue
        if not path.exists():
            skipped.append((Path(raw), 'файл не найден'))
            continue
        if is_document(path):
            docs.append(path)
        else:
            skipped.append((path, 'формат %s Сова не читает' % describe(path)))
    return docs, skipped


# ------------------------------------------------------------------ офисные ----
def soffice_convert(src_path, out_ext, out_dir=None):
    """Конвертирует офисный документ через LibreOffice (doc/rtf/odt → docx…)."""
    src_path = Path(src_path)
    out_dir = Path(out_dir or OUT_DIR)
    out_dir.mkdir(parents=True, exist_ok=True)
    subprocess.run([platform_utils.soffice_cmd(), '--headless',
                    '--convert-to', out_ext, '--outdir', str(out_dir),
                    str(src_path)],
                   check=True, capture_output=True,
                   env=platform_utils.child_env())
    produced = out_dir / (src_path.stem + '.' + out_ext)
    if not produced.exists():      # LibreOffice меняет расширение по своему решению
        found = sorted(out_dir.glob(src_path.stem + '.*'))
        produced = found[-1] if found else produced
    if produced.exists():
        destination = produced.with_name(platform_utils.ascii_filename(produced.name))
        if destination != produced:
            produced.rename(destination)
            produced = destination
    return produced


def to_docx(path, out_dir=None):
    """Word любого формата → .docx (свой .docx не трогаем)."""
    path = Path(path)
    if ext_of(path) == '.docx':
        return path
    out_dir = Path(out_dir or OUT_DIR)
    out_dir.mkdir(parents=True, exist_ok=True)
    return soffice_convert(path, 'docx', out_dir)


def to_xlsx(path, out_dir=None):
    """Excel любого формата → .xlsx (csv — напрямую, xls/ods — LibreOffice)."""
    path = Path(path)
    ext = ext_of(path)
    if ext in ('.xlsx', '.xlsm'):
        return path
    out_dir = Path(out_dir or OUT_DIR)
    out_dir.mkdir(parents=True, exist_ok=True)
    if ext == '.csv':
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = 'Список'
        with path.open('r', encoding='utf-8-sig', errors='replace',
                       newline='') as fh:
            sample = fh.read(4096)
            fh.seek(0)
            # русский Excel пишет CSV через «;» — разделитель угадываем сами
            delimiter = ';'
            if sample.count(',') > sample.count(';'):
                delimiter = ','
            elif sample.count('\t') > sample.count(';'):
                delimiter = '\t'
            for row in csv.reader(fh, delimiter=delimiter):
                ws.append(row)
        target = out_dir / (platform_utils.ascii_filename(path.stem) + '.xlsx')
        wb.save(target)
        return target
    return soffice_convert(path, 'xlsx', out_dir)


# --------------------------------------------------------------------- OCR ----
def run_tesseract(img, out_dir=None, psm='4'):
    """Одно изображение → текст (tesseract, русский язык)."""
    img = Path(img)
    out_dir = Path(out_dir or img.parent)
    out_dir.mkdir(parents=True, exist_ok=True)
    out = out_dir / platform_utils.ascii_filename(img.stem)
    # Рабочая папка фиксирована: Tesseract ищет модели по относительному
    # пути, который задан в переменной окружения.
    subprocess.run(['tesseract', str(img), str(out), '-l', 'rus',
                    '--psm', str(psm)],
                   check=True, capture_output=True, cwd=BASE,
                   env=platform_utils.child_env())
    return out.with_suffix('.txt').read_text(encoding='utf-8', errors='replace')


def ocr_pages(path, out_dir=None, psm='6'):
    """Скан или фото → список текстов по страницам.

    PDF распознаётся постранично (pdftoppm 300 dpi), картинка — как есть.
    Каждый вызов работает в своём временном подкаталоге: страницы одного PDF
    не смешиваются с оставшимися страницами другого файла с тем же именем
    («a/scan.pdf» и «b/scan.pdf»), а временные картинки и тексты удаляются.
    """
    path = Path(path)
    out_dir = Path(out_dir or OUT_DIR)
    out_dir.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix='ocr-', dir=str(out_dir)) as td:
        td = Path(td)
        if ext_of(path) == '.pdf':
            subprocess.run(['pdftoppm', '-r', '300', '-gray', '-png',
                            str(path), str(td / 'p')], check=True,
                           stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            images = sorted(td.glob('p-*.png'),
                            key=lambda p: int(re.search(r'p-(\d+)', p.stem).group(1)))
            return [run_tesseract(img, td, psm) for img in images]
        return [run_tesseract(path, td, psm)]


# ------------------------------------------------------------------- текст ----
def xlsx_to_text(path):
    """Все листы книги openpyxl → текст «Лист: ячейки»."""
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    chunks = []
    for wsname in wb.sheetnames:
        ws = wb[wsname]
        chunks.append('=== Лист: %s ===' % wsname)
        for row in ws.iter_rows(values_only=True):
            vals = [str(v) for v in row if v not in (None, '')]
            if vals:
                chunks.append(' | '.join(vals))
    wb.close()
    return '\n'.join(chunks)


def docx_to_text(path):
    """Абзацы и ячейки таблиц .docx (python-docx)."""
    from docx import Document
    doc = Document(str(path))
    chunks = [p.text for p in doc.paragraphs if p.text.strip()]
    for tbl in doc.tables:
        for row in tbl.rows:
            vals = [c.text.strip() for c in row.cells if c.text.strip()]
            if vals:
                chunks.append(' | '.join(vals))
    return '\n'.join(chunks)


def read_text(path, out_dir=None, psm='4'):
    """Текст ЛЮБОГО поддержанного документа.

    pdf/фото → OCR; docx/doc/rtf/odt → Word-текст; xlsx/xls/ods/csv →
    таблица; txt → как есть.
    """
    path = Path(path)
    out_dir = Path(out_dir or OUT_DIR)
    ext = ext_of(path)
    if ext in TEXT_EXT:
        return path.read_text(encoding='utf-8', errors='replace')
    if ext == '.docx':
        return docx_to_text(path)
    if ext in ('.xlsx', '.xlsm'):
        return xlsx_to_text(path)
    if ext == '.csv':
        return path.read_text(encoding='utf-8', errors='replace')
    if ext in WORD_CONV_EXT:
        conv = soffice_convert(path, 'txt', out_dir)
        return conv.read_text(encoding='utf-8', errors='replace')
    if ext in EXCEL_CONV_EXT:
        conv = soffice_convert(path, 'xlsx', out_dir)
        return xlsx_to_text(conv)
    return '\n'.join(ocr_pages(path, out_dir, psm))
