"""Проверка автономного Windows-пакета без изменения рабочих документов."""
from pathlib import Path
import importlib
import os
import platform
import struct
import subprocess
import sys
import traceback

BASE = Path(__file__).resolve().parent
ROOT = BASE.parent
sys.path.insert(0, str(BASE))
for stream in (sys.stdout, sys.stderr):
    try:
        stream.reconfigure(encoding='utf-8', errors='replace')
    except (AttributeError, OSError):
        pass
LINES = []
FAILED = []


def record(name, ok, detail=''):
    LINES.append(f'[{"OK" if ok else "ОШИБКА"}] {name}' + (f': {detail}' if detail else ''))
    if not ok:
        FAILED.append(name)


def command(name, executable, arguments, timeout=30):
    try:
        result = subprocess.run([str(executable), *arguments], capture_output=True,
                                text=True, encoding='utf-8', errors='replace',
                                timeout=timeout)
        output = (result.stdout + result.stderr).strip()
        record(name, result.returncode == 0,
               output.splitlines()[0] if output else f'код {result.returncode}')
    except Exception as exc:
        record(name, False, str(exc))


def main():
    record('64-битный Python 3.11–3.14',
           struct.calcsize('P') == 8 and (3, 11) <= sys.version_info[:2] < (3, 15),
           sys.version.replace('\n', ' '))
    record('Путь с русскими буквами', True, str(ROOT))
    for module in ('openpyxl', 'docx', 'lxml'):
        try:
            loaded = importlib.import_module(module)
            record(f'Библиотека {module}', True, getattr(loaded, '__version__', 'загружена'))
        except Exception as exc:
            record(f'Библиотека {module}', False, str(exc))
    try:
        import tkinter as tk
        window = tk.Tk()
        window.withdraw()
        window.update_idletasks()
        window.destroy()
        record('Графическая библиотека Tkinter', True, f'Tk {tk.TkVersion}')
    except Exception as exc:
        record('Графическая библиотека Tkinter', False, str(exc))

    for module in ('platform_utils', 'features', 'doc_formats',
                   'import_housing', 'generate',
                   'pretension_lib', 'import_pretension', 'generate_pretension',
                   'iss_lib', 'import_iss', 'generate_iss'):
        try:
            importlib.import_module(module)
            record(f'Модуль {module}', True)
        except Exception:
            record(f'Модуль {module}', False, traceback.format_exc(limit=2))

    command('Tesseract OCR', ROOT / 'tools/tesseract/tesseract.exe', ['--version'])
    try:
        result = subprocess.run([str(ROOT / 'tools/tesseract/tesseract.exe'), '--list-langs'],
                                capture_output=True, text=True, encoding='utf-8',
                                errors='replace', timeout=30, cwd=BASE)
        languages = result.stdout + result.stderr
        record('Русская OCR-модель', result.returncode == 0 and
               any(line.strip() == 'rus' for line in languages.splitlines()),
               languages.strip().replace('\r', '').replace('\n', '; '))
    except Exception as exc:
        record('Русская OCR-модель', False, str(exc))
    command('Poppler / pdftoppm', ROOT / 'tools/poppler/pdftoppm.exe', ['-v'])
    command('Poppler / pdftotext', ROOT / 'tools/poppler/pdftotext.exe', ['-v'])
    command('LibreOffice', ROOT / 'tools/libreoffice/program/soffice.com',
            ['--headless', '--version'], timeout=60)

    required = [
        'app/desktop_app.py', 'app/features.json', 'app/data/postal_base.json.gz',
        'app/data/postal_streets.txt.gz', 'app/data/fssp_departments.json',
        'app/input-workbook.xlsx',
        'app/pretension-templates/претензия 1.docx',
        'app/pretension-templates/претензия 2.docx',
        'app/iss-templates/заявление об исполнении судебного приказа.docx',
        'app/iss-templates/заявление об исполнении исполнительного листа.docx',
        'app/iss-templates/сопровод приставу.docx',
        'incoming/demo/ledger-demo.xlsx', 'incoming/demo/f9-demo.pdf',
        'tessdata/rus.traineddata', 'runtime/pythonw.exe',
    ]
    for name in required:
        record(f'Файл {name}', (ROOT / name).is_file())

    text = '\n'.join([
        'СОВА — проверка автономного Windows-пакета',
        f'ОС: {platform.platform()}',
        *LINES,
        '',
        'ИТОГ: ' + ('ВСЕ ПРОВЕРКИ ПРОЙДЕНЫ' if not FAILED
                    else 'НЕ ПРОЙДЕНО: ' + ', '.join(FAILED)),
        '',
    ])
    report = ROOT / 'проверка-пакета.txt'
    report.write_text(text, encoding='utf-8-sig')
    print(text)
    print(f'Отчёт: {report}')
    return 1 if FAILED else 0


if __name__ == '__main__':
    raise SystemExit(main())
