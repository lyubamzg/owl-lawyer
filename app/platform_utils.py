# -*- coding: utf-8 -*-
"""Платформенный слой «Сова-юрист»: пути, открытие файлов, кодировки, шрифты.

Все отличия Linux/Windows собраны здесь — остальным скриптам достаточно
импортировать этот модуль. Только стандартная библиотека (python 3.9+).
"""
import json
import os
import re
import shutil
import subprocess
import sys
import unicodedata
from pathlib import Path

IS_WIN = sys.platform.startswith('win')
BASE = Path(__file__).resolve().parent
WINDOWS_RUNTIME = {}


def _runtime_path(value):
    """Путь из runtime-tools.json; относительный — от корня установки."""
    path = Path(os.path.expandvars(value)).expanduser()
    return path if path.is_absolute() else BASE.parent / path


def tessdata_prefix(directory):
    """Путь к папке моделей OCR в виде, который понимает Tesseract.

    Tesseract под Windows переводит TESSDATA_PREFIX через системную
    ANSI-кодировку: кириллица в абсолютном пути превращается в «?»
    и модели не находятся. Поэтому, когда возможно, отдаём относительный
    путь от рабочей папки программы — он состоит только из ASCII-символов
    и остаётся читаемым в любой системе.
    """
    directory = Path(directory)

    def relative_to_base(target):
        try:
            relative = os.path.relpath(target, BASE)
        except ValueError:
            return ''
        return relative if relative.isascii() else ''

    relative = relative_to_base(directory)
    if relative:
        return relative
    # Запасная копия моделей лежит рядом с tesseract.exe — на случай
    # прямого вызова программы из командной строки.
    local = BASE.parent / 'tools' / 'tesseract' / 'tessdata'
    if local.is_dir():
        relative = relative_to_base(local)
        if relative:
            return relative
    return str(directory)


def configure_windows_tools():
    """Подключить частные OCR/PDF/Office-компоненты, не меняя системный PATH.

    Конфигурация создаётся установщиком либо входит в автономный ZIP.
    Относительные пути позволяют переносить автономную папку куда угодно.
    Повреждённый конфиг не должен мешать запуску программы.
    """
    global WINDOWS_RUNTIME
    WINDOWS_RUNTIME = {}
    if not IS_WIN:
        return {}
    path = BASE.parent / 'runtime-tools.json'
    try:
        data = json.loads(path.read_text(encoding='utf-8-sig'))
    except (OSError, ValueError, TypeError):
        return {}
    if not isinstance(data, dict) or not isinstance(data.get('tool_dirs'), list):
        return {}

    directories = []
    for value in data['tool_dirs']:
        if not isinstance(value, str) or not value.strip():
            continue
        directory = _runtime_path(value.strip())
        if directory.is_dir():
            directories.append(str(directory))
    if directories:
        old = os.environ.get('PATH', '').split(os.pathsep)
        os.environ['PATH'] = os.pathsep.join(dict.fromkeys(directories + old))

    model = data.get('tessdata_dir')
    if isinstance(model, str) and model.strip():
        directory = _runtime_path(model.strip())
        if directory.is_dir():
            os.environ['TESSDATA_PREFIX'] = tessdata_prefix(directory)

    office = data.get('soffice')
    if isinstance(office, str) and office.strip():
        executable = _runtime_path(office.strip())
        if executable.is_file():
            WINDOWS_RUNTIME['soffice'] = str(executable)
    return data


configure_windows_tools()


def ascii_filename(name):
    """Use portable ASCII filenames while retaining Russian document contents."""
    letters = 'абвгдеёжзийклмнопрстуфхцчшщъыьэюя'
    latin = ('a b v g d e yo zh z i y k l m n o p r s t u f kh ts ch sh '
             'shch _ y _ e yu ya').split()
    table = dict(zip(letters, latin))
    table.update({key.upper(): value.capitalize() for key, value in list(table.items())})
    text = ''.join(table.get(char, char) for char in str(name))
    text = unicodedata.normalize('NFKD', text).encode('ascii', 'ignore').decode()
    return re.sub(r'[^A-Za-z0-9._-]+', '-', text).strip('.-') or 'document'


def safe_filename(name):
    """Имя файла по-русски: убираем только недопустимые для файловой системы символы.

    Кириллица сохраняется — Windows и Linux её поддерживают; заменяем лишь
    «/\\:*?"<>|», управляющие символы и пробелы.
    """
    text = re.sub(r'[\\/:*?"<>|\x00-\x1f]+', '-', str(name))
    text = re.sub(r'\s+', '-', text.strip())
    text = re.sub(r'-{2,}', '-', text).strip('.- ')
    return text or 'document'


# ---------------------------------------------------------------- иконка приложения
def icon_path():
    """Иконка окна: сначала рядом с приложением (переносимый пакет),
    затем старое место ~/.local/share/icons (прошлые установки)."""
    new = BASE / 'icons' / 'owl-lawyer.png'
    if new.is_file():
        return new
    return Path.home() / '.local/share/icons/owl-lawyer.png'


# ---------------------------------------------------------------- LibreOffice
def soffice_cmd():
    """Полный путь к LibreOffice на текущей системе."""
    if not IS_WIN:
        for c in ('soffice', 'libreoffice'):
            p = shutil.which(c)
            if p:
                return p
        return 'soffice'  # прежнее поведение: пусть ошибка будет привычной
    configured = WINDOWS_RUNTIME.get('soffice')
    if configured and Path(configured).is_file():
        return configured
    for p in (r'C:\Program Files\LibreOffice\program\soffice.exe',
              r'C:\Program Files (x86)\LibreOffice\program\soffice.exe'):
        if Path(p).exists():
            return p
    return 'soffice.exe'  # может сработать, если LibreOffice добавлен в PATH


def open_in_libreoffice(path):
    subprocess.Popen([soffice_cmd(), str(path)], cwd=str(BASE),
                     stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)


# ---------------------------------------------------------------- открыть папку/файл руками ОС
def reveal(path):
    if IS_WIN:
        os.startfile(str(path))  # noqa: S606
    else:
        subprocess.Popen(['xdg-open', str(path)],
                         stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)


# ---------------------------------------------------------------- дочерние процессы
def child_env():
    """Окружение для дочерних python-процессов: на Windows — UTF-8 вывод."""
    env = dict(os.environ)
    if IS_WIN:
        env.setdefault('PYTHONUTF8', '1')
        env.setdefault('PYTHONIOENCODING', 'utf-8')
    return env


def popen(cmd, **kw):
    """subprocess.Popen с правильной кодировкой вывода на обеих системах."""
    if kw.get('text') and 'encoding' not in kw:
        kw['encoding'] = 'utf-8'
        kw['errors'] = 'replace'
    kw.setdefault('env', child_env())
    return subprocess.Popen(cmd, **kw)  # noqa: S603


# ---------------------------------------------------------------- GUI-шрифты
UI_FONT = ['DejaVu Sans', 'Segoe UI', 'Arial', 'Helvetica']
UI_FONT_MONO = ['DejaVu Sans Mono', 'Consolas', 'Courier New', 'Courier']


def pick_family(tkfont, candidates):
    """Первый из кандидатов, реально установленный в системе."""
    try:
        have = set(tkfont.families())
    except Exception:
        return candidates[0]
    for f in candidates:
        if f in have:
            return f
    return candidates[0]


# ---------------------------------------------------------------- предпроверка инструментов
TOOLS = {
    'pdftoppm': 'poppler-utils (Linux) или poppler-windows (Windows)',
    'tesseract': 'tesseract-ocr + языковой пакет Russian',
    'soffice': 'LibreOffice',
}


def missing_tools():
    """Список неустановленных внешних программ (для понятной ошибки)."""
    missing = []
    for name, hint in TOOLS.items():
        if name == 'soffice':
            ok = bool(shutil.which('soffice') or shutil.which('libreoffice'))
            if IS_WIN and not ok:
                ok = Path(soffice_cmd()).exists()
        else:
            ok = bool(shutil.which(name))
        if not ok:
            missing.append(f'{name} ({hint})')
    return missing


def fix_console():
    """На Windows консоль часто cp866 — переводим вывод python в UTF-8."""
    if not IS_WIN:
        return
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding='utf-8', errors='replace')
        except Exception:  # noqa: BLE001
            pass
