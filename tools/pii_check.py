#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Проверка публикуемой копии «Совы» на персональные данные.

Запуск:
    python3 tools/pii_check.py                 # сама публикуемая копия
    python3 tools/pii_check.py ПАПКА          # другая папка
    python3 tools/pii_check.py АРХИВ.zip      # собранный пакет
    python3 tools/pii_check.py --books ПАПКА  # сверка с рабочими книгами

Что ищет:
  • файлы рабочих данных, которые попадут в следующий пуш (книги ввода,
    output*, отчёты сверки, бэкапы) — их в репозитории быть не должно;
  • служебные пути (домашние папки, каталоги пользователей Windows);
  • почту, кроме учебных адресов и официальных адресов ФССП;
  • непустые метаданные Office (автор, последний редактор);
  • фамилии и имена из рабочих книг — если указана папка с ними.

В отчёте — только счётчики и имена файлов: сами персональные данные
нигде не печатаются и в отчёт не попадают.

Код возврата: 0 — чисто, 1 — найдены нарушения.
"""
import argparse
import io
import re
import subprocess
import sys
import zipfile
from pathlib import Path

SELF = Path(__file__).resolve()

# Файлы с намеренно подставленными примерами — их содержимое заведомо
# «грязное», поэтому проверка их пропускает.
FIXTURES = {'tests/test_pii_check.py'}

# Сторонние программы внутри пакета (Python, LibreOffice, Tesseract, Poppler):
# там чужие почты и примеры путей — это их исходники, а не данные юриста.
VENDOR_PREFIXES = ('runtime/', 'tools/libreoffice/', 'tools/tesseract/',
                    'tools/poppler/', 'licenses/')


def is_vendor(name):
    """Файл из сторонней программы?"""
    name = name.replace('\\', '/')
    return any(part in name for part in VENDOR_PREFIXES)

# ── рабочие данные юриста: в публикуемой копии их быть не должно ──
WORKING_PATTERNS = [
    re.compile(r'(^|/)output[^/]*/', re.I),
    re.compile(r'(^|/)(housing|pretension|iss)-input[^/]*\.xlsx$', re.I),
    re.compile(r'(^|/)ledger[^/]*\.xlsx$', re.I),
    re.compile(r'(^|/)Портянка[^/]*\.xlsx$', re.I),
    re.compile(r'(^|/)validation-report[^/]*\.txt$', re.I),
    re.compile(r'(^|/)Отчёт-сверки[^/]*\.txt$', re.I),
    re.compile(r'backup', re.I),
    re.compile(r'(^|/)__pycache__/', re.I),
    re.compile(r'\.py[co]$', re.I),
    re.compile(r'\.(bak|tmp)$', re.I),
]
# разрешённые книги: демо-образцы, их можно держать в репозитории
WORKING_ALLOWED = {'input-workbook.xlsx', 'demo-housing.xlsx',
                   'demo-family-questionnaire.xlsx',
                   'demo-consumer-questionnaire.xlsx', 'ledger-demo.xlsx'}

# ── служебные пути ──
PATH_PATTERNS = [
    re.compile(r'/(?:home|Users)/[A-Za-z0-9_.-]+'),
    re.compile(r'[A-Za-z]:\\\\?Users\\\\?[A-Za-z0-9_.-]+'),
    re.compile(r'AppData[/\\]'),
    re.compile(r'/root/[A-Za-z0-9_.-]+'),
]

# ── почта: учебные адреса и официальные адреса ФССП разрешены ──
EMAIL_RE = re.compile(r'[A-Za-z0-9._%+-]+@([A-Za-z0-9.-]+\.[A-Za-z]{2,})')
EMAIL_ALLOWED = ('example.ru', 'example.com', 'example.org', 'fssp.gov.ru')

# ── реквизиты, похожие на настоящие ──
# границы — не буква и не цифра: иначе срезаются куски хешей и идентификаторов
NUMBER_RE = re.compile(r'(?<![0-9A-Za-z])\d{9,20}(?![0-9A-Za-z])')
# служебные части Office: там числа — метрики шрифтов и идентификаторы,
# а не реквизиты
TECHNICAL_PARTS = ('word/fontTable.xml', 'word/webSettings.xml',
                  'word/styles.xml', 'word/settings.xml', 'docProps/')
OFFICE_EXT = ('.docx', '.xlsx')
TEXT_EXT = ('.py', '.txt', '.json', '.md', '.sh', '.bat', '.cmd', '.ps1',
            '.iss', '.yml', '.yaml', '.html', '.xml', '.csv')
SKIP_EXT = ('.gz', '.png', '.jpg', '.jpeg', '.pdf', '.ico', '.pyc', '.doc',
            '.zip', '.exe', '.dll')


def is_placeholder_number(value):
    """Вымышленное значение? Считаем по плотности нулей.

    «40700000000000000000» — да, «99998888777766665555» — нет: префикс
    и «хвост» настоящие, нулей мало.
    """
    zeros = value.count('0')
    length = len(value)
    if length == 9:            # БИК
        return zeros >= 6
    if length == 20:           # расчётный счёт
        return zeros >= 16
    return zeros * 2 >= length


def inn_checksum_ok(value):
    """Верна ли контрольная сумма ИНН (10 или 12 знаков)."""
    digits = [int(c) for c in value]
    if len(digits) == 10:
        coeffs = (2, 4, 10, 3, 5, 9, 4, 6, 8)
        total = sum(d * c for d, c in zip(digits[:9], coeffs))
        return total % 11 % 10 == digits[9]
    if len(digits) == 12:
        c1 = (7, 2, 4, 10, 3, 5, 9, 4, 6, 8)
        c2 = (3, 7, 2, 4, 10, 3, 5, 9, 4, 6, 8)
        n1 = sum(d * c for d, c in zip(digits[:10], c1)) % 11 % 10
        n2 = sum(d * c for d, c in zip(digits[:11], c2)) % 11 % 10
        return n1 == digits[10] and n2 == digits[11]
    return False


def ogrn_checksum_ok(value):
    """Верна ли контрольная сумма ОГРН (13 знаков)."""
    digits = [int(c) for c in value]
    if len(digits) != 13:
        return False
    control = int(''.join(str(d) for d in digits[:12])) % 11 % 10
    return control == digits[12]


def looks_like_real_id(value):
    """Настоящий ИНН/ОГРН отличается вымышленного контрольной суммой."""
    if len(value) in (10, 12) and inn_checksum_ok(value):
        return True
    if len(value) == 13 and ogrn_checksum_ok(value):
        return True
    return False


def texts_of(path):
    """Тексты файла: сам файл либо XML внутри docx/xlsx/zip."""
    try:
        data = path.read_bytes()
    except OSError:
        return []

    suffix = path.suffix.lower()
    if suffix in OFFICE_EXT or data[:2] == b'PK':
        out = []
        try:
            with zipfile.ZipFile(io.BytesIO(data)) as archive:
                for name in archive.namelist():
                    if not name.endswith(('.xml', '.rels', '.txt')):
                        continue
                    if any(name.startswith(part) for part in TECHNICAL_PARTS):
                        continue
                    out.append((name, archive.read(name).decode('utf-8',
                                                                 'replace')))
        except (zipfile.BadZipFile, OSError):
            return []
        return out
    if suffix in SKIP_EXT:
        return []
    return [('', data.decode('utf-8', 'replace'))]


def office_metadata(path):
    """Непустые «автор»/«последний редактор» в docx/xlsx."""
    try:
        with zipfile.ZipFile(path) as archive:
            if 'docProps/core.xml' not in archive.namelist():
                return []
            core = archive.read('docProps/core.xml').decode('utf-8', 'replace')
    except (zipfile.BadZipFile, OSError):
        return []
    found = []
    for tag in ('dc:creator', 'cp:lastModifiedBy'):
        m = re.search(r'<%s>(.*?)</%s>' % (tag, tag), core)
        if m and m.group(1).strip():
            found.append(tag)
    return found


def git_candidates(root):
    """Файлы, которые попадут в следующий пуш (плюс уже добавленные)."""
    names = set()

    def run(args):
        try:
            out = subprocess.run(args, cwd=root, capture_output=True,
                                 text=True, timeout=60)
        except (OSError, subprocess.SubprocessError):
            return ''
        return out.stdout

    for line in run(['git', 'ls-files', '--others', '--exclude-standard']).split('\n'):
        if line.strip():
            names.add(line.strip())
    for line in run(['git', 'diff', '--cached', '--name-only']).split('\n'):
        if line.strip():
            names.add(line.strip())
    return sorted(names)


def git_tracked(root):
    """Файлы, уже лежащие в репозитории."""
    try:
        out = subprocess.run(['git', 'ls-files'], cwd=root, capture_output=True,
                             text=True, timeout=60)
    except (OSError, subprocess.SubprocessError):
        return set()
    return {line.strip() for line in out.stdout.split('\n') if line.strip()}


def real_names(books_dir):
    """ФИО из рабочих книг (для сверки). Пустой список, если книг нет."""
    try:
        import openpyxl
    except ImportError:
        return set(), 'openpyxl не установлен — сверка с рабочими книгами пропущена'
    names = set()
    for path in sorted(Path(books_dir).glob('*.xlsx')):
        try:
            book = openpyxl.load_workbook(path, read_only=True, data_only=True)
        except Exception:
            continue
        for sheet in book.worksheets:
            rows = sheet.iter_rows(values_only=True)
            for row in rows:
                for value in row:
                    if isinstance(value, str):
                        value = re.sub(r'\s+', ' ', value).strip()
                        if (len(value) >= 10 and
                                re.fullmatch(r'[А-ЯЁ][А-ЯЁа-яё .()\-]+', value) and
                                not value.casefold().startswith(('фио ', 'ф.и.о'))):
                            names.add(value.casefold())
    return names, ''


def check_text(text, names):
    """Что нашлось в одном тексте: пути, чужая почта, ФИО, реквизиты."""
    result = {'paths': [], 'emails': [], 'names': [], 'numbers': [], 'ids': []}
    for pattern in PATH_PATTERNS:
        for m in pattern.finditer(text):
            result['paths'].append(m.group(0))
    for m in EMAIL_RE.finditer(text):
        domain = m.group(1).lower()
        if not any(domain == ok or domain.endswith('.' + ok)
                   for ok in EMAIL_ALLOWED):
            result['emails'].append(domain)
    low = text.casefold()
    for name in names:
        if name in low:
            result['names'].append(name)
    for m in NUMBER_RE.finditer(text):
        value = m.group(0)
        if looks_like_real_id(value):
            result['ids'].append(value)
        elif (len(value) in (10, 12, 13, 20) and
                not is_placeholder_number(value)):
            # похоже на ИНН/ОГРН/расчётный счёт — но контрольной суммы
            # у ИНН и ОГРН нет, так что это предупреждение, а не нарушение
            result['numbers'].append(value)
    return result


def main(argv=None):
    parser = argparse.ArgumentParser(
        description='Проверка публикуемой копии «Совы» на персональные данные')
    parser.add_argument('target', nargs='?', default=str(Path(__file__).resolve().parent.parent),
                        help='папка или архив (по умолчанию — корень репозитория)')
    parser.add_argument('--books', help='папка с рабочими книгами для сверки ФИО')
    args = parser.parse_args(argv)

    target = Path(args.target).resolve()
    names = set()
    note = ''
    if args.books:
        names, note = real_names(args.books)
        if not names:
            note = note or 'в папке с рабочими книгами не найдено ни одного ФИО'

    problems = {}
    warnings = {}
    scanned = 0

    def note_problem(kind, where):
        problems.setdefault(kind, set()).add(where)

    def note_warning(kind, where):
        warnings.setdefault(kind, set()).add(where)

    if target.is_dir():
        files = [p for p in sorted(target.rglob('*'))
                 if p.is_file() and '.git/' not in p.as_posix()]
        candidates = set()
        tracked = set()
        in_git = (target / '.git').exists()
        if in_git:
            candidates = set(git_candidates(target))
            tracked = git_tracked(target)
        # рабочие данные опасны, только если они в репозитории или попадут
        # в следующий пуш; файлы, которые git игнорирует, — не опасны
        relevant = tracked | candidates
        for path in files:
            rel = path.relative_to(target).as_posix()
            if path.resolve() == SELF or rel in FIXTURES:
                continue
            if is_vendor(rel):
                continue
            scanned += 1
            # рабочие данные
            base = path.name
            if (base not in WORKING_ALLOWED and
                    any(p.search(rel) for p in WORKING_PATTERNS) and
                    (not in_git or rel in relevant)):
                note_problem('рабочие данные', rel)
            # метаданные Office
            if path.suffix.lower() in OFFICE_EXT:
                for tag in office_metadata(path):
                    note_problem('метаданные Office (%s)' % tag, rel)
            for part, text in texts_of(path):
                found = check_text(text, names)
                where = rel + ((' :: ' + part) if part else '')
                for kind, values in found.items():
                    for value in values:
                        if kind == 'paths':
                            note_problem('служебный путь', where)
                        elif kind == 'emails':
                            note_problem('почта', where)
                        elif kind == 'names':
                            note_problem('ФИО из рабочих книг', where)
                        elif kind == 'ids':
                            note_problem('ИНН/ОГРН с верной контрольной суммой', where)
                        else:
                            note_warning('реквизит, похожий на настоящий', where)
    elif target.suffix.lower() == '.zip':
        with zipfile.ZipFile(target) as archive:
            for info in archive.infolist():
                if info.is_dir():
                    continue
                name = info.filename
                if is_vendor(name):
                    continue
                scanned += 1
                base = Path(name).name
                if base not in WORKING_ALLOWED and any(p.search(name)
                                                       for p in WORKING_PATTERNS):
                    note_problem('рабочие данные', name)
                data = archive.read(info)
                if info.filename.lower().endswith(OFFICE_EXT):
                    try:
                        with zipfile.ZipFile(io.BytesIO(data)) as inner:
                            for member in inner.namelist():
                                if not member.endswith(('.xml', '.txt')):
                                    continue
                                if any(member.startswith(part)
                                       for part in TECHNICAL_PARTS):
                                    continue
                                text = inner.read(member).decode('utf-8', 'replace')
                                found = check_text(text, names)
                                for kind, values in found.items():
                                    for _value in values:
                                        if kind == 'paths':
                                            note_problem('служебный путь', name)
                                        elif kind == 'emails':
                                            note_problem('почта', name)
                                        elif kind == 'names':
                                            note_problem('ФИО из рабочих книг', name)
                                        elif kind == 'ids':
                                            note_problem(
                                                'ИНН/ОГРН с верной контрольной суммой', name)
                                        else:
                                            note_warning(
                                                'реквизит, похожий на настоящий', name)
                    except zipfile.BadZipFile:
                        continue
                elif info.filename.lower().endswith(TEXT_EXT):
                    found = check_text(data.decode('utf-8', 'replace'), names)
                    for kind, values in found.items():
                        for _value in values:
                            if kind == 'paths':
                                note_problem('служебный путь', name)
                            elif kind == 'emails':
                                note_problem('почта', name)
                            elif kind == 'names':
                                note_problem('ФИО из рабочих книг', name)
                            elif kind == 'ids':
                                note_problem(
                                    'ИНН/ОГРН с верной контрольной суммой', name)
                            else:
                                note_warning('реквизит, похожий на настоящий', name)
    else:
        print('Не знаю, что проверять: %s' % target)
        return 2

    print('ПРОВЕРКА ПУБЛИКУЕМОЙ КОПИИ')
    print('Цель: %s' % target)
    print('Проверено файлов: %d' % scanned)
    if names:
        print('ФИО для сверки (из рабочих книг): %d' % len(names))
    if note:
        print('Замечание: %s' % note)
    print()
    for kind in sorted(problems):
        where = sorted(problems[kind])
        print('НАРУШЕНИЕ [%s]: %d — %s' % (kind, len(where),
                                           ', '.join(where[:10])))
    if not problems:
        print('НАРУШЕНИЙ НЕТ')
    for kind in sorted(warnings):
        where = sorted(warnings[kind])
        print('ПРЕДУПРЕЖДЕНИЕ [%s]: %d — %s' % (kind, len(where),
                                                ', '.join(where[:10])))
    if not warnings:
        print('ПРЕДУПРЕЖДЕНИЙ НЕТ')
    print()
    print('ИТОГ: ' + ('НЕ ЧИСТО' if problems else 'ЧИСТО'))
    return 1 if problems else 0


if __name__ == '__main__':
    sys.exit(main())
