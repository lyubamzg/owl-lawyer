#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Генератор заявлений о выдаче судебных приказов и исковых заявлений
о взыскании задолженности за ЖКУ.

Использование:
    python3 generate.py [input-workbook.xlsx]

Читает книгу ввода (листы «Настройки», «Заявления», «Должники»),
проверяет данные на очевидные ошибки (сверка) и формирует:
  - готовые .docx заявления (по одному файлу на лицевой счёт);
  - registry.xlsx со всеми документами и итогами;
  - validation-report.txt с найденными ошибками и предупреждениями.
"""
import re
import sys
import time
import difflib
from datetime import date, datetime
from pathlib import Path

import openpyxl
import platform_utils
import gosposhlina
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt

try:                       # определение суда и почтового индекса по адресу (ГАС «Правосудие»)
    import sudrf_lookup
except Exception:          # noqa: BLE001 — без модуля генератор работает как раньше
    sudrf_lookup = None

try:                       # запасной источник почтового индекса — сайт «Почты России»
    import postrf_index
except Exception:          # noqa: BLE001
    postrf_index = None

try:                       # локальная база почтовых индексов РФ (работает офлайн)
    import postal_index
except Exception:          # noqa: BLE001
    postal_index = None

try:                       # локальная база судебных участков (резерв подсудности,
    import sudrf_base      # когда ГАС «Правосудие» не отвечает)
except Exception:          # noqa: BLE001
    sudrf_base = None

BASE = Path(__file__).resolve().parent

# ---------------------------------------------------------------- числа ----
UNITS_M = 'один два три четыре пять шесть семь восемь девять'.split()
UNITS_F = 'одна две три четыре пять шесть семь восемь девять'.split()
TEENS = ('десять одиннадцать двенадцать тринадцать четырнадцать '
         'пятнадцать шестнадцать семнадцать восемнадцать девятнадцать').split()
TENS = ['', '', 'двадцать', 'тридцать', 'сорок', 'пятьдесят',
        'шестьдесят', 'семьдесят', 'восемьдесят', 'девяносто']
HUNDREDS = ['', 'сто', 'двести', 'триста', 'четыреста', 'пятьсот',
            'шестьсот', 'семьсот', 'восемьсот', 'девятьсот']


def plural(n, one, few, many):
    if n % 100 in range(11, 20) or n % 10 in (0, 5, 6, 7, 8, 9):
        return many
    if n % 10 == 1:
        return one
    return few


def _words_upto_1000(n, fem=False):
    out = []
    h, t = divmod(n, 100)
    if h:
        out.append(HUNDREDS[h])
    if t // 10 == 1:
        out.append(TEENS[t % 10])
    else:
        if t // 10 >= 2:
            out.append(TENS[t // 10])
        if t % 10:
            out.append((UNITS_F if fem else UNITS_M)[t % 10 - 1])
    return out


def number_words(n):
    """Целое число словами по-русски."""
    if n == 0:
        return 'ноль'
    out = []
    millions, n = divmod(n, 1_000_000)
    thousands, n = divmod(n, 1_000)
    if millions:
        out += _words_upto_1000(millions)
        out.append(plural(millions, 'миллион', 'миллиона', 'миллионов'))
    if thousands:
        out += _words_upto_1000(thousands, fem=True)
        out.append(plural(thousands, 'тысяча', 'тысячи', 'тысяч'))
    if n:
        out += _words_upto_1000(n)
    return ' '.join(out)


def sum_words(x):
    """Сумма в стиле шаблонов: 7237 (Семь тысяч двести тридцать семь) рублей 25 копеек."""
    cents = int(round(float(x) * 100))
    r, k = divmod(cents, 100)
    w = number_words(r).capitalize()
    return (f'{r} ({w}) {plural(r, "рубль", "рубля", "рублей")} '
            f'{k:02d} {plural(k, "копейка", "копейки", "копеек")}')


def fmt_num(x):
    """7237.25 → '7237,25'"""
    cents = int(round(float(x) * 100))
    return f'{cents // 100},{cents % 100:02d}'


def fmt_price(x):
    """7237.25 → '7237,25 рублей'"""
    cents = int(round(float(x) * 100))
    r = cents // 100
    return f'{fmt_num(x)} {plural(r, "рубль", "рубля", "рублей")}'


# фамилии на -ий именительного типа (творительный на -ием: … → …ием)
# склоняются как имена, а прилагательные («Русский» → Русским) — как прилагательные
ADJ_IJ_STEMS = {
    'русск', 'тонк', 'дик', 'лыс', 'мокр', 'рыж', 'хмур', 'тих', 'лих',
    'высок', 'глубок', 'ближн', 'дальн', 'старш', 'молод', 'крепк',
    'широк', 'сладк', 'горьк', 'громк', 'звонк', 'хрупк', 'терпк',
}

# мужские имена на -а/-я, чтобы не принять их за женские
MALE_NAME_A = {
    'илья', 'никита', 'кузьма', 'фома', 'савва', 'лука', 'иса', 'данила',
    'кума', 'мика', 'куна', 'куки',
}


def _ij_is_adjective(low):
    """Фамилия на -ий — прилагательного типа («Русский») или именительного."""
    return low[:-2] in ADJ_IJ_STEMS


def looks_female(fio):
    """Женский пол по ФИО.

    Основной признак — фамилия на -а/-я (мужские фамилии так не кончаются).
    Если фамилия не даёт ответа (несклоняемая на согласную), смотрим имя.
    """
    parts = str(fio or '').split()
    if not parts:
        return False
    if parts[0].lower().endswith(('а', 'я')):
        return True
    if len(parts) > 1:
        name = parts[1].lower()
        if name.endswith(('а', 'я')) and name not in MALE_NAME_A:
            return True
    return False


def surname_case(surname, fem, case='gen'):
    """Падеж фамилии.

    case='gen' — родительный: Иванов→Иванова, Морозова→Морозовой
    (в «ПРОШУ» судебного приказа: «на имя Фамилия И.О.»).
    case='ins' — творительный: Иванов→Ивановым, Фомин→Фоминым, Морозова→Морозовой
    (в «ПРОШУ» иска: «Взыскать с Фамилия И.О.»).
    """
    s = surname.strip()
    low = s.lower()
    if case == 'ins':
        if fem:
            if low.endswith('ая'):
                return s[:-2] + 'ой'
            if low.endswith('яя'):
                return s[:-2] + 'ей'
            if low.endswith(('а', 'я')):
                return s[:-1] + 'ой'
            return s  # -й/-е и прочие не склоняются
        if low.endswith(('ов', 'ев', 'ёв', 'ин', 'ын')):
            return s + 'ым'
        if low.endswith('ый'):
            return s[:-2] + 'ым'      # -ый: …ым
        if low.endswith('ий'):
            # -ий именительного типа (… → …ием) склоняется как имя,
            # прилагательные («Русский» → Русским) — как прилагательные
            return s[:-2] + ('им' if _ij_is_adjective(low) else 'ием')
        if low.endswith(('ский', 'цкий', 'ой')):
            return s[:-2] + 'им'
        if low.endswith('ь'):
            return s[:-1] + 'ём'
        return s          # не склоняется (фамилия на согласную)
    if fem:
        if low.endswith(('ая',)):
            return s[:-2] + 'ой'
        if low.endswith(('яя', 'ь')):
            return s[:-2] + 'ей' if low.endswith('яя') else s
        if low.endswith(('а', 'я')):
            return s[:-1] + 'ой'
        return s  # -их/-ых и прочие не склоняются
    if low.endswith(('ов', 'ев', 'ёв', 'ин', 'ын')):
        return s + 'а'
    if low.endswith(('ский', 'цкий')):
        return s[:-2] + 'ого'
    if low.endswith('ий'):
        return s[:-2] + ('ого' if _ij_is_adjective(low) else 'ия')
    if low.endswith(('ой', 'ый')):
        return s[:-2] + 'ого'
    if low.endswith('ь'):
        return s[:-1] + 'я'          # -ь на -я
    return s                        # не склоняется (фамилия на согласную)


PAREN_RE = re.compile(r'\s*\([^()]*\)')


def clean_fio(fio):
    """Убирает девичью фамилию в скобках: «Иванова (Девичья) И.Г.» → «Иванова И.Г.»."""
    return PAREN_RE.sub('', fio).strip()


# выдуманные «Примерная область, Примерный район» в адрес не попадают:
# адрес берётся из справки Ф-9 (см. import_housing.parse_f9_addr_parts)
PLACEHOLDER_ADDR_RE = re.compile(
    r'(?i)(?:Примерн(?:ая|ой|ого|ые|ый|ое)\s+(?:область|район)\s*,?\s*)+')


def clean_addr(addr):
    """Адрес для документа: без выдуманных «Примерная область/Примерный район»."""
    a = re.sub(r'\s+', ' ', str(addr or '')).strip()
    a = PLACEHOLDER_ADDR_RE.sub('', a).strip(' ,;')
    return a


def fio_short(fio, fem, case='gen'):
    """Иванов Иван Иванович → Иванова И.И. (в нужном падеже для ПРОШУ)."""
    parts = clean_fio(fio).split()
    if len(parts) == 2 and '.' in parts[1]:
        # «Фомин А.Н.» — ответчик из «Портянки» с инициалами: фамилию
        # склоняем, инициалы оставляем («на имя Фомина А.Н.»)
        return f'{surname_case(parts[0], fem, case)} {parts[1]}'
    if len(parts) < 3:   # лицо графы Ф-9 без полных данных в «Должники» — оставляем как есть
        return fio
    fam = surname_case(parts[0], fem, case)
    return f'{fam} {parts[1][0]}.{parts[2][0]}.'


def fio_nom_short(fio):
    """Иванов Иван Иванович → Иванов И.И. (им. падеж, для имён файлов/реестра)."""
    parts = clean_fio(fio).split()
    if len(parts) >= 3:
        return f'{parts[0]} {parts[1][0]}.{parts[2][0]}.'
    return ' '.join(parts)


# документ на умершего подаётся на неизвестных наследников умершего
UNKNOWN_HEIRS = 'Неизвестные наследники'


def heirs_name(fio):
    """«Иванов Иван Иванович» → «Неизвестные наследники Иванов Иван Иванович»."""
    return f'{UNKNOWN_HEIRS} {fio}'


def person_short(p, case='gen'):
    """ФИО для графы «ПРОШУ»: «на имя неизвестных наследников Иванова И.И.»."""
    if p.get('deceased'):
        return f'неизвестных наследников {fio_short(p["deceased_fio"], p["fem"], case)}'
    return fio_short(p['fio'], p['fem'], case)


def person_short_nom(p):
    """ФИО для имени файла и реестра (им. падеж)."""
    if p.get('deceased'):
        return f'{UNKNOWN_HEIRS} {fio_nom_short(p["deceased_fio"])}'
    return fio_nom_short(p['fio'])


# ---------------------------------------------------------------- чтение ----
def parse_date(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if v is None or str(v).strip() == '':
        return None
    s = str(v).strip().strip(' .г')
    for f in ('%d.%m.%Y', '%d.%m.%y', '%Y-%m-%d'):
        try:
            return datetime.strptime(s, f).date()
        except ValueError:
            pass
    return None


def fmt_date(d):
    return f'{d:%d.%m.%Y}' if d else ''


# Одно число целиком: «1 234,56», «-125,40», «125.4», «1 000 руб.», «500 ₽».
# Пробелы внутри — только как разделитель тысяч (по три цифры).
_SUM_FMT_RE = re.compile(
    r'^[+-]?(?:\d{1,3}(?: \d{3})+|\d+)(?:[.,]\d{1,2})?(?: ?(?:₽|руб\.?|р\.?))?$',
    re.IGNORECASE)


def parse_sum(v):
    """Сумма из ячейки → float (знак сохраняется) или None.

    Строка должна целиком походить на одно число. Раньше из строки выкидывалось
    всё, кроме цифр и точки: «-125,40» превращалось в +125,40, а диапазон
    «10–20» — в 1020. Теперь непонятная запись возвращает None и попадает
    в ошибки — её поправят вручную.
    """
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(' ', ' ').replace(' ', ' ')
    s = s.replace('−', '-')          # типографский минус
    if not s:
        return None
    if not _SUM_FMT_RE.match(s):
        return None
    s = s.replace(' ', '')
    s = re.sub(r'(?i)(₽|руб\.?|р\.?)$', '', s)
    s = s.replace(',', '.')
    if s.count('.') > 1:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def cell_str(v):
    if v is None:
        return ''
    return str(v).strip()


# «госпошлина не указана» в таблице расчёта: пустая ячейка, прочерк или
# словесная пометка вместо суммы. Тогда пошлину считает Сова.
FEE_NOT_SET = {'', '-', '—', '–', 'нет', 'н/д', 'нд', 'не рассчитана',
               'не рассчитано', 'не указана', 'не указано', 'не посчитана'}


def fee_not_set(value):
    return cell_str(value).lower().replace('ё', 'е').strip(' .') in FEE_NOT_SET


CYR = re.compile('[а-яёА-ЯЁ]')
LAT = re.compile('[a-zA-Z]')
FIO_RE = re.compile(r'^[А-ЯЁ][а-яё\-]+(?:\s*\([^()]{1,40}\))? [А-ЯЁ][а-яё\-]+ [А-ЯЁ][а-яё\-]+$')
# «Фамилия Имя» без отчества — в справках Пример («Фамилия Имя»)
FIO2_RE = re.compile(r'^[А-ЯЁ][а-яё\-]+ [А-ЯЁ][а-яё\-]+$')
# «Фамилия И.О.» — так ответчик записан в самой «Портянке» («Фомин А.Н.»):
# документ собирается с этим именем, юрист дописывает отчество вручную
FIO_INIT_RE = re.compile(r'^[А-ЯЁ][а-яё\-]+ [А-ЯЁ]\.[А-ЯЁ]\.$')


def load_workbook_data(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    for name in ('Настройки', 'Заявления', 'Должники'):
        if name not in wb.sheetnames:
            sys.exit(f'В книге нет листа «{name}». Пересоздайте её: python3 create_workbook.py')

    cfg = {}
    for row in wb['Настройки'].iter_rows(min_row=2, values_only=True):
        if row and cell_str(row[0]):
            cfg[cell_str(row[0]).lower().replace(' ', '_')] = cell_str(row[1] if len(row) > 1 else None)

    claims, debtors = [], []
    ws = wb['Заявления']
    headers = [cell_str(c.value) for c in ws[1]]
    for i, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if not row or all(v is None or str(v).strip() == '' for v in row):
            continue
        d = dict(zip(headers, row))
        d['_row'] = i
        claims.append(d)
    ws = wb['Должники']
    headers = [cell_str(c.value) for c in ws[1]]
    for i, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if not row or all(v is None or str(v).strip() == '' for v in row):
            continue
        d = dict(zip(headers, row))
        d['_row'] = i
        debtors.append(d)
    f9 = {}
    if 'Ф-9 справки' in wb.sheetnames:   # привязанные сканы справок (из импорта «Портянки»)
        ws = wb['Ф-9 справки']
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row or not cell_str(row[0] if row else None):
                continue
            f9.setdefault(cell_str(row[0]), []).append({
                'file': cell_str(row[1] if len(row) > 1 else None),
                'page': cell_str(row[2] if len(row) > 2 else None),
                'text': cell_str(row[3] if len(row) > 3 else None),
                'graph': cell_str(row[4] if len(row) > 4 else None)})
    return cfg, claims, debtors, f9


# ------------------------------------------------ графы Ф-9 (СП: только они) ----
def fio_key(s):
    """Ключ сравнения ФИО: «Гаврилов Пётр Степанович» == «Гаврилов П.С.» == «гаврилов пс»."""
    parts = [x for x in re.split(r'[\s,;]+', str(s)) if x]
    if not parts:
        return ''
    inits = ''
    for tok in parts[1:4]:
        t = tok.replace('.', '')
        if not t:
            continue
        if len(t) <= 3 and t.isalpha() and (t.islower() or t.isupper()):
            inits += t.lower()      # \u0438\u043d\u0438\u0446\u0438\u0430\u043b\u044b: \u00ab\u043f\u0441\u00bb, \u00ab\u041f\u0421\u00bb, \u00ab\u041f.\u0421.\u00bb
        else:
            inits += t[:1].lower()
    return parts[0].lower().replace('\u00b7', '') + '_' + inits


def age_years(dr, on=None):
    on = on or date.today()
    return on.year - dr.year - ((on.month, on.day) < (dr.month, dr.day))


def same_fio(a, b):
    """То же ли лицо: те же инициалы и похожие фамилии.

    Фамилии иногда расходятся на одну букву («Образцова»/«Образцов»,
    «Иванова»/«Иванов») — такие строки относятся к одному человеку.
    """
    ka, kb = fio_key(a), fio_key(b)
    if not ka or not kb:
        return False
    if ka == kb:
        return True
    fa, _, ia = ka.partition('_')
    fb, _, ib = kb.partition('_')
    if ia != ib or not ia:
        return False
    return difflib.SequenceMatcher(None, fa, fb).ratio() >= 0.72


# возраст, с которого человек считается совершеннолетним
MINOR_AGE = 18


def fem_heuristic(fio):
    return looks_female(fio)


def _norm_fio_text(s):
    """ФИО для точного сравнения: регистр, «ё», лишние пробелы и точки не важны."""
    return re.sub(r'\s+', ' ', cell_str(s)).lower().replace('ё', 'е').strip(' .')


def match_graph_person(gname, persons):
    """Найти лицо из графы Ф-9 среди отобранных persons → (person | None, ambiguous).

    Точное полное ФИО важнее общих инициалов: «Иванов Илья Павлович» из графы
    не подменяется «Ивановым Иваном Петровичем». Если подходят несколько
    разных людей (одинаковые фамилия и инициалы) — (None, True): выбирать
    «первого попавшегося» нельзя, заявление уходит на ручную проверку.
    """
    g_norm = _norm_fio_text(gname)
    exact = [q for q in persons if _norm_fio_text(q['fio']) == g_norm]
    if len(exact) == 1:
        return exact[0], False
    if len(exact) > 1:
        return None, True
    key = fio_key(gname)
    same = [q for q in persons if fio_key(q['fio']) == key]
    if len(same) == 1:
        return same[0], False
    if len(same) > 1:
        return None, True
    return None, False


DEATH_IN_F9_RE = re.compile(r'(?i)выписан[аи]?\s+по\s+смерти')
HEIR_DEAD_RE = re.compile(
    r'Выдана\s+гр[а-яё.]*\s+([А-ЯЁ][^\n(]{3,70}?)[\s(]*\(?\s*умер\w*', re.IGNORECASE)


def f9_dead_subject(text):
    """ФИО умершего, на которого выдана справка Ф-9 (или '').

    Нужен, чтобы умерший «хозяин» справки не попал в документ нанимателя
    как совершеннолетний член семьи."""
    text = str(text or '')
    hm = HEIR_DEAD_RE.search(text)
    if hm:
        fio = re.sub(r'\s*\d{2}[.,]\d{2}[.,]\d{4}.*$', '', hm.group(1))
        return re.sub(r'\s+', ' ', fio).strip()
    m = DEATH_IN_F9_RE.search(text)
    if not m:
        return ''
    hm = re.search(r'Гр\.?\s+([А-ЯЁ][^\n]{3,80})', text[:m.start()])
    if hm:
        fio = re.sub(r'\s*\d{2}[.,]\d{2}[.,]\d{4}.*$', '', hm.group(1))
        return re.sub(r'\s+', ' ', fio).strip()
    return ''


def resolve_graph_person(gname, dlist, warnings, ls):
    """Лицо из графы Ф-9 → словарь person; паспорт/др.р. подтягиваются из листа «Должники».

    Сначала ищем точное совпадение полного ФИО, затем единственное совпадение
    по фамилии и инициалам. Если подходят несколько человек — не угадываем:
    предупреждаем и берём имя из графы без паспортных данных.
    """
    g_norm = _norm_fio_text(gname)
    exact = [dd for dd in dlist if _norm_fio_text(dd.get('ФИО полностью')) == g_norm]
    if len(exact) > 1:
        warnings.append(f'ЛС {ls}: на листе «Должники» несколько строк с ФИО «{gname}» — взята первая.')
        exact = exact[:1]
    pick = None
    if len(exact) == 1:
        pick = exact[0]
    else:
        key = fio_key(gname)
        cands = [dd for dd in dlist if fio_key(cell_str(dd.get('ФИО полностью'))) == key]
        if len(cands) == 1:
            pick = cands[0]
        elif len(cands) > 1:
            warnings.append(f'ЛС {ls}: в графе Ф-9 «{gname}» подходят несколько человек с листа '
                            '«Должники» (' + '; '.join(cell_str(x.get('ФИО полностью')) for x in cands)
                            + ') — документ собран по имени из графы, допишите данные вручную.')
    if pick is None:
        warnings.append(f'ЛС {ls}: лицо из графы Ф-9 «{gname}» не найдено на листе «Должники» — '
                        'допишите его там полностью (дата рождения, паспорт) и перезапустите сбор.')
        return {'fio': gname, 'fem': fem_heuristic(gname), 'dr': None, 'place': '', 'pasport': ''}
    full = cell_str(pick.get('ФИО полностью'))
    return {'fio': full, 'fem': fem_heuristic(full), 'dr': parse_date(pick.get('Дата рождения')),
            'place': cell_str(pick.get('Место рождения')),
            'pasport': cell_str(pick.get('Паспорт (кем и когда выдан)'))}


# ---------------------------------------------------------------- сверка ----
def normalize_claims(claims, debtors, errors, warnings, f9=None, auto_court=False):
    norm = []
    seen_ls = {}
    by_ls_deb = {}
    for d in debtors:
        by_ls_deb.setdefault(cell_str(d.get('Лицевой счёт')), []).append(d)

    bad_claim = {}   # строка листа «Заявления» → {'num': №, 'errors': [ошибки]} — такие
                     # заявления не собираются, остальные формируются без них (частичная
                     # генерация). Ключ — номер строки, а не отображаемый №: две строки
                     # с одинаковым № не должны исключать друг друга.

    for c in claims:
        row = c['_row']
        n = cell_str(c.get('№')) or str(len(norm) + 1)
        claim_errors = []

        def err(msg):
            claim_errors.append(msg)

        typ = cell_str(c.get('Тип документа')).upper()
        cat = cell_str(c.get('Категория')).lower()
        ls = cell_str(c.get('Лицевой счёт'))
        # ответчик заявления (ставит импорт «Портянки»): у одного лицевого
        # счёта плательщиков несколько, у каждого своя сумма долга, поэтому
        # на каждого — отдельный документ
        resp_names = [x.strip() for x in cell_str(c.get('Ответчик (из портянки)')).split(';')
                      if x.strip()]
        # должник умер (в справке Ф-9 «выписан по смерти») — документ подаётся
        # на неизвестных наследников умершего
        dead_note = cell_str(c.get('Ответчик умер'))
        if typ not in ('СП', 'ИСК'):
            err(f'Заявление {n} (строка {row}): тип документа «{typ or "не указан"}» — укажите СП или ИСК.')
        if cat not in ('наниматель', 'собственник'):
            err(f'Заявление {n} (строка {row}): категория «{cat or "не указана"}» — укажите наниматель или собственник.')
        if not ls:
            err(f'Заявление {n} (строка {row}): не указан лицевой счёт.')
        else:
            # в ключ входит и период задолженности: один и тот же ответчик по
            # одному лицевому счёту может быть заявлен дважды — за разные
            # периоды (это два разных требования, а не дубль строки)
            per = (cell_str(c.get('Долг: с')), cell_str(c.get('Долг: по')))
            ls_key = (ls, per, tuple(sorted(resp_names))) if resp_names else (ls, per)
            if ls_key in seen_ls:
                per_txt = f'{per[0]}–{per[1]}' if per[0] or per[1] else 'без периода'
                if resp_names:
                    err(f'Заявление {n} (строка {row}: ЛС {ls}, ответчик {", ".join(resp_names)}, '
                        f'период {per_txt}) повторяет строку {seen_ls[ls_key]} — тот же ответчик по '
                        'этому лицевому счёту за тот же период заявлен дважды, разберитесь до '
                        'формирования.')
                else:
                    err(f'Заявление {n} (строка {row}: ЛС {ls}, период {per_txt}) повторяет строку '
                        f'{seen_ls[ls_key]} — лицевой счёт используется в двух заявлениях, разберитесь '
                        'до формирования.')
            else:
                seen_ls[ls_key] = row
        if not cell_str(c.get('Суд (шапка)')):
            if auto_court:
                warnings.append(f'Заявление {n} (строка {row}): суд не указан — будет определён '
                                'по адресу ответчика (ГАС «Правосудие»).')
            else:
                err(f'Заявление {n} (строка {row}): не указан суд.')
        elif 'пример' in cell_str(c.get('Суд (шапка)')).lower():
            if auto_court:
                warnings.append(f'Заявление {n} (строка {row}): в шапке условный суд '
                                f'«{cell_str(c.get("Суд (шапка)"))}» — он будет заменён на суд, '
                                'определённый по адресу ответчика (ГАС «Правосудие»).')
            else:
                warnings.append(f'Заявление {n} (строка {row}): в шапке условный суд '
                                f'«{cell_str(c.get("Суд (шапка)"))}» — для подачи укажите настоящий '
                                'участок: лист «Справочник ЛС» или настройка «суд (шапка)».')
        if not cell_str(c.get('Адрес регистрации')):
            err(f'Заявление {n} (строка {row}): не указан адрес регистрации.')

        dates, sums = {}, {}
        for col, key in (('По состоянию на', 'sost'), ('Долг: с', 'd1'), ('Долг: по', 'd2'),
                         ('Пени: с', 'p1'), ('Пени: по', 'p2')):
            dates[key] = parse_date(c.get(col))
            if c.get(col) not in (None, '') and dates[key] is None:
                err(f'Заявление {n} (строка {row}): не распознана дата в поле «{col}»: «{c.get(col)}». Формат: ДД.ММ.ГГГГ.')
        for col, key in (('Долг, руб.', 'dolg'), ('Пени, руб.', 'peni')):
            sums[key] = parse_sum(c.get(col))
            if sums[key] is None:
                err(f'Заявление {n} (строка {row}): не распознана сумма в поле «{col}»: «{c.get(col)}».')
        raw_posh = cell_str(c.get('Госпошлина, руб.'))
        sums['poshlina'] = parse_sum(raw_posh)
        if sums['poshlina'] is None and not fee_not_set(raw_posh):
            err(f'Заявление {n} (строка {row}): не распознана сумма в поле '
                f'«Госпошлина, руб.»: «{raw_posh}».')

        for key, label in (('dolg', 'Долг, руб.'), ('peni', 'Пени, руб.'),
                           ('poshlina', 'Госпошлина, руб.')):
            if sums.get(key) is not None and sums[key] < 0:
                err(f'Заявление {n} (строка {row}): отрицательная сумма в поле «{label}»: '
                    f'{sums[key]:.2f}. Проверьте знак.')
        if dates.get('d1') and dates.get('d2') and dates['d1'] > dates['d2']:
            err(f'Заявление {n} (строка {row}): «Долг: с» позже «Долг: по».')
        if dates.get('p1') and dates.get('p2') and dates['p1'] > dates['p2']:
            err(f'Заявление {n} (строка {row}): «Пени: с» позже «Пени: по».')
        if dates.get('p2') and dates.get('sost') and dates['p2'] > dates['sost']:
            warnings.append(f'Заявление {n} (строка {row}): конец периода пени позже даты «По состоянию на».')
        for col in ('По состоянию на', 'Долг: с', 'Долг: по'):
            if c.get(col) in (None, ''):
                err(f'Заявление {n} (строка {row}): не заполнено обязательное поле «{col}».')
        if (sums.get('peni') or 0) > 0 and (dates.get('p1') is None or dates.get('p2') is None):
            err(f'Заявление {n} (строка {row}): указано пени, но не заполнен период пени («Пени: с» / «Пени: по»).')
        if dates.get('d2') and dates.get('sost') and dates['d2'] > dates['sost']:
            warnings.append(f'Заявление {n} (строка {row}): конец периода долга позже даты «По состоянию на».')

        if typ == 'СП' and sums.get('dolg') and sums['dolg'] + (sums.get('peni') or 0) > 500_000:
            err(f'Заявление {n} (строка {row}): долг+пени превышают 500 000 ₽ — судебный приказ невозможен (ст. 121 ГПК РФ), нужен иск.')
        if typ == 'ИСК' and sums.get('dolg') and sums['dolg'] + (sums.get('peni') or 0) <= 500_000 \
                and not cell_str(c.get('Отмена СП (да/нет)')).lower().startswith('да'):
            warnings.append(f'Заявление {n} (строка {row}): собрано исковое заявление, хотя долг с пеней '
                            'не превышает 500 000 ₽ и отмена судебного приказа не отмечена — '
                            'проверьте: по общему правилу достаточно судебного приказа.')

        cena = parse_sum(c.get('Цена иска, руб.'))
        if cena is not None and cena < 0:
            err(f'Заявление {n} (строка {row}): отрицательная цена иска: {cena:.2f}.')
        auto_cena = (sums.get('dolg') or 0) + (sums.get('peni') or 0)
        if cena is not None and sums.get('dolg') is not None:
            if abs(cena - auto_cena) > 0.011:
                warnings.append(f'Заявление {n} (строка {row}): указанная цена иска {cena:.2f} ≠ долг + пени ({auto_cena:.2f}). Проверьте.')
        # Госпошлина: если бухгалтерия её не посчитала (ячейка пустая или
        # прочерк) — считаем сами по официальной шкале судов общей юрисдикции
        # (пп. 1–2 п. 1 ст. 333.19 НК РФ). Указанную в расчёте сумму не трогаем.
        if sums.get('poshlina') is None and fee_not_set(raw_posh):
            price_for_fee = cena if cena is not None else auto_cena
            sums['poshlina'] = gosposhlina.fee_for(price_for_fee, typ)
            warnings.append(f'Заявление {n} (строка {row}): госпошлина не указана — '
                            f'рассчитана автоматически: {sums["poshlina"]} ₽ '
                            f'при цене иска {price_for_fee:.2f} ₽ '
                            f'({gosposhlina.formula_note(typ)}). Проверьте по платёжке.')

        # лица из графы «собственник/наниматель» справки Ф-9 (объединяем все её строки)
        graphs = []
        for ent in (f9 or {}).get(ls, []):
            if ent.get('graph'):
                graphs += [g.strip() for g in str(ent['graph']).split(';') if g.strip()]
        graphs = list(dict.fromkeys(graphs))
        # НАНИМАТЕЛЬ (правило юриста): в документ включаются наниматель и все
        # совершеннолетние члены его семьи, указанные в справке Ф-9.
        tenant_mode = cat == 'наниматель'
        dead_f9 = []
        if tenant_mode:
            for ent in (f9 or {}).get(ls, []):
                dfio = f9_dead_subject(ent.get('text') or '')
                if dfio:
                    dead_f9.append(dfio)
        # для остальных категорий (собственник) — как раньше: если в заявлении
        # указан ответчик из портянки, документ собирается только на него
        sp_graph_mode = typ == 'СП' and bool(graphs) and not resp_names and not tenant_mode
        isk_graph_mode = typ == 'ИСК' and bool(graphs) and not resp_names and not tenant_mode
        if sp_graph_mode and len(graphs) > 1:
            warnings.append(f'Заявление {n} (ЛС {ls}): {len(graphs)} лиц(а) в графе Ф-9 — '
                            'судебный приказ формируется ОТДЕЛЬНО на каждого.')
        if isk_graph_mode:
            warnings.append(f'Заявление {n} (ЛС {ls}): из Ф-9 взяты собственник/наниматель '
                            '(графа) и совершеннолетние зарегистрированные — одним иском.')
        if resp_names and len(graphs) > 1 and not tenant_mode:
            others = [g for g in graphs if not any(same_fio(g, rn) for rn in resp_names)]
            if others:
                warnings.append(f'Заявление {n} (ЛС {ls}): в графе Ф-9 ещё лица ('
                                + ', '.join(others) + ') — документ собран только на ответчика '
                                + ', '.join(resp_names) + '; по остальным заявлений нет.')
        graph_keys = {fio_key(g) for g in graphs}

        # должники по ЛС
        dlist = by_ls_deb.get(ls, [])
        if not dlist:
            if sp_graph_mode or isk_graph_mode:
                warnings.append(f'Заявление {n} (ЛС {ls}): на листе «Должники» нет строк — '
                                'лица взяты только из графы Ф-9, паспортные данные не заполнены. '
                                'Перезапустите импорт, чтобы дописать.')
            else:
                err(f'Заявление {n} (строка {row}): по ЛС «{ls}» на листе «Должники» нет ни одной записи.')
        persons = []
        fios = set()
        found_resp = set()
        dead_resp = []          # наниматель скончался — в документ не включается
        for dd in dlist:
            fio = re.sub(r'\s+', ' ', cell_str(dd.get('ФИО полностью')))
            pol = cell_str(dd.get('Пол')).lower()[:1]
            fem = pol == 'ж' or (pol != 'м' and looks_female(fio)) if fio else False
            graph_mode = sp_graph_mode or isk_graph_mode
            dr = parse_date(dd.get('Дата рождения'))
            # ответчик заявления (из портянки) — входит в документ всегда
            is_resp = bool(resp_names) and any(same_fio(fio, rn) for rn in resp_names)
            # наниматель скончался — в документ его не включаем (правило юриста);
            # остаются совершеннолетние члены его семьи из Ф-9
            if tenant_mode and is_resp and dead_note:
                warnings.append(f'Заявление {n} (ЛС {ls}): наниматель «{fio}» умер(ла) '
                                f'({dead_note}) — в документ не включён(а).')
                dead_resp.append(fio)
                continue
            # член семьи нанимателя из Ф-9: совершеннолетний и не умерший
            is_family = False
            if tenant_mode and fio and not is_resp:
                if any(same_fio(fio, df) for df in dead_f9):
                    warnings.append(f'Заявление {n} (ЛС {ls}): «{fio}» умер(ла) (по справке Ф-9) — '
                                    'в документ не включён(а).')
                    continue
                if dr is not None and age_years(dr) < MINOR_AGE:
                    warnings.append(f'Заявление {n} (ЛС {ls}): исключён из документа '
                                    f'(несовершеннолетний, {age_years(dr)} лет): {fio}, '
                                    f'{dr.strftime("%d.%m.%Y")}.')
                    continue
                if dr is None:
                    is_family = True
                    warnings.append(f'Заявление {n} (ЛС {ls}): у «{fio}» (член семьи нанимателя) '
                                    'не распознана дата рождения — включён в документ как '
                                    'совершеннолетний, проверьте возраст вручную.')
                elif age_years(dr) >= MINOR_AGE:
                    is_family = True
            if is_resp or is_family:
                used = True
            else:
                used = not graph_mode or fio_key(fio) in graph_keys
            if resp_names and fio and not is_resp and not is_family:
                continue        # в документ по этому заявлению входит только ответчик
            if not fio:
                err(f'Лист «Должники», строка {dd["_row"]}: пустое ФИО (ЛС «{ls}»).')
                continue
            if len(fio.split()) < 3 and used:
                # «Фамилия Имя» без отчества — бывает в справках Пример
                # («Петров Пётр»), а вот «Фамилия И.О.» — неполные данные:
                # их надо дописать (лицо ищется по фамилии и инициалам)
                if FIO2_RE.fullmatch(fio):
                    warnings.append(f'Лист «Должники», строка {dd["_row"]}: у «{fio}» нет отчества — '
                                    'в документе будет так же, проверьте.')
                elif FIO_INIT_RE.fullmatch(fio):
                    # «Фамилия И.О.» — так в самой «Портянке» (ответчик из
                    # портянки). Заявление не отбрасываем: документ собираем
                    # с этим именем, юрист дописывает отчество вручную.
                    warnings.append(f'Заявление {n} (ЛС {ls}): у ответчика «{fio}» только инициалы '
                                    '— в документе будет так же, допишите отчество вручную '
                                    'на листе «Должники» до подачи.')
                else:
                    err(f'Лист «Должники», строка {dd["_row"]}: ФИО «{fio}» — должно быть «Фамилия Имя Отчество». Краткое ФИО строится автоматически, оно должно быть точным.')
                    continue
            if not (FIO_RE.fullmatch(fio) or FIO2_RE.fullmatch(fio)
                    or FIO_INIT_RE.fullmatch(fio)) and used:
                err(f'Лист «Должники», строка {dd["_row"]}: странные символы или регистр в ФИО «{fio}» (пример: Иванов Иван Иванович).')
                continue
            if CYR.search(fio) and LAT.search(fio):
                warnings.append(f'Лист «Должники», строка {dd["_row"]}: в ФИО «{fio}» смешаны русские и латинские буквы — проверьте.')
            if dr is None:
                # где искать: в справке Ф-9 по этому ЛС (страница) или в самой справке
                src = ''
                for ent in (f9 or {}).get(ls, []):
                    if ent.get('text') and fio.split()[0][:4].lower() in ent['text'].lower():
                        src = f' (см. справку Ф-9, стр. {ent.get("page") or "?"})'
                        break
                msg = (f'Лист «Должники», строка {dd["_row"]}: не распознана дата рождения '
                       f'«{dd.get("Дата рождения")}» (формат ДД.ММ.ГГГГ)'
                       + (f'; ЛС {ls}{src}' if ls else '') + '.')
                if is_resp:
                    # ответчик заявления: без даты рождения документ всё равно
                    # собираем — иначе требование вообще выпадает из пакета.
                    # Дата нужна для заполнения, юрист дописывает её вручную;
                    # в отчёте и реестре такой документ помечен.
                    warnings.append(f'Заявление {n} (ЛС {ls}): у ответчика «{fio}» нет даты '
                                    'рождения — документ собран без неё, впишите дату вручную '
                                    'на листе «Должники» до подачи.')
                elif is_family:
                    pass          # включён в документ, предупреждение выше
                elif used or (not graph_mode and not resp_names):
                    err(msg)
                else:
                    warnings.append(f'ЛС {ls}: у «{fio}» нет даты рождения, но лицо не входит '
                                    f'в {typ} — на сбор не влияет.')
            if (dr is not None and age_years(dr) < MINOR_AGE
                    and not is_resp
                    and (tenant_mode or fio_key(fio) not in graph_keys)):
                # несовершеннолетний, зарегистрированный в квартире, в судебный
                # документ не включается (в книге «Должники» строка остаётся)
                warnings.append(f'ЛС {ls}: исключён из документа (несовершеннолетний, '
                                f'{age_years(dr)} лет): {fio}, {dr.strftime("%d.%m.%Y")}.')
                continue
            if is_resp and dr is not None and age_years(dr) < MINOR_AGE:
                warnings.append(f'Заявление {n} (ЛС {ls}): ответчик — несовершеннолетний '
                                f'({age_years(dr)} лет, {dr.strftime("%d.%m.%Y")}) — включён '
                                'по данным портянки, проверьте.')
            person = {'fio': fio, 'fem': fem, 'dr': dr,
                      'place': cell_str(dd.get('Место рождения')),
                      'pasport': cell_str(dd.get('Паспорт (кем и когда выдан)'))}
            if is_family:
                person['family'] = True
            if (is_resp or is_family) and dr is None:
                # нет даты рождения — документ собирается без неё,
                # но в реестре и отчёте он помечен как требующий дополнения
                person['no_dr'] = True
            if is_resp and dead_note and not tenant_mode:
                # умерший должник-собственник: документ — на неизвестных наследников
                # (для нанимателя умерший в документ не включается — см. выше)
                person['deceased'] = True
                person['deceased_fio'] = fio
                person['deceased_note'] = dead_note
                person['fio'] = heirs_name(fio)
            if fio in fios:
                # одна и та же строка приходит и из портянки, и из таблицы Ф-9 —
                # одну запись дополняем недостающими данными второй, в документе не дублируем
                warnings.append(f'Заявление {n}: должник «{fio}» указан в лицевом счёте дважды — строки объединены.')
                dup = persons[-1] if persons and persons[-1]['fio'] == fio else \
                    next((q for q in reversed(persons) if q['fio'] == fio), None)
                if dup:
                    for kk, vv in person.items():
                        if not dup.get(kk) and vv:
                            dup[kk] = vv
                continue
            fios.add(fio)
            persons.append(person)
            if is_resp:
                found_resp.add(fio_key(fio))
        if tenant_mode and resp_names and len(persons) > 1:
            # наниматель (ответчик из портянки) — первым: по нему имя файла и шапка
            first = [q for q in persons
                     if any(same_fio(q.get('deceased_fio') or q['fio'], rn) for rn in resp_names)]
            if first:
                persons = first + [q for q in persons if not any(q is f for f in first)]
        if tenant_mode:
            fam = [q['fio'] for q in persons
                   if not any(same_fio(q.get('deceased_fio') or q['fio'], rn)
                              for rn in resp_names)]
            if fam:
                warnings.append(f'Заявление {n} (ЛС {ls}): наниматель — в документ включены '
                                'совершеннолетние члены семьи из Ф-9: ' + ', '.join(fam) + '.')
        if tenant_mode and not persons:
            err(f'Заявление {n} (строка {row}, ЛС {ls}): наниматель скончался или исключён, '
                'совершеннолетних членов семьи в справке Ф-9 не найдено — документ не сформирован.')
        if resp_names:
            missing = [rn for rn in resp_names
                       if not any(same_fio(rn, q.get('deceased_fio') or q['fio']) for q in persons)
                       and not (tenant_mode and any(same_fio(rn, d) for d in dead_resp))]
            if missing:
                err(f'Заявление {n} (строка {row}): ответчик «{", ".join(missing)}» не найден '
                    'на листе «Должники» — впишите его (лицевой счёт, ФИО полностью, дата '
                    'рождения, паспорт) и перезапустите сбор.')
        base = {'num': n, 'row': row, 'typ': typ, 'cat': cat, 'ls': ls,
                'sud': cell_str(c.get('Суд (шапка)')).split('\n'),
                'addr': clean_addr(cell_str(c.get('Адрес регистрации'))),
                'housing': cell_str(c.get('Тип жилья (текст)')) or 'отдельной квартиры',
                'sost': dates.get('sost'), 'd1': dates.get('d1'), 'd2': dates.get('d2'),
                'p1': dates.get('p1'), 'p2': dates.get('p2'),
                'dolg': sums.get('dolg'), 'peni': sums.get('peni') or 0.0,
                'poshlina': sums.get('poshlina'),
                'otmena': cell_str(c.get('Отмена СП (да/нет)')).lower().startswith('да'),
                'f9_texts': (f9 or {}).get(ls, [])}
        if sp_graph_mode:
            # СП (по указанию юриста): приказ на КАЖДОЕ лицо графы «собственник/наниматель»,
            # зарегистрированные НЕ входят; приказов ровно столько, сколько лиц в графе
            for gi, g in enumerate(graphs, 1):
                match, ambiguous = match_graph_person(g, persons)
                if ambiguous:
                    err(f'Заявление {n} (строка {row}, ЛС {ls}): в графе Ф-9 «{g}» — несколько человек '
                        'с такими же фамилией и инициалами на листе «Должники» ('
                        + '; '.join(q['fio'] for q in persons if fio_key(q['fio']) == fio_key(g))
                        + '). Укажите полное ФИО в справке или уберите лишнюю строку до формирования.')
                    continue
                p = match if match else resolve_graph_person(g, dlist, warnings, ls)
                norm.append({**base, 'persons': [p], 'part': gi, 'parts': len(graphs)})
            if claim_errors:
                bad_claim[row] = {'num': n, 'errors': claim_errors}
            continue
        if isk_graph_mode:
            # ИСК (по указанию юриста): собственник/наниматель из графы + совершеннолетние
            # зарегистрированные — ВСЕ в одном документе; несовершеннолетние исключаются
            persons_isk, have = [], set()
            for g in graphs:
                match, ambiguous = match_graph_person(g, persons)
                if ambiguous:
                    err(f'Заявление {n} (строка {row}, ЛС {ls}): в графе Ф-9 «{g}» — несколько человек '
                        'с такими же фамилией и инициалами на листе «Должники» ('
                        + '; '.join(q['fio'] for q in persons if fio_key(q['fio']) == fio_key(g))
                        + '). Укажите полное ФИО в справке или уберите лишнюю строку до формирования.')
                    continue
                if match:
                    persons_isk.append(match)
                else:
                    persons_isk.append(resolve_graph_person(g, dlist, warnings, ls))
                have.add(fio_key(g))
            for q in persons:
                k = fio_key(q['fio'])
                if k in have:
                    continue
                have.add(k)
                if q['dr'] is None:
                    persons_isk.append(q)
                    warnings.append(f'ЛС {ls}: у «{q["fio"]}» нет даты рождения — включён в иск, '
                                    'проверьте возраст вручную.')
                elif age_years(q['dr']) >= 18:
                    persons_isk.append(q)
                else:
                    warnings.append(f'ЛС {ls}: исключён из иска (несовершеннолетний): '
                                    f'{q["fio"]}, {q["dr"].strftime("%d.%m.%Y")}.')
            norm.append({**base, 'persons': persons_isk})
            if claim_errors:
                bad_claim[row] = {'num': n, 'errors': claim_errors}
            continue
        norm.append({**base, 'persons': persons})
        if claim_errors:
            bad_claim[row] = {'num': n, 'errors': claim_errors}
    return norm, bad_claim


# -------------------------------------------- подсудность и почтовый индекс ----
def _cfg_get(cfg, name, default=None):
    """Значение настройки из листа «Настройки».

    Ключи в книге нормализуются (пробелы → подчёркивания), поэтому и здесь
    ищем по тому же правилу, а не по написанному в ячейке.
    """
    key = str(name or '').strip().lower().replace(' ', '_')
    if key in cfg:
        return cfg[key]
    return cfg.get(str(name or '').strip().lower(), default)


def _flag(value, default=True):
    """Настройка «да/нет»: «нет», «no», «off», «0», «выкл» — это выключить."""
    v = str(value or '').strip().lower()
    if not v:
        return default
    return v not in ('нет', 'no', 'off', '0', 'выкл', 'n', 'false')


def _sud_key(text):
    t = re.sub(r'\s+', ' ', str(text or '')).strip().lower()
    m = re.search(r'№\s*(\d+)', t)
    return m.group(1) if m else re.sub(r'[^0-9a-zа-я]+', '', t)


def _sud_equiv(a, b):
    """Один и тот же суд? «участок № 45» и «участка № 45» — один участок."""
    ta, tb = str(a or ''), str(b or '')
    if not ta.strip() or not tb.strip():
        return False
    if _sud_key(ta) == _sud_key(tb):
        return True
    ma = re.search(r'№\s*(\d+)', ta)
    mb = re.search(r'№\s*(\d+)', tb)
    if ma and mb and ma.group(1) == mb.group(1):
        return 'участ' in ta.lower() and 'участ' in tb.lower()
    return False


def apply_jurisdiction(docs, cfg, warnings):
    """Суд по адресу (ГАС «Правосудие») и почтовый индекс в адрес ответчика.

    Настройки листа «Настройки»:
      «подсудность (авто)»      — да/нет: суд определяется по адресу (по умолчанию да);
      «индекс в адресе»         — да/нет: в адрес дописывается почтовый индекс;
      «порог мирового судьи, руб.» — до какой цены иска — мировой судья (ст. 23 ГПК РФ).

    Возвращает (документы, [(№ заявления, ошибка)]): заявления, у которых в итоге
    не осталось суда, из документов убираются — с ними лучше разобраться руками.
    """
    if not docs or sudrf_lookup is None:
        return docs, []
    auto = _flag(_cfg_get(cfg, 'подсудность (авто)'), True)
    idx_on = _flag(_cfg_get(cfg, 'индекс в адресе'), True)
    if not auto and not idx_on:
        return docs, []
    threshold = parse_sum(_cfg_get(cfg, 'порог мирового судьи, руб.')) or 50000
    # источник подсудности: «гас» — живая ГАС «Правосудие» (и локальная база
    # как резерв), «база» — только локальная база участков, без обращения к сайту
    source_pref = (_cfg_get(cfg, 'подсудность (источник)') or 'гас').strip().lower()
    base_only = source_pref.startswith('база') or source_pref.startswith('base')
    dropped = []
    cache = {}
    reported = set()
    for c in docs:
        addr = c.get('addr') or ''
        if not addr:
            continue
        if addr not in cache:
            if base_only:
                cache[addr] = {'ok': False, 'error': '', 'notes': [],
                                'postal_code': '', 'courts': [], 'service_down': False}
            else:
                try:
                    cache[addr] = sudrf_lookup.lookup(addr)
                except Exception as ex:  # noqa: BLE001
                    cache[addr] = {'ok': False, 'error': str(ex), 'notes': [],
                                    'postal_code': '', 'courts': []}
                time.sleep(0.2)
        res = cache[addr]
        for note in res.get('notes') or []:
            if note not in reported:   # один и тот же адрес — одна заметка
                reported.add(note)
                warnings.append(f'Адрес «{addr}»: {note}')

        # --- почтовый индекс в адрес ответчика ---
        if idx_on:
            idx = str(res.get('postal_code') or '')
            level = str(res.get('index_level') or '')
            src = 'по ФИАС (ГАС «Правосудие»)'
            if not idx and postal_index is not None:
                # ГАС «Правосудие» не ответил — берём индекс из локальной
                # базы почтовых индексов РФ (работает без сети)
                idx3, level3, vague3 = postal_index.from_base(addr)
                if idx3:
                    idx, level = idx3, level3
                    src = ('локальная база индексов ОПС' +
                           ('; индекс населённого пункта, уточнить по дому' if vague3 else ''))
            if not idx and postrf_index is not None and not base_only:
                # ГАС «Правосудие» не ответил или не нашёл — берём индекс
                # с сайта «Почты России» (тот же справочник ФИАС, открытый доступ).
                # При источнике «база» внешние запросы запрещены — остаётся только
                # локальная база индексов.
                idx2, level2, note2 = postrf_index.postal_code(addr)
                if idx2:
                    idx, level, src = idx2, level2, note2
            if idx and not sudrf_lookup.has_index(addr):
                c['addr'] = sudrf_lookup.add_index(addr, idx)
                warnings.append(f'Заявление {c["num"]} (ЛС {c["ls"]}): в адрес добавлен почтовый '
                                f'индекс {idx} ({level or "—"}, {src}).')
            elif not idx and not res.get('service_down'):
                warnings.append(f'Заявление {c["num"]} (ЛС {c["ls"]}): почтовый индекс по адресу '
                                f'«{addr}» не найден — в адрес он не вставлен.')

        # --- суд в шапке ---
        if auto:
            manual = ' / '.join(x for x in c.get('sud') or [] if x)
            if base_only:
                lines, note, res2 = [], '', res
            else:
                lines, note, res2 = sudrf_lookup.court_for_addr(
                    addr, typ=c['typ'], cena=(c.get('dolg') or 0) + (c.get('peni') or 0),
                    threshold=threshold, res=res)
            source = 'ГАС «Правосудие»'
            if lines and sudrf_base is not None and res2.get('ms'):
                # ГАС ответила — запоминаем сопоставление «населённый пункт → участок»,
                # чтобы в следующий раз подсудность определилась и без сайта
                try:
                    sudrf_base.remember(addr, res2['ms'].get('name') or '')
                except Exception:  # noqa: BLE001
                    pass
            if not lines and sudrf_base is not None:
                # ГАС «Правосудие» не ответила или не нашла — ищем участок
                # в локальной базе судебных участков России
                part, note_base = sudrf_base.find(addr)
                if part:
                    if c['typ'] == 'ИСК' and (c.get('dolg') or 0) + (c.get('peni') or 0) > threshold \
                            and part.get('court'):
                        lines = [f'В {part["court"]}']
                        note = f'районный суд по базе участков ({note_base})'
                    else:
                        lines = sudrf_base.court_lines(part)
                        note = f'участок по базе судебных участков ({note_base})'
                    source = 'локальная база судебных участков'
            if lines:
                c['sud'] = lines
                if manual and not _sud_equiv(manual, lines[0]):
                    warnings.append(f'Заявление {c["num"]} (ЛС {c["ls"]}): суд по адресу ({source}) — '
                                    f'«{lines[0]}» — отличается от указанного вручную «{manual}». '
                                    f'В документ подставлен суд по адресу.')
                else:
                    warnings.append(f'Заявление {c["num"]} (ЛС {c["ls"]}): суд в шапке определён '
                                    f'по адресу — {note}.')
            elif not manual:
                dropped.append((c.get('row', c['num']), c['num'],
                                f'Заявление {c["num"]} (ЛС {c["ls"]}): суд не найден '
                                f'по адресу «{addr}» и не указан вручную — документ '
                                f'не сформирован.'))
            else:
                warnings.append(f'Заявление {c["num"]} (ЛС {c["ls"]}): суд по адресу «{addr}» '
                                f'определить не удалось — в шапке оставлен суд, указанный вручную '
                                f'({manual}).')
    keep = [c for c in docs if c.get('row', c['num']) not in {rw for rw, _, _ in dropped}]
    return keep, dropped


# ---------------------------------------------------------------- текст ----
def intro_text(vz):
    return (f'В силу своей деятельности {vz} на основании заключенных договоров с поставщиками '
            'жилищных и коммунальных услуг производит начисление и сбор платы за ЖКУ, а также '
            'ведет работу по взысканию задолженности за ЖКУ путем подачи заявлений на выдачу '
            'судебных приказов и исковых заявлений от имени и в интересах поставщиков.')


def housing_text(typ, cat, housing, n_persons, persons=None):
    person = 'Должник' if typ == 'СП' else 'Ответчик'
    plural_person = 'Должники' if typ == 'СП' else 'Ответчики'
    who = f'{person} является' if n_persons == 1 else f'{plural_person} являются'
    if cat == 'наниматель' and persons is not None:
        n_family = sum(1 for p in persons if p.get('family'))
        if n_family:
            n_tenant = n_persons - n_family
            if n_tenant == 0:
                if n_persons == 1:
                    return (f'{person} является совершеннолетним членом семьи нанимателя '
                            f'{housing} по вышеуказанному адресу.')
                return (f'{plural_person} являются совершеннолетними членами семьи нанимателя '
                        f'{housing} по вышеуказанному адресу.')
            if n_tenant == 1:
                return (f'{person} является нанимателем {housing} по вышеуказанному адресу; '
                        f'совершеннолетние члены семьи нанимателя, указанные в справке формы 9, '
                        f'несут солидарную ответственность по обязательствам нанимателя.')
            return (f'{plural_person} являются нанимателями {housing} и совершеннолетними '
                    f'членами семьи нанимателя по вышеуказанному адресу.')
    form = 'нанимателем' if n_persons == 1 else 'нанимателями'
    if cat == 'собственник':
        form = 'собственником' if n_persons == 1 else 'собственниками'
    return f'{who} {form} {housing} по вышеуказанному адресу.'


def legal_block(cat):
    if cat == 'наниматель':
        return [
            'На основании п. 5 ч. 3 ст. 67 ЖК РФ и ст. 678 Гражданского кодекса РФ наниматель жилого '
            'помещения по договору социального найма обязан своевременно вносить плату за жилое '
            'помещение и коммунальные услуги.',
            'Плата за жилое помещение должна вноситься нанимателем в сроки, предусмотренные договором '
            'найма жилого помещения. Если договором сроки не предусмотрены, то, как следует из п. 3 ст. 682 '
            'ГК РФ, плата должна вноситься нанимателем ежемесячно в порядке, установленном ЖК РФ.',
            'В соответствии с ч. 1 ст. 153 ЖК РФ граждане и организации обязаны своевременно и полностью '
            'вносить плату за жилое помещение и коммунальные услуги.',
            'В соответствии со ст. 155 Жилищного кодекса РФ, плата за коммунальные услуги вносится '
            'ежемесячно до десятого числа месяца, следующего за истекшим месяцем.',
            'В соответствии со ст. 156-157 Жилищного кодекса РФ, размер платы за жилье и коммунальные '
            'услуги устанавливается и рассчитывается по тарифам, установленным органами местного '
            'самоуправления в порядке, установленном федеральным законом.',
            'Согласно статье 69 Жилищного кодекса РФ члены семьи нанимателя жилого помещения по '
            'договору социального найма имеют равные с нанимателем права и обязанности и несут '
            'солидарную ответственность по обязательствам, вытекающим из договора социального найма.',
        ]
    return [
        'В соответствии с п.1 ст. 153 Жилищного Кодекса РФ, граждане обязаны своевременно и полностью '
        'вносить плату за коммунальные услуги.',
        'На основании ч. 3 ст. 30 Жилищного кодекса РФ собственник жилого помещения несет бремя '
        'содержания данного помещения и, если данное помещение является квартирой, общего имущества '
        'собственников помещений в соответствующем многоквартирном доме.',
        'Согласно ч. 3 ст. 154 ЖК РФ, собственники жилых домов несут расходы на их содержание и ремонт, '
        'а также оплачивают коммунальные услуги в соответствии с договорами, заключенными с лицами, '
        'осуществляющими соответствующие виды деятельности.',
        'В соответствии со ст. 155 Жилищного кодекса РФ, плата за коммунальные услуги вносится '
        'ежемесячно до десятого числа месяца, следующего за истекшим месяцем.',
        'В соответствии со ст. 156-157 Жилищного кодекса РФ, размер платы за жилье и коммунальные '
        'услуги устанавливается и рассчитывается по тарифам, установленным в порядке законодательства РФ.',
    ]


PERENI = (
    'В соответствии с ч. 14 ст. 155 Жилищного кодекса РФ, за нарушение сроков внесения платы за '
    'жилое помещение и коммунальные услуги с должника взимается пеня в размере одной трехсотой '
    'ставки рефинансирования (ключевой ставки) Центрального банка Российской Федерации от не '
    'выплаченной в срок суммы за каждый день просрочки, начиная с тридцать первого дня, '
    'следующего за днем наступления установленного срока оплаты.',
    'Согласно п. 1 ст. 330 Гражданского кодекса РФ неустойкой (штрафом, пеней) признается '
    'определенная законом денежная сумма, которую должник обязан уплатить кредитору в случае '
    'неисполнения или ненадлежащего исполнения обязательства, в частности при просрочке исполнения.',
)

SOLID = (
    'На основании ст. 322 ГК РФ солидарная обязанность (ответственность) или солидарное требование '
    'возникает, если солидарность обязанности или требования предусмотрена договором или установлена '
    'законом, в частности при неделимости предмета обязательства.',
    'Вместе с тем кредитор, не получивший полного удовлетворения от одного из солидарных должников, '
    'имеет право требовать недополученное от остальных солидарных должников, что предусмотрено '
    'п. 2 ст. 323 ГК РФ.',
)

ST309 = ('Статьей 309 Гражданского кодекса РФ установлено, что обязательства должны исполняться '
         'надлежащим образом в соответствии с условиями обязательства и требованиями закона.')

FORM_WORD = {'СП': 'судебный приказ', 'ИСК': 'иск'}

RUKOVODSTVO = {
    ('СП', 'наниматель'): 'Руководствуясь ст.ст. 309, 330, 678, 682 ГК РФ, ст.ст. 67, 153, 155 ЖК РФ, ст.ст. 121, 122, 131, 132 ГПК РФ',
    ('СП', 'собственник'): 'Руководствуясь ст.ст. 309, 330, 540, 548 ГК РФ, ст.ст. 30, 31, 153, 154, 155 ЖК РФ, ст.ст. 121, 122, 131, 132 ГПК РФ',
    ('ИСК', 'наниматель'): 'Руководствуясь ст.ст. 309, 330, 678, 682 ГК РФ, ст. 67, 155 ЖК РФ, ст.ст. 131, 132 ГПК РФ',
    ('ИСК', 'собственник'): 'Руководствуясь ст.ст. 309, 330, 540, 548 ГК РФ, ст.ст. 30, 31, 154, 155 ЖК РФ, ст. 131, 132 ГПК РФ',
}


def prishu_text(c, vz):
    # в приказе — «на имя <родительный>», в иске — «Взыскать с <творительный>»
    shorts = ', '.join(person_short(p, 'gen' if c['typ'] == 'СП' else 'ins')
                       for p in c['persons'])
    dolg = sum_words(c['dolg'])
    posh = sum_words(c['poshlina'])
    period = f'за период с {fmt_date(c["d1"])} по {fmt_date(c["d2"])} года'
    parts = [f'задолженности за ЖКУ {period} в сумме {dolg}'] if c['typ'] == 'СП' else \
            [f'задолженность за ЖКУ {period} в сумме {dolg}']
    if c['peni'] > 0:
        pperiod = f'за период с {fmt_date(c["p1"])} по {fmt_date(c["p2"])} года'
        if c['typ'] == 'СП':
            parts.append(f'пени за нарушение сроков внесения платы за ЖКУ {pperiod} в сумме {sum_words(c["peni"])}')
        else:
            parts.append(f'пени за нарушение сроков внесения платы за ЖКУ {pperiod} в сумме {sum_words(c["peni"])}')
    parts.append(f'расходы по оплате государственной пошлины в сумме {posh}')
    tail = 'с перечислением указанных сумм на расчетный счет ' + vz + '.'
    if c['typ'] == 'СП':
        sol = ' солидарно' if len(c['persons']) > 1 else ''
        return (f'Выдать судебный приказ на имя {shorts} о взыскании{sol} ' +
                ', '.join(parts) + ', ' + tail)
    sol = '' if len(c['persons']) == 1 else ' солидарно с '
    with_ = sol + shorts if sol else ' с ' + shorts
    return f'Взыскать{with_} ' + ', '.join(parts) + ', ' + tail


def attachments(c, vz, cfg):
    trust = f'Копия доверенности № {cfg.get("доверенность_номер", "0001")} от {cfg.get("доверенность_дата", "09.01.2025")} года'
    if c['typ'] == 'СП':
        items = ['Справка формы № 9;', 'Платежное поручение;', 'Карточка лицевого счета.',
                 'История начислений по ЛС.', 'Отчет по поставщикам и услугам;',
                 f'Устав {vz}', 'Договоры с поставщиками услуг', 'Выписка из ЕГРЮЛ',
                 f'Протокол о продлении полномочий ген.директора {vz}',
                 'Копия реестра почтовых отправлений.', trust]
    else:
        items = ['Платежное поручение;', 'Справка формы № 9;', 'Карточка лицевого счета.',
                 'История начислений по лицевому счету.']
        if c['otmena']:
            items.append('Определение об отмене судебного приказа.')
        items += ['Копия свидетельств о госрегистрации.', f'Копия Устава {vz}.',
                  'Выписка из ЕГРЮЛ', 'Копии договоров', f'Копия доверенности представителя {vz}',
                  'Копия почтовых отправлений ответчикам']
    return items


def person_line(p):
    if p.get('dr'):
        bits = [f'{fmt_date(p["dr"])} г.р.']
    else:
        # даты рождения нет — документ всё равно собран (требование не
        # должно выпадать), но в тексте это видно и требует дополнения
        bits = ['дата рождения не установлена']
    if p['place'] and p['pasport']:
        bits.append(f'ур. {p["place"]}, паспорт: {p["pasport"]}')
    elif p['place']:
        bits.append(f'ур. {p["place"]}, паспортные данные неизвестны')
    elif p['pasport']:
        bits.append(f'паспорт: {p["pasport"]}')
    else:
        bits.append('место рождения и паспортные данные неизвестны')
    return f'{p["fio"]}, ' + ', '.join(bits)


# ---------------------------------------------------------------- word ----
# в тексте жирным выделяются период и суммы — их должно быть видно при чтении
BOLD_RE = re.compile(
    r'(с \d{2}\.\d{2}\.\d{4} по \d{2}\.\d{2}\.\d{4})'      # период
    r'|(\d[\d ]*\([^()]*\) руб\w+ \d{2} коп\w+)'                # сумма прописью
    r'|(\d[\d ]*,\d{2} руб\w+)'                                # сумма в шапке
)


def add_par(doc, text, align='justify', indent=True, bold=False):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_after = Pt(1)
    if indent:
        pf.first_line_indent = Cm(1.25)
    p.alignment = {'center': WD_ALIGN_PARAGRAPH.CENTER, 'justify': WD_ALIGN_PARAGRAPH.JUSTIFY,
                   'left': WD_ALIGN_PARAGRAPH.LEFT, 'right': WD_ALIGN_PARAGRAPH.RIGHT}[align]
    last = 0
    for m in BOLD_RE.finditer(text):
        if m.start() > last:
            r = p.add_run(text[last:m.start()])
            r.bold = bold
        r = p.add_run(m.group(0))
        r.bold = True
        last = m.end()
    if last < len(text):
        r = p.add_run(text[last:])
        r.bold = bold
    return p


# в настройках взыскатель иногда забит как «Истец: ООО …» — приставку убираем,
# чтобы в тексте не было «Взыскатель: Истец: …» и «Представитель Истец: …»
ROLE_LABEL_RE = re.compile(r'^\s*(?:Истец|Истца|Взыскатель|Взыскателя)\s*:\s*', re.IGNORECASE)


def vz_name(vz):
    """Наименование взыскателя без приставки «Истец:»."""
    return ROLE_LABEL_RE.sub('', str(vz or '')).strip()


def strip_label(value, labels=()):
    """Чистит значение настройки: убирает табуляции/переводы строк и уже готовую подпись.

    В настройках часто забивают «Юр.адрес: 123456, …» или «Тел. 8-…» — если подпись
    уже есть, код не должен дописывать её второй раз."""
    v = re.sub(r'\s+', ' ', str(value or '')).strip()
    for lab in labels:
        if v.lower().startswith(lab.lower()):
            v = v[len(lab):].lstrip(' :.,-')
            break
    return v


def bank_lines(cfg):
    """Строки банковских реквизитов без задвоенных подписей.

    Значения в настройках бывают двух видов: голые («407028…») и с подписью
    («р/с 407028… к/с 301018…», «БИК 044000000 ИНН … КПП …»). Возвращает готовые
    строки шапки — без дублей и без лишних пустых."""
    out = []
    bank = strip_label(cfg.get('банк'))
    if bank:
        out.append(bank)
    rs = strip_label(cfg.get('р_с'), ('р/с', 'р\\с'))
    ks = strip_label(cfg.get('к_с'), ('к/с', 'к\\с'))
    ids = ''
    if ks.lower().startswith('бик'):
        ids, ks = ks, ''
    if rs and ks:
        out.append(f'р/с {rs} к/с {ks}')
    elif rs:
        out.append(f'р/с {rs}')
    elif ks:
        out.append(f'к/с {ks}')
    if not ids:
        bik, inn, kpp = (strip_label(cfg.get(k)) for k in ('бик', 'инн', 'кпп'))
        parts = [f'БИК {bik}' if bik else '', f'ИНН {inn}' if inn else '',
                 f'КПП {kpp}' if kpp else '']
        ids = ' '.join(p for p in parts if p)
    if ids:
        out.append(ids)
    return out


def build_docx(c, cfg, out_path):
    vz = vz_name(cfg.get('взыскатель_наименование', 'ООО «Рога и Копыта»'))
    doc = Document()
    st = doc.styles['Normal']
    st.font.name = 'Times New Roman'
    st.font.size = Pt(11)
    st.paragraph_format.space_after = Pt(0)
    st.paragraph_format.line_spacing = 1.0
    for s in doc.sections:
        s.left_margin, s.right_margin = Cm(3), Cm(1.5)
        s.top_margin, s.bottom_margin = Cm(2), Cm(2)

    # --- шапка (по правому краю) ---
    for line in c['sud']:
        add_par(doc, line, 'right', indent=False)
    add_par(doc, '------------------------------------------------', 'right', indent=False)
    head_word = 'Взыскатель' if c['typ'] == 'СП' else 'Истец'
    add_par(doc, f'{head_word}: {vz}', 'right', indent=False)
    for key, label in ((('юр_адрес'), 'Юр.адрес'), (('почт_адрес'), 'Почт.адрес')):
        val = strip_label(cfg.get(key), (label,))
        if val:
            add_par(doc, f'{label}: {val}', 'right', indent=False)
    tel = strip_label(cfg.get('телефон'), ('Тел.', 'Тел'))
    if tel:
        add_par(doc, f'Тел. {tel}', 'right', indent=False)
    for line in bank_lines(cfg):
        add_par(doc, line, 'right', indent=False)

    label = 'Должник:' if c['typ'] == 'СП' else 'Ответчик(и):'
    lines = [f'{label} {person_line(c["persons"][0])}'] + \
            [person_line(p) for p in c['persons'][1:]]
    add_par(doc, '; '.join(lines), 'right', indent=False)
    who = 'Зарегистрированные по адресу' if len(c['persons']) > 1 else 'Зарегистрированная по адресу'
    add_par(doc, f'{who}: {c["addr"]}', 'right', indent=False)

    cena = c['dolg'] + c['peni']
    add_par(doc, f'Цена иска: {fmt_price(cena)}', 'right', indent=False)
    add_par(doc, f'Государственная пошлина: {fmt_price(c["poshlina"])}', 'right', indent=False)

    add_par(doc, '', 'center', indent=False)

    title = 'ЗАЯВЛЕНИЕ О ВЫДАЧЕ СУДЕБНОГО ПРИКАЗА' if c['typ'] == 'СП' else 'ИСКОВОЕ ЗАЯВЛЕНИЕ'
    add_par(doc, title, 'center', indent=False, bold=True)
    add_par(doc, '', 'center', indent=False)

    # --- мотивировка ---
    add_par(doc, intro_text(vz))
    add_par(doc, housing_text(c['typ'], c['cat'], c['housing'], len(c['persons']), c['persons']))
    add_par(doc, f'Открыт отдельный лицевой счет № {c["ls"]}.')
    dolg_phrase = ('задолженность должника перед истцом составляет' if c['typ'] == 'СП'
                   else 'задолженность ответчика перед истцом составляет')
    add_par(doc, f'По состоянию на {fmt_date(c["sost"])} года, за период с {fmt_date(c["d1"])} '
                 f'по {fmt_date(c["d2"])} года, {dolg_phrase} {sum_words(c["dolg"])}.')

    if c['peni'] > 0:
        add_par(doc, PERENI[0])
        add_par(doc, PERENI[1])
        add_par(doc, f'За период с {fmt_date(c["p1"])} по {fmt_date(c["p2"])} года сумма пени за '
                     f'нарушение сроков внесения платы за ЖКУ составляет {sum_words(c["peni"])}.')

    for par in legal_block(c['cat']):
        add_par(doc, par)
    if c['cat'] == 'собственник' and len(c['persons']) > 1:
        for par in SOLID:
            add_par(doc, par)
    add_par(doc, ST309)
    add_par(doc, RUKOVODSTVO[(c['typ'], c['cat'])])
    add_par(doc, '', 'center', indent=False)
    add_par(doc, 'ПРОШУ:', 'center', indent=False, bold=True)
    add_par(doc, prishu_text(c, vz))
    add_par(doc, '', 'center', indent=False)

    add_par(doc, 'Приложения:', indent=False)
    for i, item in enumerate(attachments(c, vz, cfg), 1):
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(1.0)
        p.paragraph_format.space_after = Pt(0)
        p.add_run(f'{i}. {item}')

    add_par(doc, '', 'center', indent=False)
    add_par(doc, f'Представитель Истца: {vz}' if vz else 'Представитель Истца', 'left', indent=False)
    add_par(doc, f'по доверенности № {cfg.get("доверенность_номер", "0001")} от '
                 f'{cfg.get("доверенность_дата", "09.01.2025")} года '
                 f'_________________ {cfg.get("представитель", "")}', 'left', indent=False)

    doc.save(out_path)


# ---------------------------------------------------------------- главная ----
def main():
    book = Path(sys.argv[1]) if len(sys.argv) > 1 else BASE / 'input-workbook.xlsx'
    if not book.exists():
        sys.exit(f'Книга не найдена: {book}\nСоздайте её: python3 create_workbook.py')

    cfg, claims, debtors, f9_texts = load_workbook_data(book)
    if not claims:
        sys.exit('Лист «Заявления» пуст.')

    missing = [k for k in ('взыскатель_наименование', 'доверенность_номер', 'доверенность_дата',
                           'представитель') if k not in cfg]
    if missing:
        print(f'ВНИМАНИЕ: на листе «Настройки» не заполнены: {", ".join(missing)}')

    errors, warnings = [], []
    warnings.append('Склонение фамилий в графе «ПРОШУ» выполняется автоматически — выборочно '
                    'просмотрите его в готовых документах.')
    auto_court = sudrf_lookup is not None and _flag(_cfg_get(cfg, 'подсудность (авто)'), True)
    docs, bad_claim = normalize_claims(claims, debtors, errors, warnings, f9_texts,
                                        auto_court=auto_court)
    docs = [c for c in docs if c['row'] not in bad_claim]
    if auto_court or _flag(_cfg_get(cfg, 'индекс в адресе'), True):
        print('Определяю суд и почтовый индекс по адресу (ГАС «Правосудие»)…', flush=True)
    docs, dropped = apply_jurisdiction(docs, cfg, warnings)
    for rw, num, msg in dropped:
        bad_claim.setdefault(rw, {'num': num, 'errors': []})['errors'].append(msg)
        errors.append(msg)
    for c in docs:   # текст справки Ф-9 в документ не вставляется (её прикладывают
        if not c.get('f9_texts'):   # вручную), но по ней определяется состав лиц —
            warnings.append(f'Заявление {c["num"]} (ЛС {c["ls"]}): справка формы 9 не привязана — '
                            'состав должников может быть неполным; проверьте импорт Ф-9.')

    # каждый запуск — своя новая папка: раньше папка называлась с точностью до минуты
    # и второй запуск в ту же минуту подкладывал документы в чужой реестр
    stamp = datetime.now().strftime('%Y-%m-%d_%H-%M')
    out_root = BASE / 'output'
    out_root.mkdir(parents=True, exist_ok=True)
    out_dir, n_try = out_root / stamp, 1
    while True:
        try:
            out_dir.mkdir()
            break
        except FileExistsError:
            n_try += 1
            out_dir = out_root / f'{stamp}_{n_try}'

    report = ['ОТЧЁТ-СВЕРКИ', f'Книга: {book.name}', f'Заявлений: {len(docs)}', '']
    if bad_claim:
        report.append(f'ОШИБКИ — заявлений не сформировано: {len(bad_claim)} (остальное собрано):')
        for rw in sorted(bad_claim):
            item = bad_claim[rw]
            report.append(f'  ✗ № {item["num"]} (строка {rw}):')
            report += [f'      {m}' for m in item['errors']]
        report.append('')
    if errors:
        report.append('ОШИБКИ (прочие):')
        report += [f'  ✗ {e}' for e in errors]
        report.append('')
    if warnings:
        report.append('ПРЕДУПРЕЖДЕНИЯ (проверьте вручную):')
        report += [f'  ⚠ {w}' for w in warnings]
        report.append('')

    rows, rows_src = [], []
    ok, failed = 0, 0
    for di, c in enumerate(docs, 1):
        print(f'[{di}/{len(docs)}] собираю документ № {c["num"]}…', flush=True)
        try:
            shorts = person_short_nom(c['persons'][0])
            fname = f'{c["num"]} {FORM_WORD[c["typ"]]} {c["cat"]} {shorts} ЛС {c["ls"]}'
            if c.get('parts', 1) > 1:
                fname += f' часть {c["part"]} из {c["parts"]}'
            fname += '.docx'
            fname = platform_utils.safe_filename(fname)
            build_docx(c, cfg, out_dir / fname)
            print(f'[{di}/{len(docs)}] собрано: {fname}', flush=True)
            rows.append([c['num'], fname, FORM_WORD[c['typ']], c['cat'], c['ls'],
                         '; '.join(person_short_nom(p) for p in c['persons']), c['addr'],
                         fmt_date(c['d1']), fmt_date(c['d2']), c['dolg'],
                         fmt_date(c['p1']), fmt_date(c['p2']), c['peni'],
                         c['dolg'] + c['peni'], c['poshlina'],
                         ' / '.join(map(str, c['sud'])),
                         'дата рождения ответчика не установлена — вписать вручную'
                         if any(p.get('no_dr') for p in c['persons']) else ''])
            rows_src.append(c['row'])
            ok += 1
        except Exception as ex:  # noqa: BLE001
            failed += 1
            errors.append(f'Заявление {c["num"]}: не удалось сформировать документ — {ex}')
    if failed:
        report += ['ОШИБКИ при формировании:', *[f'  ✗ {e}' for e in errors[-failed:]]]

    # реестр
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Реестр'
    heads = ['№', 'Файл', 'Форма документа', 'Статус ответчиков', 'Лицевой счёт',
             'Ответчики (Фамилия И.О.)', 'Адрес',
             'Долг: с', 'Долг: по', 'Долг, руб.', 'Пени: с', 'Пени: по', 'Пени, руб.',
             'Цена иска, руб.', 'Госпошлина, руб.', 'Суд', 'Требует дополнения']
    ws.append(heads)
    for r in rows:
        ws.append(r)
    # если одно требование раздроблено на несколько документов (по человеку),
    # в итоге реестра оно учитывается один раз — иначе сумма задваивается
    seen_src, uniq_rows = set(), []
    for rw, r in zip(rows_src, rows):
        if rw not in seen_src:
            seen_src.add(rw)
            uniq_rows.append(r)
    sums_row = ['ИТОГО', '', '', '', '', '', '', '', '',
                sum(r[9] for r in uniq_rows), '', '', sum(r[12] for r in uniq_rows),
                sum(r[13] for r in uniq_rows), sum(r[14] for r in uniq_rows), '', '']
    ws.append(sums_row)
    for j, w in enumerate((5, 40, 6, 12, 12, 35, 35, 11, 11, 12, 11, 11, 12, 14, 14, 30, 42), 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width = w
    for cell in ws[1]:
        cell.font = openpyxl.styles.Font(bold=True)
    wb.save(out_dir / 'registry.xlsx')
    need = [r for r in rows if len(r) > 16 and r[16]]
    if need:
        report.append(f'ТРЕБУЮТ ДОПОЛНЕНИЯ ({len(need)}): у ответчика нет даты рождения — '
                      'заявления № ' + ', '.join(str(r[0]) for r in need)
                      + '. Впишите дату на листе «Должники» и пересоберите документы.')
    if len(rows) > len(uniq_rows):
        report.append(f'В реестре {len(rows)} документов по {len(uniq_rows)} исходным требованиям: '
                      'по одному требованию собрано несколько документов (на каждого человека) — '
                      'в строке «ИТОГО» сумма требования учтена один раз.')
    report.append(f'Сформировано документов: {ok} в папку: {out_dir}')

    text = '\n'.join(report)
    report_path = (out_dir if out_dir.exists() else BASE) / 'validation-report.txt'
    report_path.parent.mkdir(parents=True, exist_ok=True)
    report_path.write_text(text, encoding='utf-8')
    print(text)
    if ok == 0:
        print('')
        print('ДОКУМЕНТЫ НЕ СФОРМИРОВАНЫ: ни одно заявление не прошло проверку. '
              'Исправьте замечания из отчёта (они перечислены выше) и перезапустите сбор.')
        sys.exit(2)


if __name__ == '__main__':
    main()
