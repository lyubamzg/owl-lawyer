#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Общие функции раздела «Исполнительное производство» (ФССП).

Задача раздела: из судебных приказов (сканы) и реестра исполнительных
документов собрать заявления об исполнении и сопроводительное письмо.

Три источника данных:
  1. «Судебные приказы» — PDF со сканами (OCR). Из приказа берём: номер
     дела, дату, ФИО должников, адрес, сумму долга, госпошлину, суд.
  2. Реестр исполнительных документов в ФССП — таблица Excel: одна строка
     на должника (ФИО, адрес, № исполнительного документа, суд, суммы).
  3. Шаблоны юриста (.docx) — заявление об исполнении судебного приказа,
     заявление об исполнении исполнительного листа, сопровод приставу.

Шаблоны юриста НЕ переписываются: приложение само находит в них переменные
места по опорным словам («в сумме …», «выданному: …», «зарегистрирован(а)
по адресу: …») и подставляет значения построчно.
"""
import re
from copy import deepcopy
from datetime import date, datetime
from pathlib import Path

import docx
from docx.enum.text import WD_BREAK
from docx.oxml.ns import qn
from docx.text.run import Run

BASE = Path(__file__).resolve().parent
TEMPLATE_DIR = BASE / 'iss-templates'
BOOK = 'iss-input.xlsx'
REPORT = 'validation-report-iss.txt'
OUT_DIR = BASE / 'output-iss'
OCR_DIR = BASE / 'output' / 'ocr-iss'
FSSP_DIRECTORY = BASE / 'data' / 'fssp_departments.json'

# Дополнительные поля строки заявления: реквизиты взыскателя и адресат ФССП.
# Они заполняются при разборе судебного приказа и при необходимости
# перекрываются значениями листа «Настройки».
EXTRA_DOC_HEADERS = [
    'Взыскатель', 'ИНН взыскателя', 'КПП взыскателя', 'ОГРН взыскателя',
    'Адрес взыскателя', 'Почтовый адрес взыскателя',
    'Регистрация взыскателя', 'Банк взыскателя', 'БИК взыскателя',
    'Р/с взыскателя', 'К/с взыскателя', 'Получатель', 'Адрес получателя',
]
EXTRA_DOC_KEYS = [
    'взыскатель', 'инн_взыскателя', 'кпп_взыскателя', 'огрн_взыскателя',
    'адрес_взыскателя', 'почтовый_адрес_взыскателя',
    'регистрация_взыскателя', 'банк_взыскателя', 'бик_взыскателя',
    'рс_взыскателя', 'кс_взыскателя', 'получатель', 'адрес_получателя',
]
BASE_DOC_HEADERS = ['№', 'Вид документа', '№ исполнительного документа',
                    'Дата документа', 'ФИО должника', 'Адрес',
                    'Сумма долга', 'Госпошлина', 'Период', 'Суд', 'Примечание']
BASE_DOC_KEYS = ['№', 'вид', 'номер', 'дата', 'фио', 'адрес', 'сумма',
                 'госпошлина', 'период', 'суд', 'примечание']

MONTHS = ('января', 'февраля', 'марта', 'апреля', 'мая', 'июня',
          'июля', 'августа', 'сентября', 'октября', 'ноября', 'декабря')

# ─────────────────────────────────────────────────── разбор судебного приказа ──
CASE_NO_RE = re.compile(r'(?:Дело|Производство)\s*№\s*([\d\-–/]+)',
                        re.IGNORECASE)
DATE_RE = re.compile(r'(\d{1,2})\s+([а-яё]+)\s+(\d{4})\s*года', re.IGNORECASE)
GOSPOSHLINA_RE = re.compile(
    r'пошлин\w*\s+в\s+размере\s+(?P<rub>[\d\s]+)\s*руб\.'
    r'(?:\s*(?P<kop>[\d\s]+)\s*коп\.)?', re.IGNORECASE)
DEBT_RE = re.compile(
    r'задолженност[^\n]{0,500}?в\s+размере\s+(?P<rub>[\d\s]+)\s*руб\.'
    r'(?:\s*(?P<kop>[\d\s]+)\s*коп\.)?', re.IGNORECASE)
COURT_RE = re.compile(
    r'Судебн(?:ый|ого|ым|ом)\s+участок[а]?\s*№\s*(\d+)', re.IGNORECASE)
FIO_RE = re.compile(
    r'([А-ЯЁ][а-яё\-]+(?:\s+[А-ЯЁ][а-яё\-]+){1,2})'
    r'(?:\s*,\s*\d{1,2}\.\d{1,2}\.\d{4}\s*года\s+рождения)?')
# ФИО вместе с датой рождения — самый надёжный признак в приказе
FIO_DOB_RE = re.compile(
    r'([А-ЯЁ][а-яё\-]+(?:\s+[А-ЯЁ][а-яё\-]+){1,2})\s*,'
    r'\s*\d{1,2}\.\d{1,2}\.\d{4}\D{0,3}года.{0,12}?рождения')
ADDR_RE = re.compile(
    r'(?:зарегистрированн\w*|проживающ\w*)\s+по\s*[-–—]?\s*адресу:\s*'
    r'(?P<addr>[^\n]+)', re.IGNORECASE)
ADDR_CUT_RE = re.compile(
    r'\s*,?\s*(?:исследовав|вынесен|вынесении|и\s+приложенных|руководствуясь|'
    r'Должник\s+вправе|Указанные\s+суммы|паспорт|ИНН|СНИЛС|[-–—]\s*[А-ЯЁ])',
    re.IGNORECASE)


def extra_blank():
    """Пустые значения дополнительных полей строки заявления."""
    return {key: '' for key in EXTRA_DOC_KEYS}


def _org_short_name(raw):
    """«Общества с ограниченной ответственностью «Ромашка»» → «ООО «Ромашка»»."""
    text = _norm_text(raw).strip(' ,;')
    if not text:
        return ''
    text = re.sub(r'^(?:Взыскатель|Истец)\s*:\s*', '', text,
                  flags=re.IGNORECASE)
    m = re.search(r'[«"]([^»"]+)[»"]', text)
    quoted = m.group(1).strip() if m else ''
    low = text.lower()
    form = ''
    if re.search(r'\bпао\b', low) or 'публичн' in low and 'акционерн' in low:
        form = 'ПАО'
    elif re.search(r'\bоао\b', low) or 'открыт' in low and 'акционерн' in low:
        form = 'ОАО'
    elif re.search(r'\bзао\b', low) or 'закрыт' in low and 'акционерн' in low:
        form = 'ЗАО'
    elif re.search(r'\bао\b', low) or 'акционерн' in low:
        form = 'АО'
    elif re.search(r'\bооо\b', low) or (
            'обществ' in low and ('огранич' in low or 'отранич' in low)):
        form = 'ООО'
    elif re.search(r'\bмуп\b', low) or 'муниципальн' in low and 'унитарн' in low:
        form = 'МУП'
    elif re.search(r'\bгуп\b', low) or 'государственн' in low and 'унитарн' in low:
        form = 'ГУП'
    elif re.search(r'\bгку\b', low) or 'государственн' in low and 'казенн' in low:
        form = 'ГКУ'
    elif re.search(r'\bано\b', low) or 'автономн' in low and 'некоммерческ' in low:
        form = 'АНО'
    elif re.search(r'\bип\b', low) or 'индивидуальн' in low and 'предпринимател' in low:
        form = 'ИП'
    if quoted:
        if form == 'ИП':
            return 'ИП %s' % quoted
        if form:
            return '%s «%s»' % (form, quoted)
        return text
    return text


def parse_claimant(text):
    """Реквизиты взыскателя из текста судебного приказа.

    Возвращает словарь с ключами EXTRA_DOC_KEYS (взыскатель, ИНН/КПП/ОГРН,
    адреса, регистрация, банковские реквизиты). Незаполненные поля — пустые.
    """
    out = extra_blank()
    flat = _norm_text(text)

    m = re.search(
        r'заявление\s+взыскателя\s*[:：—–-]\s*(.+?)(?=,\s*(?:место\s+нахождения|'
        r'расположенн\w*|зарегистрированн\w*|ИНН|ОГРН|КПП|к\s+должник\w*|'
        r'о\s+вынесении)|$)', flat, re.IGNORECASE)
    if not m:
        # запасной вариант: «взыскатель — …» в тексте решения
        m = re.search(r'взыскател\w*\s*[:：—–-]\s*([^,;]+)', flat,
                      re.IGNORECASE)
    if m:
        out['взыскатель'] = _org_short_name(m.group(1))

    m = re.search(
        r'место\s+нахождения\s*:\s*(.+?)(?=,\s*(?:адрес\s+для\s+корреспонденции|'
        r'ИНН|КПП|ОГРН|дата\s+государственной\s+регистрации)|$)',
        flat, re.IGNORECASE)
    if not m:
        m = re.search(
            r'расположенн\w*\s+по\s+адресу\s*:\s*(.+?)(?=,\s*(?:ИНН|ОГРН|'
            r'КПП|с\s+должник\w*)|$)', flat, re.IGNORECASE)
    if m:
        out['адрес_взыскателя'] = m.group(1).strip(' ,.')

    m = re.search(
        r'адрес\s+для\s+корреспонденции\s*:\s*(.+?)(?=,\s*(?:ИНН|КПП|ОГРН|'
        r'дата\s+государственной\s+регистрации)|$)', flat, re.IGNORECASE)
    if m:
        out['почтовый_адрес_взыскателя'] = m.group(1).strip(' ,.')
    elif out['адрес_взыскателя']:
        out['почтовый_адрес_взыскателя'] = out['адрес_взыскателя']

    m = re.search(r'ИНН\s*[:№]?\s*(\d{10,12})', flat, re.IGNORECASE)
    if m:
        out['инн_взыскателя'] = m.group(1)
    m = re.search(r'К[ИП][ПИ]\s*[:№]?\s*(\d{9})', flat, re.IGNORECASE)
    if m:
        out['кпп_взыскателя'] = m.group(1)
    m = re.search(r'ОГРН\s*[:№]?\s*(\d{13})', flat, re.IGNORECASE)
    if m:
        out['огрн_взыскателя'] = m.group(1)
    m = re.search(
        r'дата\s+государственной\s+регистрации\s+'
        r'(\d{1,2}\.\d{1,2}\.\d{4})', flat, re.IGNORECASE)
    if m:
        out['регистрация_взыскателя'] = m.group(1)

    m = re.search(r'БИК\s*[:№]?\s*(\d{9})', flat, re.IGNORECASE)
    if m:
        out['бик_взыскателя'] = m.group(1)
    m = re.search(r'р\s*/\s*с\s*[:№]?\s*(\d{20})', flat, re.IGNORECASE)
    if m:
        out['рс_взыскателя'] = m.group(1)
    m = re.search(r'к\s*/\s*с\s*[:№]?\s*(\d{20})', flat, re.IGNORECASE)
    if m:
        out['кс_взыскателя'] = m.group(1)
    m = re.search(
        r'БИК\s*[:№]?\s*\d{9}\s+(.+?)\s+р\s*/\s*с\s*[:№]?\s*\d{20}',
        flat, re.IGNORECASE)
    if m:
        out['банк_взыскателя'] = m.group(1).strip(' ,.')

    for key in ('адрес_взыскателя', 'почтовый_адрес_взыскателя'):
        value = out.get(key, '')
        if value:
            value = value.replace('°', '').replace('г.Госно', 'г.Тосно')
            out[key] = _norm_text(value).strip(' ,.')
    return out


def load_fssp_directory():
    """Справочник отделов ФССП (data/fssp_departments.json)."""
    import json
    try:
        data = json.loads(FSSP_DIRECTORY.read_text(encoding='utf-8'))
    except (OSError, ValueError):
        return []
    return data.get('departments') or []


def detect_fssp(court, address=''):
    """По названию суда и адресу должника определить отдел ФССП.

    Возвращает {'получатель': ..., 'адрес_получателя': ...}; если отдел
    не найден в справочнике — пустые строки.
    """
    court_low = _norm_text(court).lower()
    addr_low = _norm_text(address).lower()
    best = None
    best_score = 0
    for dep in load_fssp_directory():
        score = 0
        for alias in dep.get('aliases') or []:
            alias_low = str(alias).lower()
            if not alias_low:
                continue
            if alias_low in court_low:
                score = max(score, 3)
            if alias_low in addr_low:
                score = max(score, 2)
        region = str(dep.get('region') or '').lower()
        if region and (region in court_low or region in addr_low):
            score += 1
        if score > best_score:
            best = dep
            best_score = score
    if not best:
        return {'получатель': '', 'адрес_получателя': ''}
    return {
        'получатель': str(best.get('name') or '').strip(),
        'адрес_получателя': str(best.get('address') or '').strip(),
        'телефон_получателя': str(best.get('phone') or '').strip(),
        'email_получателя': str(best.get('email') or '').strip(),
    }


def _num(value):
    """'5913' / '5 913' → 5913.0; None → None."""
    if value is None:
        return None
    s = re.sub(r'[\s ]', '', str(value))
    if not s:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def money(value):
    """12345.6 → «12 345,60»."""
    try:
        num = float(str(value).replace(' ', '').replace(',', '.'))
    except (TypeError, ValueError):
        return str(value or '').strip()
    return '{:,.2f}'.format(num).replace(',', ' ').replace('.', ',')


def money_words(value):
    """Сумма в виде шаблона юриста: «51885 руб. 77 коп.»."""
    try:
        num = float(str(value).replace(' ', '').replace(',', '.'))
    except (TypeError, ValueError):
        return str(value or '').strip()
    rub = int(num)
    kop = int(round((num - rub) * 100))
    if kop == 100:
        rub += 1
        kop = 0
    return '%d руб. %02d коп.' % (rub, kop)


def _as_date(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    s = str(value or '').strip()
    if not s:
        return None
    for fmt in ('%d.%m.%Y', '%d.%m.%y', '%Y-%m-%d'):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    m = re.search(r'(\d{1,2})\.(\d{1,2})\.(\d{2,4})', s)
    if m:
        d, mo, y = (int(x) for x in m.groups())
        if y < 100:
            y += 2000
        try:
            return date(y, mo, d)
        except ValueError:
            return None
    return None


def date_plain(value):
    d = _as_date(value)
    return d.strftime('%d.%m.%Y') if d else str(value or '').strip()


def date_words(value):
    """«06 октября 2026 года»."""
    d = _as_date(value)
    if not d:
        return str(value or '').strip()
    return '%02d %s %d года' % (d.day, MONTHS[d.month - 1], d.year)


def parse_case_date(text):
    """Дата приказа: «06 октября 2026 года» → date."""
    m = DATE_RE.search(text)
    if not m:
        return None
    day, mon, year = m.groups()
    low = mon.lower().strip()
    for i, name in enumerate(MONTHS, 1):
        if name.startswith(low[:3]) or low.startswith(name[:3]):
            try:
                return date(int(year), i, int(day))
            except ValueError:
                return None
    return None


# ──────────────────────── ФИО: родительный падеж (из приказа) → именительный ──
FEMALE_PATRONYMIC_RE = re.compile(
    r'(вна|евна|ична|инична|вны|евны|ичны|иничны)$', re.IGNORECASE)
MALE_PATRONYMIC_RE = re.compile(
    r'(ович|евич|ич|ог|ов|ев|ин|ын|ик|овича|евича|ога|ова|ева|ина)$',
    re.IGNORECASE)


def _gender_of(surname, name, patronymic):
    p = patronymic.lower()
    if p.endswith(('ович', 'евич', 'ич', 'овича', 'евича', 'ича',
                   'овичу', 'евичу', 'ичу')):
        return 'm'
    if p.endswith(('овна', 'евна', 'ична', 'инична', 'овны', 'евны',
                   'ичны', 'иничны', 'овне', 'евне', 'ичне', 'иничне')):
        return 'f'
    s = surname.lower()
    if s.endswith(('овой', 'евой', 'ёвой', 'иной', 'ской', 'цкой')):
        return 'f'
    return ''


def _male_name(name):
    special = {
        'павла': 'Павел', 'павлу': 'Павел', 'петра': 'Петр', 'петру': 'Петр',
        'никиты': 'Никита', 'никиту': 'Никита', 'никите': 'Никита',
        'кузьмы': 'Кузьма', 'кузьме': 'Кузьма', 'фомы': 'Фома',
        'ильи': 'Илья', 'илье': 'Илья', 'даниила': 'Даниил',
    }
    low = name.lower()
    if low in special:
        return special[low]
    if low.endswith('ея'):
        return name[:-2] + 'ей'
    if low.endswith('ия'):
        return name[:-2] + 'ий'
    if low.endswith('ая'):
        return name[:-2] + 'ай'
    if low.endswith('рю'):
        return name[:-2] + 'рь'
    if low.endswith('ю'):
        return name[:-1] + 'й'
    if low.endswith('е'):
        return name[:-1] + 'а'
    if low.endswith('ы'):
        return name[:-1] + 'а'
    if low.endswith('я'):
        return name[:-1] + 'ь'
    if low.endswith('а') and len(name) > 2:
        return name[:-1]
    if low.endswith('у') and len(name) > 2:
        return name[:-1]
    return name


def _female_name(name):
    special = {
        'любови': 'Любовь', 'ольги': 'Ольга', 'натальи': 'Наталья',
        'софьи': 'Софья', 'марии': 'Мария', 'анастасии': 'Анастасия',
        'юлии': 'Юлия', 'виктории': 'Виктория', 'евгении': 'Евгения',
        'люси': 'Люся', 'люсе': 'Люся', 'блене': 'Елена',
        'алиие': 'Алина', 'алииа': 'Алина', 'диме': 'Дина',
    }
    low = name.lower()
    if low in special:
        return special[low]
    if low.endswith('ии'):
        return name[:-2] + 'ия'
    if low.endswith('ье'):
        return name[:-2] + 'ья'
    if low.endswith('льи'):
        return name[:-3] + 'лья'
    if low.endswith('е'):
        return name[:-1] + 'а'
    if low.endswith('ы'):
        return name[:-1] + 'а'
    if low.endswith('и'):
        return name[:-1] + 'а'
    return name


def _male_surname(s):
    low = s.lower()
    if low.endswith('юка'):
        # фамилии на «-юк» склоняются: «…юка» → «…юк».
        # Остальные на «-ка/‑га/‑ха» не склоняем («Жука», «Лука»).
        return s[:-1]
    if low.endswith(('ова', 'ева', 'ёва', 'ина', 'ына')):
        return s[:-1]
    if low.endswith(('ову', 'еву', 'ёву', 'ину', 'ыну')):
        return s[:-1]
    if low.endswith(('ого', 'ому')):
        stem = s[:-3]
        return stem + ('ий' if stem.lower().endswith(('ск', 'цк')) else 'ой')
    if low.endswith(('его', 'ему')):
        return s[:-3] + 'ий'
    if low.endswith('а') and len(s) > 3 and not low.endswith(
            ('ка', 'га', 'ха', 'ша', 'ща', 'ча', 'жа', 'ца')):
        return s[:-1]
    if low.endswith('у') and len(s) > 3:
        return s[:-1]
    return s


def _female_surname(s):
    low = s.lower()
    for end, repl in (
        ('овой', 'ова'), ('евой', 'ева'), ('ёвой', 'ёва'),
        ('иной', 'ина'), ('ыной', 'ына'),
        ('ской', 'ская'), ('цкой', 'цкая'), ('кой', 'кая'),
    ):
        if low.endswith(end):
            return s[:-len(end)] + repl
    if low.endswith('ой'):
        return s[:-2] + 'ая'
    if low.endswith('овы'):
        return s[:-1]
    if low.endswith('евы'):
        return s[:-1]
    return s


def fio_to_nominative(fio):
    """ФИО из приказа (родительный/дательный падеж) → именительный.

    Пол определяется по отчеству; для типовых русских окончаний фамилия,
    имя и отчество приводятся к именительному падежу. Если пол определить
    не удалось, строка возвращается без изменений.
    """
    parts = str(fio or '').split()
    if len(parts) < 2:
        return fio
    surname, name = parts[0], parts[1]
    patronymic = parts[2] if len(parts) > 2 else ''
    gender = _gender_of(surname, name, patronymic)
    if gender == 'm':
        p = patronymic
        pl = p.lower()
        if pl.endswith(('овича', 'евича', 'ича')):
            p = p[:-1]
        elif pl.endswith(('овичу', 'евичу', 'ичу')):
            p = p[:-1]
        result = ' '.join(x for x in [
            _male_surname(surname), _male_name(name), p] if x)
    elif gender == 'f':
        p = patronymic
        pl = p.lower()
        if pl.endswith('овны'):
            p = p[:-4] + 'овна'
        elif pl.endswith('евны'):
            p = p[:-4] + 'евна'
        elif pl.endswith('ичны'):
            p = p[:-4] + 'ична'
        elif pl.endswith('овне'):
            p = p[:-4] + 'овна'
        elif pl.endswith('евне'):
            p = p[:-4] + 'евна'
        elif pl.endswith('ичне'):
            p = p[:-4] + 'ична'
        result = ' '.join(x for x in [
            _female_surname(surname), _female_name(name), p] if x)
    else:
        return fio
    return result


def _norm_text(text):
    return re.sub(r'\s+', ' ', text or '')


def parse_order(text):
    """Разобрать текст одного судебного приказа.

    Возвращает словарь полей (пустые — если не нашлось).
    """
    out = {'номер_дела': '', 'дата': '', 'суд': '', 'номер_участка': '',
           'фио': '', 'адрес': '', 'сумма': '', 'госпошлина': '',
           'период': '', 'должников': []}
    out.update(extra_blank())
    flat = _norm_text(text)

    m = CASE_NO_RE.search(text)
    if m:
        out['номер_дела'] = m.group(1).strip()
    d = parse_case_date(text)
    if d:
        out['дата'] = d

    # суд — из шапки приказа: «Судебный участок № 75 <района> …»
    m = COURT_RE.search(text)
    if m:
        out['номер_участка'] = m.group(1)
        head = ''
        for line in text.splitlines():
            if 'участок' in line.lower() and '№' in line:
                head = re.sub(r'\s+', ' ', line).strip()
                break
        head = re.sub(r'^\d{6}\b.*$', '', head).strip()
        out['суд'] = head or ('Судебный участок № %s' % m.group(1))

    m = GOSPOSHLINA_RE.search(flat)
    if m:
        rub = _num(m.group('rub'))
        kop = _num(m.group('kop')) or 0
        if rub is not None:
            out['госпошлина'] = rub + kop / 100

    m = DEBT_RE.search(flat)
    if m:
        rub = _num(m.group('rub'))
        kop = _num(m.group('kop')) or 0
        if rub is not None:
            out['сумма'] = rub + kop / 100

    m = re.search(r'за\s+период\s+с\s+([\d.]+)\s+по\s+([\d.]+)', flat)
    if m:
        out['период'] = 'с %s по %s' % (m.group(1), m.group(2))

    m = ADDR_RE.search(flat)
    if m:
        addr = ADDR_CUT_RE.split(m.group('addr'))[0]
        addr = addr.strip(' ,.')
        addr = re.sub(r'[\s,;о©]+$', '', addr)
        out['адрес'] = addr

    # должники — между «с должник(ов)» и «зарегистрированн»
    block = ''
    mb = re.search(r'(?:с|к)\s+должник\w*\s*[—:-]?\s*(?P<body>.+?)'
                   r'(?=о\s+вынесении|исследовав|РЕШИЛ|Должник\s+вправе|$)',
                   flat, re.IGNORECASE)
    if mb:
        block = mb.group('body')
    names = []
    # надёжный признак — ФИО, за которым идёт дата рождения
    for m in FIO_DOB_RE.finditer(block):
        fio = ' '.join(m.group(1).split()).strip(',')
        if fio and fio not in names:
            names.append(fio)
    if not names:
        # запасной вариант: ФИО в начале каждого фрагмента списка
        for piece in re.split(r',(?=\s*[А-ЯЁ][а-яё]+\s+[А-ЯЁ])', block):
            piece = piece.strip()
            m = FIO_RE.match(piece)
            if not m:
                continue
            fio = ' '.join(m.group(1).split()).strip(',')
            # обрывок вида «Город Область» — это не ФИО
            if not fio or fio in names or len(fio.split()) < 2:
                continue
            if fio.lower().startswith(('урожен', 'паспорт')):
                continue
            names.append(fio)
    out['должников'] = names
    if names:
        out['фио'] = ', '.join(names)

    # Взыскатель — из шапки приказа; адресат — отдел ФССП по суду/адресу.
    out.update(parse_claimant(text))
    out.update(detect_fssp(out.get('суд', ''), out.get('адрес', '')))
    return out


def ocr_scan(path, cache_dir=None):
    """Скан или фотография → текст каждой страницы.

    PDF распознаётся постранично, картинка — как одна страница. Результат
    кэшируется: повторный импорт не гоняет OCR заново.
    """
    import platform_utils
    cache_dir = Path(cache_dir or OCR_DIR)
    cache_dir.mkdir(parents=True, exist_ok=True)
    path = Path(path)
    if path.suffix.lower() != '.pdf':
        import doc_formats
        cache = cache_dir / (platform_utils.ascii_filename(path.stem) + '.txt')
        if cache.exists() and cache.stat().st_size > 0:
            raw = cache.read_text(encoding='utf-8', errors='replace')
        else:
            pages = doc_formats.ocr_pages(path, cache_dir, psm='6')
            raw = '\n\n=== страница ===\n\n'.join(pages)
            cache.write_text(raw, encoding='utf-8')
        return split_pages(raw)
    stem = platform_utils.ascii_filename(path.stem)
    cache = cache_dir / (stem + '.txt')
    if cache.exists() and cache.stat().st_size > 0:
        raw = cache.read_text(encoding='utf-8', errors='replace')
    else:
        import subprocess
        img_dir = cache_dir / ('img-' + stem)
        img_dir.mkdir(parents=True, exist_ok=True)
        subprocess.run(['pdftoppm', '-r', '300', '-gray', '-png',
                        str(path), str(img_dir / 'p')], check=True)
        pages = []
        for img in sorted(img_dir.glob('p-*.png')):
            out = cache_dir / platform_utils.ascii_filename(img.stem)
            subprocess.run(['tesseract', str(img), str(out), '-l', 'rus',
                            '--psm', '6'], check=True, capture_output=True, cwd=BASE,
                           env=platform_utils.child_env())
            pages.append((out.with_suffix('.txt')).read_text(
                encoding='utf-8', errors='replace'))
            try:
                img.unlink()
            except OSError:
                pass
        raw = '\n\n=== страница ===\n\n'.join(pages)
        cache.write_text(raw, encoding='utf-8')
    return split_pages(raw)


def split_pages(raw):
    """Текст с разделителями страниц → список страниц."""
    parts = re.split(r'\n\s*===?\s*страница\s*===?\s*\n', raw)
    return [p for p in parts if p.strip()]


# ───────────────────────────────────────────────────── работа с шаблонами ──
def _all_runs(par):
    """Все run'ы абзаца по порядку — включая текст внутри гиперссылок."""
    runs = []
    for child in par._p:
        tag = child.tag.split('}')[-1]
        if tag == 'r':
            runs.append(Run(child, par))
        elif tag == 'hyperlink':
            for r in child.findall(qn('w:r')):
                runs.append(Run(r, par))
    return runs


def _run_map(par):
    """[(run, начало, конец)] — границы символов абзаца по run'ам."""
    out, pos = [], 0
    for r in _all_runs(par):
        out.append((r, pos, pos + len(r.text)))
        pos += len(r.text)
    return out


def _has_text(run):
    return run._r.find(qn('w:t')) is not None


def unlink_fields(par):
    """Расцепить поля Word (MERGEFIELD) — оставить только текст.

    Важно: сами run'ы остаются (в них может быть оформление места для
    значения), удаляются только служебные элементы поля. Иначе смещения
    в абзаце «поедут» и значения попадут не туда.
    """
    for r in list(_all_runs(par)):
        el = r._r
        for tag in ('w:fldChar', 'w:instrText'):
            node = el.find(qn(tag))
            if node is not None:
                el.remove(node)


# ──────────────────────────────── карта абзаца: текст и пустые run'ы ──
# В шаблонах юриста места для значений — пустые run'ы Word (без текста).
# Поэтому работаем не по символам, а по run'ам: пустой run'ы = «место
# для значения», обычный текст = уже заполненный образец.
def par_map(par):
    """(синтетический текст, позиции).

    Позиция: (run, смещение в run'е, признак «пустое место»).
    Пустой run даёт в синтетическом тексте один символ-заглушку, чтобы
    границы мест не «съезжали».
    """
    text = []
    positions = []
    for r in _all_runs(par):
        if _has_text(r):
            for j, _ch in enumerate(r.text):
                text.append(r.text[j])
                positions.append((r, j, False))
        else:
            text.append('\x00')
            positions.append((r, 0, True))
    return ''.join(text), positions


def _covered(selection):
    """Сгруппировать позиции по run'ам: [(run, от, до)]."""
    out = []
    for run, off, _empty in selection:
        if out and out[-1][0] is run:
            out[-1] = (run, out[-1][1], off + 1)
        else:
            out.append((run, off, off + 1))
    return out


def _cut(run, lo, hi):
    """Убрать из run'а символы [lo:hi)."""
    text = run.text
    if lo >= len(text):
        return
    run.text = text[:lo] + text[min(hi, len(text)):]


def move_leading_comma(paras, pi):
    """Перенести запятую из начала следующего абзаца в конец текущего.

    В шаблоне заявления ФИО стоит в конце абзаца, а запятая перед словом
    «зарегистрирован(а)» — в начале следующего. После подстановки ФИО
    запятая оказывается одна на строке — переносим её к ФИО.
    """
    if pi + 1 >= len(paras):
        return
    cur, nxt = paras[pi], paras[pi + 1]
    text, _ = par_map(nxt)
    if not text.startswith(','):
        return
    for r, s, e in _run_map(nxt):
        if _has_text(r) and r.text.startswith(','):
            r.text = r.text[1:]
            break
    else:
        return
    runs = [r for r in _all_runs(cur) if _has_text(r)]
    if runs:
        runs[-1].text = runs[-1].text + ','


def apply_value(par, start, end, value):
    """Поставить значение в место [start:end) абзаца (границы в par_map).

    Если в месте есть текст (заполненный образец) — заменяем его,
    сохраняя оформление. Если места нет (пустой шаблон) — вписываем
    значение в эту точку: пустой run' рядом становится местом для
    значения, иначе вставляем текст в соседний run.
    """
    _text, positions = par_map(par)
    if start >= end:
        # пустое место — вписываем значение прямо сюда
        return insert_at(par, start, value)
    selection = positions[start:end]
    if not selection:
        return False
    text_runs = [p for p in selection if not p[2]]
    if text_runs:
        first = True
        for run, lo, hi in _covered(text_runs):
            text = run.text
            rest = text[hi:]
            tail = '' if not rest.strip() else rest
            if first:
                run.text = text[:lo] + value + tail
                first = False
            else:
                run.text = text[:lo] + tail
        return True
    placeholders = [p for p in selection if p[2]]
    if placeholders:
        run, off, _ = placeholders[0]
        run.text = run.text[:off] + value + run.text[off:]
        return True
    return False


def replace_span(par, start, end, new_text):
    """Заменить символы [start:end) абзаца, сохранив оформление первого run'а."""
    first = True
    for r, s, e in _run_map(par):
        if e <= start or s >= end:
            continue
        if not _has_text(r):
            continue
        ls, le = max(start, s) - s, min(end, e) - s
        text = r.text
        if first:
            r.text = text[:ls] + new_text + text[le:]
            first = False
        else:
            r.text = text[:ls] + text[le:]


def insert_at(par, pos, text):
    """Вставить текст в позицию pos синтетического текста абзаца.

    Позиции считаются так же, как в par_map: пустой run занимает один
    символ-заглушку. Иначе значение встанет не туда. Если в этой точке
    оказался пустой run' — это готовое место для значения: заполняем его,
    оформление сохраняется.
    """
    _text, positions = par_map(par)
    for index, (run, off, empty) in enumerate(positions):
        if index < pos:
            continue
        if empty:
            run.text = text
            return True
        run.text = run.text[:off] + text + run.text[off:]
        return True
    for run, _off, empty in reversed(positions):
        if not empty:
            run.text = run.text + text
            return True
    par.add_run(text)
    return False


def set_span(par, start, end, text):
    """Поставить текст в диапазон [start:end); если диапазон пуст — вставить."""
    if end > start:
        replace_span(par, start, end, text)
    else:
        insert_at(par, start, text)


def template_files():
    """Шаблоны раздела, которые лежат рядом с программой."""
    if not TEMPLATE_DIR.is_dir():
        return []
    return sorted(TEMPLATE_DIR.glob('*.docx'))


def pick_template(kind, settings=None):
    """Выбрать шаблон по виду: 'сп' / 'ил' / 'сопровод'.

    Сначала — тот, что указан в настройках; иначе первый подходящий
    по имени файла.
    """
    settings = settings or {}
    name = str(settings.get('шаблон_' + kind) or '').strip()
    if name:
        p = TEMPLATE_DIR / name
        if p.is_file():
            return p
    files = template_files()
    for f in files:
        low = f.name.lower()
        if kind == 'сп' and 'приказ' in low:
            return f
        if kind == 'ил' and 'лист' in low:
            return f
        if kind == 'сопровод' and ('сопровод' in low or 'сопр' in low):
            return f
    return files[0] if files else None


# ───────────────────────────────────────── разбор шаблона заявления ──
# Переменные места ищем по опорным словам. Значение подставляется между
# ними. Так работает и с пустым шаблоном (места пустые), и с заполненным
# образцом — в обоих случаях находим границы по одним и тем же словам.
SUM_MARKS = [
    ('взысканные в сумме ', ' и государственную пошлину'),
    ('в сумме ', ' и государственную пошлину'),
]
GOSH_MARKS = [
    ('пошлину в сумме ', ', по исполнительному листу'),
    ('пошлину в сумме ', ' по судебному приказу'),
    ('пошлину в сумме ', ', по судебному приказу'),
]
DOCNO_MARKS = [
    ('исполнительному листу № ', ' года, выданному'),
    ('исполнительному листу № ', ', выданному'),
    ('судебному приказу дело № ', ', выданному'),
    ('судебному приказу № ', ', выданному'),
]
COURT_MARKS = [
    ('выданному: ', ' в отношении должника'),
    ('выданному:', ' в отношении должника'),
]


def _span_between(text, start_mark, end_mark):
    """(начало, конец) значения между опорными словами — без лишних пробелов."""
    i = text.find(start_mark)
    if i == -1:
        return None
    start = i + len(start_mark)
    j = text.find(end_mark, start)
    if j == -1:
        return None
    while start < j and text[start] == ' ':
        start += 1
    end = j
    while end > start and text[end - 1] == ' ':
        end -= 1
    return start, end


def _find_marks(text, marks):
    for sm, em in marks:
        span = _span_between(text, sm, em)
        if span:
            return span
    return None


def analyze(doc):
    """Найти в шаблоне заявления переменные места.

    Возвращает {поле: (абзац, начало, конец)} — границы в карте абзаца
    (см. par_map). Пустой диапазон (начало == конец) — место вставки.
    """
    slots = {}
    paras = doc.paragraphs

    # абзац с «Прошу перечислить…» — суммы, номер документа, суд
    for i, par in enumerate(paras):
        text, _pos = par_map(par)
        if 'Прошу перечислить' not in text:
            continue
        span = _find_marks(text, SUM_MARKS)
        if span:
            slots['сумма'] = (i,) + span
        span = _find_marks(text, GOSH_MARKS)
        if span:
            slots['госпошлина'] = (i,) + span
        span = _find_marks(text, DOCNO_MARKS)
        if span:
            slots['номер_документа'] = (i,) + span
        span = _find_marks(text, COURT_MARKS)
        if span:
            slots['суд'] = (i,) + span
        break

    # «Подлинник исполнительного листа дела № …» — тот же номер документа
    for i, par in enumerate(paras):
        text, _pos = par_map(par)
        if 'Подлинник' not in text:
            continue
        for sm, em in (('исполнительного листа дела № ', '. в 1 экз'),
                       ('исполнительного листа дела № ', ' в 1 экз'),
                       ('судебного приказа дела № ', '. в 1 экз'),
                       ('судебного приказа дела № ', ' в 1 экз')):
            span = _span_between(text, sm, em)
            if span:
                slots['номер_приложения'] = (i,) + span
                break
        break

    # дата и номер заявления — строка «От __15.07.2026 г. № б/н…»
    for i, par in enumerate(paras):
        text, _pos = par_map(par)
        if not text.strip().startswith('От '):
            continue
        m = re.search(r'От\s+_*[\d]{1,2}\.[\d]{1,2}\.[\d]{4}_*\s*г_*', text)
        if m:
            slots['дата_заявления'] = (i, m.start(), m.end())
        m = re.search(r'№\s*_*б/н_*', text)
        if m:
            slots['номер_заявления'] = (i, m.start(), m.end())
        break

    # ФИО и адрес — абзац с «зарегистрирован(а) по адресу:»
    for i, par in enumerate(paras):
        text, positions = par_map(par)
        if 'зарегистрирован(а) по адресу' not in text:
            continue
        k = text.find('зарегистрирован(а) по адресу')
        # ФИО стоит непосредственно перед «зарегистрирован(а) по адресу».
        # В одних шаблонах оно уже стоит (образец), в других — на его месте
        # пустые run'ы: тогда ФИО вписывается туда же.
        trimmed = text[:k].rstrip()
        name = trimmed[:-1].rstrip() if trimmed.endswith(',') else trimmed
        if name:
            start = text.rfind(name, 0, k)
            if start == -1:
                start = 0
            slots['фио'] = (i, start, start + len(name))
        else:
            # пустое место — ищем по run'ам перед «зарегистрирован(а)»
            empty_pos = [n for n, (_r, _o, empty) in enumerate(positions[:k])
                         if empty]
            if empty_pos:
                slots['фио'] = (i, empty_pos[0], empty_pos[-1] + 1)
            elif i > 0:
                prev, prev_pos = par_map(paras[i - 1])
                mark = 'в отношении должника:'
                p = prev.find(mark)
                if p != -1:
                    # ФИО вписывается после «должника: » — вместе с пробелом,
                    # иначе в документе получится «должника:Иванов».
                    at = p + len(mark)
                    while at < len(prev) and prev[at] == ' ':
                        at += 1
                    slots['фио'] = (i - 1, at, at)
                else:
                    slots['фио'] = (i, 0, 0)
            else:
                slots['фио'] = (i, 0, 0)
        # адрес — после «по адресу:»
        p = text.find('по адресу:', k)
        if p != -1:
            a_start = p + len('по адресу:')
            a_end = len(text)
            while a_end > a_start and text[a_end - 1] in ' .':
                a_end -= 1
            while a_start < a_end and text[a_start] == ' ':
                a_start += 1
            slots['адрес'] = (i, a_start, a_end)
        break
    return slots


def describe_slots(slots):
    """Человекочитаемое описание найденных мест — показываем юристу."""
    names = {'сумма': 'сумма долга', 'госпошлина': 'госпошлина',
             'номер_документа': '№ исполнительного документа',
             'номер_приложения': '№ документа в приложениях',
             'дата_заявления': 'дата заявления',
             'суд': 'суд, выдавший документ', 'фио': 'ФИО должника',
             'адрес': 'адрес должника'}
    return [(names.get(k, k), v[0] + 1) for k, v in slots.items()]


def extract_requisites(doc):
    """Реквизиты взыскателя из шапки шаблона — для листа «Настройки»."""
    out = {}
    paras = doc.paragraphs
    for i, p in enumerate(paras):
        t = p.text
        if 'Адрес юридический:' in t:
            out['юр_адрес_1'] = t.split('Адрес юридический:', 1)[1].strip()
            if i + 1 < len(paras):
                out['юр_адрес_2'] = paras[i + 1].text.strip()
        elif 'Адрес почтовый:' in t:
            out['почт_адрес_1'] = t.split('Адрес почтовый:', 1)[1].strip()
            if i + 1 < len(paras):
                out['почт_адрес_2'] = paras[i + 1].text.strip()
        elif t.strip().startswith('Тел.'):
            out['телефон'] = t.split('Тел.', 1)[1].strip().rstrip(',')
        elif t.strip().startswith('факс'):
            out['факс'] = t.split('факс', 1)[1].strip()
        elif 'Электронный адрес' in t:
            out['email'] = t.split('Электронный адрес', 1)[1].lstrip(': ')
        elif t.strip().startswith('Р/с'):
            out['р_с'] = t.split('Р/с', 1)[1].strip()
        elif t.strip().startswith('К/с'):
            out['к_с'] = t.split('К/с', 1)[1].strip()
        elif t.strip().startswith('БИК'):
            rest = t.split('БИК', 1)[1].strip()
            parts = rest.split('ИНН')
            out['бик'] = parts[0].strip()
            if len(parts) > 1:
                out['инн'] = parts[1].strip()
        elif t.strip().startswith('КПП'):
            out['кпп'] = t.split('КПП', 1)[1].strip()
        elif 'Взыскатель:' in t:
            m = re.search(r'Взыскатель:\s*([^,;]+)', t)
            if m:
                out['взыскатель'] = m.group(1).strip()
            m = re.search(r'ОГРН[:\s]*([\d]+)', t)
            if m:
                out['огрн'] = m.group(1)
        elif 'ОГРН' in t:
            m = re.search(r'ОГРН[:\s]*([\d]+)', t)
            if m:
                out['огрн'] = m.group(1)
        elif t.strip().startswith('Зарегистрировано:'):
            out['регистрация'] = t.split('Зарегистрировано:', 1)[1].strip(' ;')
    for i, par in enumerate(paras):
        txt = par.text.strip()
        if re.match(r'(ОБЩЕСТВО|АКЦИОНЕРНОЕ|ИНДИВИДУАЛЬНЫЙ|ПУБЛИЧНОЕ)', txt):
            out['наименование_1'] = txt
            if i + 1 < len(paras) and paras[i + 1].text.strip():
                out['наименование_2'] = paras[i + 1].text.strip()
            break
    return out


# ──────────────────────────────────────────────────────── книга раздела ──
DEFAULT_SETTINGS = [
    ('шаблон_сп', ''),
    ('шаблон_ил', ''),
    ('шаблон_сопровод', ''),
    ('взыскатель', ''),
    ('наименование_1', ''),
    ('наименование_2', ''),
    ('юридический адрес', ''),
    ('почтовый адрес', ''),
    ('телефон', ''),
    ('факс', ''),
    ('email', ''),
    ('банк', ''),
    ('р_с', ''),
    ('к_с', ''),
    ('БИК', ''),
    ('ИНН', ''),
    ('КПП', ''),
    ('ОГРН', ''),
    ('регистрация', ''),
    ('получатель', ''),
    ('адрес_получателя', ''),
    ('телефон_получателя', ''),
    ('email_получателя', ''),
    ('дата_заявления', ''),
    ('номер_заявления', ''),
]

DOC_HEADERS = BASE_DOC_HEADERS + EXTRA_DOC_HEADERS


def sheet_settings(ws):
    """Настройки из листа «Настройки» → словарь (ключи в нижнем регистре)."""
    out = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or row[0] is None:
            continue
        key = str(row[0]).strip().lower().replace(' ', '_')
        val = row[1] if len(row) > 1 else ''
        out[key] = '' if val is None else val
    return out


def ensure_doc_headers(ws):
    """Добавить в лист «Заявления» новые столбцы, если их ещё нет."""
    headers = {str(cell.value).strip(): cell.column
               for cell in ws[1] if cell.value is not None}
    for i, name in enumerate(DOC_HEADERS, 1):
        if name not in headers:
            ws.cell(row=1, column=i, value=name)
            headers[name] = i
    return headers


def sheet_docs(ws):
    """Строки листа «Заявления» → список словарей.

    Столбцы читаются по заголовкам, поэтому старые книги с 11 столбцами
    и новые — с реквизитами взыскателя и ФССП — читаются одинаково.
    """
    headers = [str(c.value or '').strip() for c in ws[1]]
    index = {h: i for i, h in enumerate(headers) if h}
    out = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or all(v is None or str(v).strip() == '' for v in row):
            continue
        vals = list(row)
        rec = {}
        for header, key in zip(BASE_DOC_HEADERS, BASE_DOC_KEYS):
            i = index.get(header)
            rec[key] = vals[i] if i is not None and i < len(vals) else None
        for header, key in zip(EXTRA_DOC_HEADERS, EXTRA_DOC_KEYS):
            i = index.get(header)
            rec[key] = vals[i] if i is not None and i < len(vals) else None
        out.append(rec)
    return out


def read_book(path):
    """Читает книгу раздела: (настройки, заявления)."""
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True)
    settings = (sheet_settings(wb['Настройки'])
                if 'Настройки' in wb.sheetnames else {})
    docs = sheet_docs(wb['Заявления']) if 'Заявления' in wb.sheetnames else []
    return settings, docs


def ensure_settings(ws):
    """Добавить в лист «Настройки» недостающие строки параметров."""
    rows = {}
    for r in range(2, ws.max_row + 1):
        key = str(ws.cell(row=r, column=1).value or '').strip().lower()
        if key:
            rows[key] = r
    for key, val in DEFAULT_SETTINGS:
        low = key.strip().lower()
        if low not in rows:
            r = ws.max_row + 1
            ws.cell(row=r, column=1, value=key)
            ws.cell(row=r, column=2, value=val)
            rows[low] = r
    return rows


# ──────────────────────────────────────── сборка заявлений (Word) ──
def doc_kind(doc):
    """Вид заявления по шаблону: «сп» (судебный приказ) или «ил» (лист)."""
    text = '\n'.join(p.text for p in doc.paragraphs).lower()
    if 'исполнительном листе' in text or 'исполнительного листа' in text:
        return 'ил'
    if 'судебному приказу' in text or 'судебного приказа' in text:
        return 'сп'
    return 'сп'


def _values_for_row(d, settings):
    """Значения, которые подставляются в шаблон по строке таблицы."""
    values = {}
    for key, field in (('фио', 'фио'), ('адрес', 'адрес'),
                       ('суд', 'суд'), ('номер_документа', 'номер')):
        val = str(d.get(field) or '').strip()
        if val:
            values[key] = val
    amount = d.get('сумма')
    if amount not in ('', None):
        values['сумма'] = money_words(amount)
    duty = d.get('госпошлина')
    if duty not in ('', None):
        values['госпошлина'] = money_words(duty)
    doc_date = d.get('дата')
    if doc_date not in ('', None):
        values['дата_документа'] = date_plain(doc_date)
    # номер документа — вместе с датой («2-1526/2026 от 19.05.2026»)
    if values.get('номер_документа'):
        full = values['номер_документа']
        if values.get('дата_документа') and ' от ' not in full:
            full = '%s от %s' % (full, values['дата_документа'])
        values['номер_документа'] = full
        values['номер_приложения'] = full
    claim_date = str(settings.get('дата_заявления') or '').strip()
    if claim_date:
        values['дата_заявления'] = 'От %s г' % date_plain(claim_date)
    claim_no = str(settings.get('номер_заявления') or '').strip()
    if claim_no:
        values['номер_заявления'] = '№ %s' % claim_no
    for key in EXTRA_DOC_KEYS:
        val = d.get(key)
        if val not in ('', None):
            values[key] = val
    return values


# ──────────────────────────────────────── шапка заявления ──
def _first_nonempty(*values):
    for value in values:
        if value is not None and str(value).strip():
            return str(value).strip()
    return ''


def _set_par_text(par, new_text):
    """Заменить текст абзаца, сохранив оформление исходных run'ов."""
    old = par.text
    if old == new_text:
        return
    if not old:
        par.add_run(new_text)
    else:
        replace_span(par, 0, len(old), new_text)


# ─────────────────────────────── адресат в бланке (надпись) ──
def _xml_par_text(p_el):
    """Текст абзаца на уровне XML — только свои run'ы, без вложенных."""
    out = []
    for r in p_el.findall(qn('w:r')):
        for t in r.findall(qn('w:t')):
            out.append(t.text or '')
    return ''.join(out)


def _xml_set_lines(p_el, lines):
    """Записать строки в абзац (XML-уровень), сохранив оформление run'ов."""
    ts = []
    for r in p_el.findall(qn('w:r')):
        for t in r.findall(qn('w:t')):
            ts.append(t)
    if not ts:
        return False
    for i, t in enumerate(ts):
        t.text = lines[i] if i < len(lines) else ''
    if len(lines) > len(ts):
        ts[-1].text = (ts[-1].text or '') + ''.join(lines[len(ts):])
    return True


def _xml_par_container(p_el):
    """Контейнер надписи (w:txbxContent), в котором лежит абзац."""
    a = p_el.getparent()
    while a is not None:
        if a.tag == qn('w:txbxContent'):
            return a
        a = a.getparent()
    return None


def _is_separator(text):
    s = (text or '').strip()
    return bool(s) and set(s) <= set('-_= ')


def _adj_genitive(word):
    """Мужской род, именительный → родительный: «Тосненский» → «Тосненского»."""
    low = word.lower()
    if low.endswith(('ый', 'ой')):
        return word[:-2] + 'ого'
    if low.endswith('ий'):
        prev = word[-3:-2].lower() if len(word) > 2 else ''
        if prev in 'аеёийьжчшщ':
            return word[:-2] + 'его'
        return word[:-2] + 'ого'
    return word


def _recipient_genitive(name):
    """Название отдела ФССП в родительном падеже.

    «Тосненский районный отдел судебных приставов УФССП России по …» →
    «Тосненского районного отдела судебных приставов».
    """
    text = str(name or '').strip()
    text = re.sub(r'^[вВ]\s+', '', text)
    text = re.split(r'\s+УФССП\b', text)[0].strip()
    m = re.search(r'\bотдел\w*\b', text, re.IGNORECASE)
    if not m:
        return text
    head = text[:m.start()].strip()
    tail = text[m.start():].strip()
    words = [_adj_genitive(w) for w in head.split()] if head else []
    tail_words = tail.split()
    if tail_words:
        tail_words[0] = re.sub(r'отдел\w*', 'отдела', tail_words[0],
                               flags=re.IGNORECASE)
    return ' '.join(words + tail_words).strip()


def _split_recipient_name(name):
    """Разделить название отдела на две строки бланка.

    «Тосненского районного отдела судебных приставов» →
    («Тосненского районного», «отдела судебных приставов»).
    """
    m = re.search(r'\s(отдел\w*)\s', name)
    if m:
        return name[:m.start()].strip(), name[m.start() + 1:].strip()
    return name.strip(), ''


def _split_address(address):
    """Разделить адрес на две строки бланка: город с улицей — сверху."""
    parts = [p.strip() for p in str(address or '').split(',') if p.strip()]
    if not parts:
        return []
    idx = next((i for i, p in enumerate(parts)
                if p.lower().startswith(('г.', 'г '))), None)
    if idx is None:
        mid = (len(parts) + 1) // 2
        return [', '.join(parts[:mid]), ', '.join(parts[mid:])]
    return [', '.join(parts[idx:]), ', '.join(parts[:idx])]


def apply_recipient_block(pars, recipient, recipient_addr=''):
    """Обновить адресата в бланке — в надписи с отделом ФССП.

    Бланк — плавающая надпись справа: «Руководителю <отдел>», разделитель
    и адрес. Заголовок письма («Российская Федерация» и строки бланка
    отправителя) не трогаем.
    """
    if not recipient:
        return False
    name_lines = _split_recipient_name(_recipient_genitive(recipient))
    addr_lines = _split_address(recipient_addr)
    changed = False
    for par in pars or []:
        el = getattr(par, '_p', None)
        if el is None:
            continue
        for p_el in el.iter(qn('w:p')):
            text = _xml_par_text(p_el).strip()
            if not text.lower().startswith('руководителю'):
                continue
            _xml_set_lines(p_el, ['Руководителю ' + name_lines[0],
                                  name_lines[1]])
            changed = True
            box = _xml_par_container(p_el)
            if box is None:
                continue
            box_pars = list(box.iter(qn('w:p')))
            try:
                pos = box_pars.index(p_el)
            except ValueError:
                continue
            # адрес — строки после разделителя «------»
            sep = None
            for k in range(pos + 1, len(box_pars)):
                if _is_separator(_xml_par_text(box_pars[k])):
                    sep = k
                    break
            if sep is None:
                continue
            addr_pars = box_pars[sep + 1:]
            for i, ap in enumerate(addr_pars):
                if addr_lines and i < len(addr_lines):
                    _xml_set_lines(ap, [addr_lines[i]])
                else:
                    _xml_set_lines(ap, [''])
    return changed


def _replace_all_in_pars(pars, old, new):
    if not old or not new or old == new:
        return
    for par in pars:
        for _ in range(30):
            pos = par.text.find(old)
            if pos == -1:
                break
            replace_span(par, pos, pos + len(old), new)


def _clear_continuation(pars, index):
    """Очистить строку-продолжение реквизита, если она есть."""
    if index + 1 >= len(pars):
        return
    nxt = pars[index + 1]
    text = nxt.text.strip()
    if not text:
        return
    if re.match(r'^(?:Адрес|Тел\.|факс|Электронный|Р/с|К/с|БИК|КПП|'
                r'АО\s|ПАО\s|ОАО\s|ЗАО\s|От\s|На\s+№|ЗАЯВЛЕНИЕ)', text):
        return
    _set_par_text(nxt, '')


def org_name_parts(short):
    """Короткое наименование → (полная форма, имя в кавычках, короткое)."""
    short = _norm_text(short).strip()
    if not short:
        return '', '', ''
    forms = {
        'ООО': 'ОБЩЕСТВО С ОГРАНИЧЕННОЙ ОТВЕТСТВЕННОСТЬЮ',
        'АО': 'АКЦИОНЕРНОЕ ОБЩЕСТВО',
        'ПАО': 'ПУБЛИЧНОЕ АКЦИОНЕРНОЕ ОБЩЕСТВО',
        'ЗАО': 'ЗАКРЫТОЕ АКЦИОНЕРНОЕ ОБЩЕСТВО',
        'ОАО': 'ОТКРЫТОЕ АКЦИОНЕРНОЕ ОБЩЕСТВО',
        'МУП': 'МУНИЦИПАЛЬНОЕ УНИТАРНОЕ ПРЕДПРИЯТИЕ',
        'ГУП': 'ГОСУДАРСТВЕННОЕ УНИТАРНОЕ ПРЕДПРИЯТИЕ',
        'ГКУ': 'ГОСУДАРСТВЕННОЕ КАЗЕННОЕ УЧРЕЖДЕНИЕ',
        'АНО': 'АВТОНОМНАЯ НЕКОММЕРЧЕСКАЯ ОРГАНИЗАЦИЯ',
        'НКО': 'НЕКОММЕРЧЕСКАЯ ОРГАНИЗАЦИЯ',
        'ИП': 'ИНДИВИДУАЛЬНЫЙ ПРЕДПРИНИМАТЕЛЬ',
    }
    m = re.match(r'^(ООО|ПАО|ОАО|ЗАО|АО|МУП|ГУП|ГКУ|АНО|НКО|ИП)\b\s*(.*)$',
                 short, re.IGNORECASE)
    form = ''
    rest = short
    if m:
        form = m.group(1).upper()
        rest = m.group(2).strip()
    else:
        low = short.lower()
        for key, title in (
            ('ООО', 'общество с ограниченной ответственностью'),
            ('ПАО', 'публичное акционерное общество'),
            ('ОАО', 'открытое акционерное общество'),
            ('ЗАО', 'закрытое акционерное общество'),
            ('АО', 'акционерное общество'),
            ('МУП', 'муниципальное унитарное предприятие'),
            ('ГУП', 'государственное унитарное предприятие'),
            ('ГКУ', 'государственное казенное учреждение'),
            ('ИП', 'индивидуальный предприниматель'),
        ):
            if low.startswith(title):
                form = key
                rest = short[len(title):].strip()
                break
    if form:
        if form == 'ИП':
            return forms[form], rest.upper(), 'ИП %s' % rest
        if rest and not rest.startswith(('«', '"')):
            rest = '«%s»' % rest.strip('»"')
        return forms[form], rest.upper(), '%s %s' % (form, rest)
    return '', short.upper(), short


def apply_iss_header(pars, row, settings, template_requisites=None):
    """Заполнить шапку заявления: адресат ФССП и реквизиты взыскателя.

    Адресат пишется в бланк — надпись с отделом ФССП; первые строки
    письма («Российская Федерация», бланк отправителя) не меняются.
    Значения листа «Настройки» имеют приоритет (это ручная правка юриста);
    если они пустые — берутся данные, распознанные из судебного приказа.
    """
    d = {str(k).strip().lower(): v for k, v in (row or {}).items()}
    s = {str(k).strip().lower(): v for k, v in (settings or {}).items()}
    tpl = {str(k).strip().lower(): v for k, v in (template_requisites or {}).items()}

    # ── адресат: отдел ФССП ──
    recipient = _first_nonempty(s.get('получатель'), d.get('получатель'))
    recipient_addr = _first_nonempty(s.get('адрес_получателя'),
                                     d.get('адрес_получателя'))
    if not recipient:
        found = detect_fssp(d.get('суд', ''), d.get('адрес', ''))
        recipient = found.get('получатель', '')
        recipient_addr = recipient_addr or found.get('адрес_получателя', '')
    # Адресат — в бланке (надпись с отделом ФССП). Строки письма
    # («Российская Федерация», бланк отправителя) не трогаем.
    apply_recipient_block(pars, recipient, recipient_addr)

    # ── взыскатель ──
    short = _first_nonempty(s.get('взыскатель'), d.get('взыскатель'),
                            tpl.get('взыскатель'))
    form, name_line, short_clean = org_name_parts(short)
    template_short = _first_nonempty(tpl.get('взыскатель'))
    norm_short = re.sub(r'[\s«»"]+', '', short_clean.lower())
    norm_tpl = re.sub(r'[\s«»"]+', '', template_short.lower())
    # Если взыскатель другой, не оставляем в документе чужие реквизиты
    # из шаблона (банк, телефоны, регистрацию).
    same_claimant = not norm_short or not norm_tpl or norm_short == norm_tpl
    n1 = _first_nonempty(s.get('наименование_1'), form)
    n2 = _first_nonempty(s.get('наименование_2'), name_line)
    if n1 or n2:
        for i, par in enumerate(pars[:25]):
            text = par.text.strip()
            if re.match(r'^(?:ОБЩЕСТВО|АКЦИОНЕРНОЕ|ПУБЛИЧНОЕ|ИНДИВИДУАЛЬНЫЙ|'
                        r'МУНИЦИПАЛЬНОЕ|ГОСУДАРСТВЕННОЕ|АВТОНОМНАЯ)', text):
                if n1:
                    _set_par_text(par, n1)
                if n2 and i + 1 < len(pars):
                    _set_par_text(pars[i + 1], n2)
                break

    legal = _first_nonempty(s.get('юридический_адрес'),
                            d.get('адрес_взыскателя'))
    postal = _first_nonempty(s.get('почтовый_адрес'),
                             d.get('почтовый_адрес_взыскателя'))
    phone = _first_nonempty(s.get('телефон'))
    fax = _first_nonempty(s.get('факс'))
    email = _first_nonempty(s.get('email'))
    for i, par in enumerate(pars):
        text = par.text
        if 'Адрес юридический:' in text:
            if legal:
                _set_par_text(par, 'Адрес юридический: ' + legal)
                _clear_continuation(pars, i)
            elif not same_claimant:
                _set_par_text(par, 'Адрес юридический:')
                _clear_continuation(pars, i)
        elif 'Адрес почтовый:' in text:
            if postal:
                _set_par_text(par, 'Адрес почтовый: ' + postal)
                _clear_continuation(pars, i)
            elif not same_claimant:
                _set_par_text(par, 'Адрес почтовый:')
                _clear_continuation(pars, i)
        elif text.strip().startswith('Тел.'):
            if phone:
                _set_par_text(par, 'Тел. ' + phone)
            elif not same_claimant:
                _set_par_text(par, 'Тел.')
        elif text.strip().startswith('факс'):
            if fax:
                _set_par_text(par, 'факс ' + fax)
            elif not same_claimant:
                _set_par_text(par, 'факс')
        elif 'Электронный адрес' in text:
            if email:
                _set_par_text(par, 'Электронный адрес: ' + email)
            elif not same_claimant:
                _set_par_text(par, 'Электронный адрес:')

    inn = _first_nonempty(s.get('инн'), d.get('инн_взыскателя'))
    kpp = _first_nonempty(s.get('кпп'), d.get('кпп_взыскателя'))
    ogrn = _first_nonempty(s.get('огрн'), d.get('огрн_взыскателя'))
    registration = _first_nonempty(s.get('регистрация'),
                                   d.get('регистрация_взыскателя'))
    bank = _first_nonempty(s.get('банк'), d.get('банк_взыскателя'))
    bik = _first_nonempty(s.get('бик'), d.get('бик_взыскателя'))
    rs = _first_nonempty(s.get('р_с'), d.get('рс_взыскателя'))
    ks = _first_nonempty(s.get('к_с'), d.get('кс_взыскателя'))

    for i, par in enumerate(pars):
        text = par.text
        stripped = text.strip()
        if i < 20 and re.match(r'^(?:АО|ПАО|ОАО|ЗАО)\s', stripped):
            if bank:
                _set_par_text(par, bank)
                _clear_continuation(pars, i)
            elif not same_claimant:
                _set_par_text(par, '')
                _clear_continuation(pars, i)
        elif re.match(r'^Р/с\s', stripped):
            if rs:
                _set_par_text(par, 'Р/с ' + rs)
            elif not same_claimant:
                _set_par_text(par, '')
        elif re.match(r'^К/с\s', stripped):
            if ks:
                _set_par_text(par, 'К/с ' + ks)
            elif not same_claimant:
                _set_par_text(par, '')
        elif stripped.startswith('БИК') and i < 20:
            old_bik = re.search(r'БИК\s*[:№]?\s*(\d+)', stripped)
            new_bik = bik or (old_bik.group(1) if old_bik else '')
            if new_bik or inn:
                new_text = 'БИК ' + new_bik
                if inn:
                    new_text += ' ИНН ' + inn
                _set_par_text(par, new_text)
            elif not same_claimant:
                _set_par_text(par, '')
        elif stripped.startswith('КПП') and i < 20:
            if kpp:
                _set_par_text(par, 'КПП ' + kpp)
            elif not same_claimant:
                _set_par_text(par, '')

    for par in pars:
        text = par.text
        if text.startswith('Взыскатель:'):
            parts = ['Взыскатель: ' + (short_clean or short)]
            if ogrn:
                parts.append('ОГРН: ' + ogrn)
            if inn:
                parts.append('ИНН: ' + inn)
            if kpp:
                parts.append('КПП: ' + kpp)
            _set_par_text(par, ', '.join(parts) + ',')
        elif text.startswith('Зарегистрировано:'):
            if registration:
                if re.fullmatch(r'\d{1,2}\.\d{1,2}\.\d{4}', registration):
                    _set_par_text(par, re.sub(
                        r'\d{1,2}\.\d{1,2}\.\d{4}', registration, text))
                else:
                    _set_par_text(par, 'Зарегистрировано: ' +
                                  registration.rstrip(' ;') + ';')
            elif not same_claimant:
                _set_par_text(par, 'Зарегистрировано:')
        elif text.startswith('Юридический адрес:'):
            if legal:
                _set_par_text(par, 'Юридический адрес: ' + legal + ';')
            elif not same_claimant:
                _set_par_text(par, 'Юридический адрес:')
        elif text.startswith('Банк:'):
            if bank:
                _set_par_text(par, 'Банк: ' + bank + ';')
            elif not same_claimant:
                _set_par_text(par, '')
        elif text.startswith('Р/сч:'):
            if rs:
                _set_par_text(par, 'Р/сч: ' + rs + ';')
            elif not same_claimant:
                _set_par_text(par, '')
        elif text.startswith('К/сч:'):
            if ks:
                _set_par_text(par, 'К/сч: ' + ks + ';')
            elif not same_claimant:
                _set_par_text(par, '')
        elif text.startswith('БИК:'):
            if bik:
                _set_par_text(par, 'БИК: ' + bik + ';')
            elif not same_claimant:
                _set_par_text(par, '')

    old_short = _first_nonempty(tpl.get('взыскатель'))
    if old_short and short_clean and old_short != short_clean:
        _replace_all_in_pars(pars, old_short, short_clean)


def build_document(items, settings, out_path):
    """Собрать заявления: по одному на документ, каждое с новой страницы.

    items — список пар (шаблон, строка таблицы). Шаблон указывает вид
    заявления: судебный приказ или исполнительный лист.

    Возвращает (слоты по шаблонам, предупреждения).
    """
    from copy import deepcopy

    if not items:
        raise RuntimeError('нет строк для сборки')

    first_path = items[0][0]
    doc = docx.Document(str(first_path))
    body = doc.element.body
    sect = None
    for child in list(body):
        if child.tag.endswith('}sectPr'):
            sect = child
        body.remove(child)

    settings = {str(k).strip().lower(): v for k, v in (settings or {}).items()}
    notes = []
    all_slots = {}
    first = True

    for n, (template_path, d) in enumerate(items, 1):
        src = docx.Document(str(template_path))
        slots = analyze(src)
        template_requisites = extract_requisites(src)
        all_slots.setdefault(str(template_path), slots)
        template_block = [c for c in src.element.body
                          if not c.tag.endswith('}sectPr')]

        before = len(doc.paragraphs)
        for el in template_block:
            body.append(deepcopy(el))
        paras = doc.paragraphs[before:]
        for par in paras:
            unlink_fields(par)
        apply_iss_header(paras, d, settings, template_requisites)

        values = _values_for_row(d, settings)
        if not str(d.get('фио') or '').strip():
            notes.append('строка %d: нет ФИО — проверьте' % n)

        by_para = {}
        for key, (pi, s, e) in slots.items():
            if key not in values:
                continue
            by_para.setdefault(pi, []).append((s, e, values[key]))
        # ФИО в конце абзаца — запятая из следующего абзаца переносим к нему
        for key, (pi, s, e) in slots.items():
            if key == 'фио':
                move_leading_comma(paras, pi)
                break
        for pi in sorted(by_para, reverse=True):
            if pi >= len(paras):
                continue
            for s, e, val in sorted(by_para[pi], reverse=True):
                apply_value(paras[pi], s, e, val)

        if not first and before > 0:
            # Явный разрыв страницы в конце предыдущего заявления.
            # Так Word и LibreOffice гарантированно начинают следующий
            # документ с новой страницы.
            prev = doc.paragraphs[before - 1]
            prev.add_run().add_break(WD_BREAK.PAGE)
        first = False

    if sect is not None:
        body.append(sect)
    doc.save(str(out_path))
    return all_slots, notes


# ──────────────────────────────────────── сопровод приставу (таблица) ──
def build_accompanying(template_path, docs, out_path, settings=None):
    """Заполнить таблицу в шаблоне сопровода: одна строка на документ.

    docs — список словарей со строками таблицы раздела.
    settings — настройки листа «Настройки» (реквизиты взыскателя/ФССП).
    Возвращает число заполненных строк.
    """
    doc = docx.Document(str(template_path))
    if docs:
        apply_iss_header(doc.paragraphs, docs[0], settings or {},
                         extract_requisites(doc))
    if not doc.tables:
        return 0
    table = doc.tables[0]
    rows = table.rows
    if len(rows) < 2:
        return 0

    def fill(row, d):
        cells = row.cells
        values = [
            str(d.get('№') or ''),
            str(d.get('фио') or ''),
            str(d.get('адрес') or ''),
            str(d.get('номер') or ''),
            str(d.get('суд') or ''),
            money_words(d.get('сумма')) if d.get('сумма') not in ('', None) else '',
            money_words(d.get('госпошлина')) if d.get('госпошлина') not in ('', None) else '',
        ]
        for i, cell in enumerate(cells):
            if i < len(values):
                _set_cell(cell, values[i])

    # образец строки — строка с данными (в шаблоне юриста их много)
    sample = None
    for row in rows[1:]:
        if any(c.text.strip() for c in row.cells):
            sample = row
            break
    if sample is None:
        sample = rows[1]
    sample_tr = sample._tr

    # лишние строки убираем — оставляем заголовок и одну образцовую
    while len(table.rows) > 2:
        table._tbl.remove(table.rows[-1]._tr)

    for n, d in enumerate(docs, 1):
        if n == 1:
            fill(rows[1], d)
            continue
        table._tbl.append(deepcopy(sample_tr))
        fill(table.rows[-1], d)
    doc.save(str(out_path))
    return len(docs)


def _set_cell(cell, text):
    """Записать текст в ячейку, сохранив оформление первого run'а."""
    if not text:
        return
    par = cell.paragraphs[0] if cell.paragraphs else None
    if par is None:
        return
    runs = list(par.runs)
    if not runs:
        par.add_run(text)
        return
    runs[0].text = text
    for r in runs[1:]:
        r.text = ''
