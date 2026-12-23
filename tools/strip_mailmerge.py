#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Убрать из шаблона DOCX привязку к внешней таблице слияния.

Word хранит в шаблоне приветной слияния адрес источника данных —
например «C:\\Users\\…\\Desktop\\…\\реестр.xlsx». В публикуемой копии
такого шаблона быть не должно: это служебный путь с именем сотрудника
и название внутреннего файла. Сами поля MERGEFIELD в тексте документа
при этом сохраняются — «Сова» подставляет в них значения сама.

Запуск:
    python3 tools/strip_mailmerge.py ФАЙЛ.docx [ФАЙЛ.docx ...]
    python3 tools/strip_mailmerge.py --all ПАПКА

Код возврата: 0 — чисто (менять было нечего), 1 — ошибка.
"""
import re
import shutil
import sys
import zipfile
from pathlib import Path

MAILMERGE_RE = re.compile(r'<w:mailMerge>.*?</w:mailMerge>', re.S)
EXTERNAL_REL_RE = re.compile(
    r'<Relationship [^>]*Type="[^"]*/mailMergeSource"[^>]*/>', re.S)
RECIPIENT_REL_RE = re.compile(
    r'<Relationship [^>]*Type="[^"]*/recipientData"[^>]*/>', re.S)
CONTENT_TYPE_RE = re.compile(
    r'<Override PartName="/word/recipientData\.xml"[^>]*/>', re.S)


def strip(path):
    """Убрать привязку слияния. Возвращает (убрано_связей, удалено_частей)."""
    path = Path(path)
    tmp = path.with_suffix(path.suffix + '.tmp')
    with zipfile.ZipFile(path) as archive:
        items = [(info, archive.read(info.filename))
                 for info in archive.infolist()]

    removed_parts = 0
    removed_rels = 0
    new_items = []
    for info, data in items:
        name = info.filename
        if name == 'word/settings.xml':
            text = data.decode('utf-8')
            text, count = MAILMERGE_RE.subn('', text)
            removed_rels += count
            data = text.encode('utf-8')
        elif name == 'word/_rels/settings.xml.rels':
            text = data.decode('utf-8')
            text, count = EXTERNAL_REL_RE.subn('', text)
            removed_rels += count
            text, count = RECIPIENT_REL_RE.subn('', text)
            removed_rels += count
            data = text.encode('utf-8')
        elif name == '[Content_Types].xml':
            text = data.decode('utf-8')
            text, count = CONTENT_TYPE_RE.subn('', text)
            removed_parts += count
            data = text.encode('utf-8')
        elif name == 'word/recipientData.xml':
            removed_parts += 1
            continue
        new_items.append((info, data))

    with zipfile.ZipFile(tmp, 'w') as archive:
        for info, data in new_items:
            entry = zipfile.ZipInfo(info.filename, date_time=info.date_time)
            entry.compress_type = info.compress_type
            entry.external_attr = info.external_attr
            archive.writestr(entry, data)
    shutil.move(str(tmp), str(path))
    return removed_rels, removed_parts


def main(argv):
    args = argv[1:]
    if not args:
        print(__doc__)
        return 1
    if args[0] == '--all':
        root = Path(args[1])
        files = sorted(p for p in root.rglob('*.docx') if p.is_file())
    else:
        files = [Path(a) for a in args]
    for path in files:
        if not path.is_file():
            print('Нет файла: %s' % path)
            return 1
        try:
            rels, parts = strip(path)
        except (zipfile.BadZipFile, OSError) as ex:
            print('Ошибка %s: %s' % (path.name, ex))
            return 1
        print('%-56s связей снято: %d, частей удалено: %d'
              % (path.name[:56], rels, parts))
    return 0


if __name__ == '__main__':
    sys.exit(main(sys.argv))
