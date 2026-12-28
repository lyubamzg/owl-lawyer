#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Государственная пошлина в суды общей юрисдикции: расчёт по НК РФ.

Источник формул — статья 333.19 Налогового кодекса РФ (часть вторая) в
действующей редакции: официальный текст опубликован на сайтах судов общей
юрисдикции, например:
https://rybinskygor.jrs.sudrf.ru/modules.php?id=21&name=information
(на 28.12.2026 — ред. от 04.08.2026, изменено 09.11.2026).

  пп. 1 п. 1 ст. 333.19 — иск имущественного характера, подлежащий оценке
                          (шкала от 4 000 ₽ до 900 000 ₽);
  пп. 2 п. 1 ст. 333.19 — заявление о вынесении судебного приказа — 50 %
                          пошлины по такому иску.

Сумма округляется до полного рубля по п. 6 ст. 52 НК РФ: менее 50 копеек
отбрасывается, 50 копеек и более округляется до полного рубля.
"""
from decimal import Decimal, ROUND_HALF_UP

# шкала пп. 1 п. 1 ст. 333.19 НК РФ:
# (верхняя граница цены иска, нижняя граница, базовая пошлина, ставка сверх нижней границы)
_CLAIM_SCALE = (
    (Decimal('300000'), Decimal('100000'), Decimal('4000'), Decimal('0.03')),
    (Decimal('500000'), Decimal('300000'), Decimal('10000'), Decimal('0.025')),
    (Decimal('1000000'), Decimal('500000'), Decimal('15000'), Decimal('0.02')),
    (Decimal('3000000'), Decimal('1000000'), Decimal('25000'), Decimal('0.01')),
    (Decimal('8000000'), Decimal('3000000'), Decimal('45000'), Decimal('0.007')),
    (Decimal('24000000'), Decimal('8000000'), Decimal('80000'), Decimal('0.0035')),
    (Decimal('50000000'), Decimal('24000000'), Decimal('136000'), Decimal('0.003')),
    (Decimal('100000000'), Decimal('50000000'), Decimal('214000'), Decimal('0.002')),
    (None, Decimal('100000000'), Decimal('314000'), Decimal('0.0015')),
)
CLAIM_MIN = Decimal('4000')
CLAIM_MAX = Decimal('900000')


def _money(value):
    """Цена иска → Decimal (None/пусто → 0)."""
    if value is None or str(value).strip() == '':
        return Decimal('0')
    try:
        return Decimal(str(value).replace(' ', '').replace('\xa0', '').replace(',', '.'))
    except Exception:  # noqa: BLE001
        return Decimal('0')


def _round_rub(amount):
    """Округление до полного рубля: полкопейки и более — вверх (п. 6 ст. 52 НК РФ)."""
    return int(amount.quantize(Decimal('1'), rounding=ROUND_HALF_UP))


def claim_fee_exact(price):
    """Пошлина по иску имущественного характера, подлежащему оценке (без округления)."""
    price = _money(price)
    if price <= 0:
        return Decimal('0')
    if price <= 100000:
        fee = CLAIM_MIN
    else:
        fee = CLAIM_MAX
        for limit, lower, base, rate in _CLAIM_SCALE:
            if limit is None or price <= limit:
                fee = base + (price - lower) * rate
                break
    return min(fee, CLAIM_MAX)


def claim_fee(price):
    """Госпошлина по исковому заявлению имущественного характера, подлежащему оценке.

    пп. 1 п. 1 ст. 333.19 НК РФ. Возвращает сумму в полных рублях.
    """
    return _round_rub(claim_fee_exact(price))


def court_order_fee(price):
    """Госпошлина по заявлению о вынесении судебного приказа.

    пп. 2 п. 1 ст. 333.19 НК РФ — 50 % пошлины по имущественному иску.
    Возвращает сумму в полных рублях.
    """
    return _round_rub(claim_fee_exact(price) / 2)


def fee_for(price, doc_type='ИСК'):
    """Пошлина по цене иска и типу документа: «СП» (приказ) или «ИСК»."""
    typ = str(doc_type or '').strip().upper()
    if typ in ('СП', 'ПРИКАЗ', 'СУДЕБНЫЙ ПРИКАЗ'):
        return court_order_fee(price)
    return claim_fee(price)


def formula_note(doc_type='ИСК'):
    """Краткая ссылка на норму — для отчёта сверки."""
    typ = str(doc_type or '').strip().upper()
    if typ in ('СП', 'ПРИКАЗ', 'СУДЕБНЫЙ ПРИКАЗ'):
        return '50 % пошлины по иску имущественного характера, пп. 2 п. 1 ст. 333.19 НК РФ'
    return 'шкала иска имущественного характера, пп. 1 п. 1 ст. 333.19 НК РФ'
