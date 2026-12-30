"""Тесты расчёта госпошлины (пп. 1–2 п. 1 ст. 333.19 НК РФ) и её автоподстановки."""
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'app'))

import generate
import gosposhlina
import import_housing


class GosposhlinaFormulaTests(unittest.TestCase):
    def test_claim_scale_points(self):
        cases = {
            10000: 4000,
            100000: 4000,
            200000: 7000,
            300000: 10000,
            400000: 12500,
            500000: 15000,
            750000: 20000,
            1000000: 25000,
            2000000: 35000,
            3000000: 45000,
            5000000: 59000,
            8000000: 80000,
            24000000: 136000,
            50000000: 214000,
            100000000: 314000,
            300000000: 614000,
            1000000000: 900000,  # предел 900 000 ₽
        }
        for price, expected in cases.items():
            with self.subTest(price=price):
                self.assertEqual(gosposhlina.claim_fee(price), expected)

    def test_rounding_full_rubles(self):
        # 4000 + 3 % от 5 373,85 = 4161,2155 → 4161
        self.assertEqual(gosposhlina.claim_fee(105373.85), 4161)
        # 4000,5001 → 4001 (50 копеек и более — до рубля, п. 6 ст. 52 НК РФ)
        self.assertEqual(gosposhlina.claim_fee(100016.67), 4001)

    def test_court_order_half_of_claim(self):
        self.assertEqual(gosposhlina.court_order_fee(10000), 2000)
        # 4161,2155 / 2 = 2080,60775 → 2081 (официальный калькулятор суда
        # умножает точную сумму на 0,5 и затем округляет)
        self.assertEqual(gosposhlina.court_order_fee(105373.85), 2081)
        self.assertEqual(gosposhlina.court_order_fee(100016.67), 2000)
        self.assertEqual(gosposhlina.fee_for(167456.94, 'СП'), 3012)
        self.assertEqual(gosposhlina.fee_for(167456.94, 'ИСК'), 6024)


class GosposhlinaIntegrationTests(unittest.TestCase):
    def _demo(self):
        return generate.load_workbook_data(ROOT / 'app' / 'demo-housing.xlsx')

    def test_blank_fee_is_calculated(self):
        cfg, claims, debtors, f9 = self._demo()
        for c in claims:
            c['Госпошлина, руб.'] = ''
        errors, warnings = [], []
        docs, bad = generate.normalize_claims(claims, debtors, errors, warnings, f9,
                                              auto_court=False)
        self.assertEqual(bad, {})
        self.assertEqual([d['poshlina'] for d in docs], [2000, 2081, 6024])
        self.assertEqual(len([w for w in warnings if 'рассчитана автоматически' in w]), 3)

    def test_provided_fee_is_kept(self):
        cfg, claims, debtors, f9 = self._demo()
        errors, warnings = [], []
        docs, bad = generate.normalize_claims(claims, debtors, errors, warnings, f9,
                                              auto_court=False)
        self.assertEqual(bad, {})
        self.assertEqual([d['poshlina'] for d in docs], [2000.0, 2002.6, 5738.71])
        self.assertFalse([w for w in warnings if 'рассчитана автоматически' in w])

    def test_unreadable_fee_is_error_not_silent_replacement(self):
        cfg, claims, debtors, f9 = self._demo()
        claims[0]['Госпошлина, руб.'] = 'две тысячи'
        errors, warnings = [], []
        docs, bad = generate.normalize_claims(claims, debtors, errors, warnings, f9,
                                              auto_court=False)
        # ошибки хранятся по номеру строки листа: только первое заявление (№ 1)
        row0 = claims[0]['_row']
        self.assertEqual(set(bad), {row0})
        self.assertEqual(bad[row0]['num'], '1')

    def test_import_fallback_and_provided_value(self):
        self.assertEqual(import_housing.gost_sum(7587.25, None, 'СП'), (2000, True))
        self.assertEqual(import_housing.gost_sum(167456.94, None, 'ИСК'), (6024, True))
        self.assertEqual(import_housing.gost_sum(7587.25, 123.45, 'СП'), (123.45, False))
        for head in ('Общая ГП', 'Госпошлина', 'Госпошлина, руб.', 'ГП'):
            self.assertEqual(import_housing._port_header_key(head), 'Общая ГП')


if __name__ == '__main__':
    unittest.main()
