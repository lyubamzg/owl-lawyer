"""Regression tests for local postal-base integration in document generation."""
from pathlib import Path
import sys
from types import SimpleNamespace
import unittest
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'app'))
import generate


class PostalIntegrationTests(unittest.TestCase):
    def test_three_value_local_base_result_does_not_stop_generation(self):
        lookup = SimpleNamespace(
            lookup=lambda addr: {'notes': [], 'postal_code': '', 'courts': [],
                                 'service_down': True},
            has_index=lambda addr: False,
            add_index=lambda addr, idx: f'{addr}, {idx}',
        )
        postal = SimpleNamespace(from_base=lambda addr: ('190000', 'населённый пункт', True))
        docs = [{'num': '1', 'ls': '900000001', 'addr': 'Пример, Тестовая, 1',
                 'typ': 'СП', 'dolg': 100, 'peni': 0, 'sud': ['Примерный суд']}]
        with patch.object(generate, 'sudrf_lookup', lookup), \
             patch.object(generate, 'postal_index', postal), \
             patch.object(generate, 'postrf_index', None), \
             patch.object(generate, 'sudrf_base', None):
            kept, dropped = generate.apply_jurisdiction(
                docs, {'подсудность (авто)': 'нет', 'индекс в адресе': 'да'}, [])
        self.assertEqual(dropped, [])
        self.assertEqual(len(kept), 1)
        self.assertTrue(kept[0]['addr'].endswith('190000'))


if __name__ == '__main__':
    unittest.main()
