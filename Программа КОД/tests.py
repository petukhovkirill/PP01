import unittest
import sys
import os

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from app import to_float, can, darken
from documents import num_to_words_rus

class TestContractSystem(unittest.TestCase):

    def test_to_float_valid_rubles(self):
        self.assertEqual(to_float("1234.56 ₽"), 1234.56)

    def test_to_float_invalid_string(self):
        self.assertEqual(to_float("abc"), 0.0)

    def test_to_float_zero(self):
        self.assertEqual(to_float(0), 0.0)

    def test_can_admin_access(self):
        user = {"role_key": "admin"}
        self.assertTrue(can(user, "nav_users"))

    def test_can_manager_restricted(self):
        user = {"role_key": "purchase_manager"}
        self.assertFalse(can(user, "nav_users"))

    def test_can_unknown_permission(self):
        user = {"role_key": "admin"}
        self.assertFalse(can(user, "nonexistent_permission"))

    def test_num_to_words_standard(self):
        result = num_to_words_rus(1250.00)
        expected = "одна тысяча двести пятьдесят рублей 00 копеек"
        self.assertEqual(result.strip(), expected)


if __name__ == "__main__":
    unittest.main(verbosity=2)