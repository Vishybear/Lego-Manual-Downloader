import unittest
from lego_manual_downloader import is_valid_set_number, load_product_codes

class TestSetNumberValidation(unittest.TestCase):

    # ── Valid inputs — should all pass ──────────────────────────────────────

    def test_standard_set_number(self):
        self.assertTrue(is_valid_set_number("75192"))

    def test_set_number_with_variant(self):
        self.assertTrue(is_valid_set_number("75192-1"))

    def test_four_digit_set(self):
        self.assertTrue(is_valid_set_number("1234"))

    # ── Invalid inputs — should all fail ────────────────────────────────────

    def test_rejects_name_instead_of_number(self):
        self.assertFalse(is_valid_set_number("DeathStar"))

    def test_rejects_empty_string(self):
        self.assertFalse(is_valid_set_number(""))

    def test_rejects_path_traversal(self):
        self.assertFalse(is_valid_set_number("../../etc/passwd"))

    def test_rejects_sql_injection(self):
        self.assertFalse(is_valid_set_number("75192; DROP TABLE sets"))

    def test_rejects_too_short(self):
        self.assertFalse(is_valid_set_number("123"))

    def test_rejects_too_long(self):
        self.assertFalse(is_valid_set_number("1234567"))

    def test_rejects_special_characters(self):
        self.assertFalse(is_valid_set_number("75192!"))

    def test_rejects_spaces(self):
        self.assertFalse(is_valid_set_number("75 192"))


if __name__ == "__main__":
    unittest.main()