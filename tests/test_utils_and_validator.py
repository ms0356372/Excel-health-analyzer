import tempfile
import unittest
from pathlib import Path

from core.exceptions import AnalysisError
from core.utils import calculate_age, is_blank, normalize_text, safe_number, unique_output_path
from core.validator import validate_excel_input, validate_output_directory


class UtilityTests(unittest.TestCase):
    def test_normalize_cjk_compatibility_characters(self):
        pairs = (
            ("不", "不"), ("神經", "神經"), ("糖尿病", "糖尿病"), ("治療", "治療"),
            ("類風濕性關節炎", "類風濕性關節炎"), ("良性腫瘤", "良性腫瘤"),
            ("惡性腫瘤", "惡性腫瘤"), ("泌", "泌"), ("狀", "狀"), ("理", "理"),
        )
        for answer, keyword in pairs:
            with self.subTest(keyword=keyword):
                self.assertEqual(normalize_text(f" {answer}\t"), normalize_text(keyword))
        for left, right in (("其他", "其它"), ("反覆", "反複"), ("：", ":"), ("～", "~"), ("、", ",")):
            self.assertNotEqual(normalize_text(left), normalize_text(right))

    def test_blank_definition_does_not_discard_zero(self):
        for value in (None, "", "\u3000", " \t\n"):
            self.assertTrue(is_blank(value))
        for value in (0, "0", "無", "否", "未檢", "N/A", "-"):
            self.assertFalse(is_blank(value))

    def test_safe_number_accepts_supported_values(self):
        for value, expected in [(140, 140.0), (140.0, 140.0), ("140", 140.0), ("140 ", 140.0), ("1,400", 1400.0)]:
            with self.subTest(value=value):
                self.assertEqual(safe_number(value), expected)

    def test_safe_number_rejects_invalid_values(self):
        for value in (None, "", "-", "N/A", "未檢", "abc", True, float("nan")):
            with self.subTest(value=value):
                self.assertIsNone(safe_number(value))

    def test_calculate_age_uses_first_four_characters(self):
        for value in ("1987", "19870520", "1987/05/20", "1987-05-20"):
            with self.subTest(value=value):
                self.assertEqual(calculate_age(value, current_year=2026), 39)
        for value in (None, "", "987", "abcd-01-01", "1800", "2099", "¹987"):
            with self.subTest(value=value):
                self.assertIsNone(calculate_age(value, current_year=2026))

    def test_path_validation_and_unique_output(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            source = root / "總表.xlsx"
            source.write_bytes(b"test")
            self.assertEqual(validate_excel_input(source, "總表"), source.resolve())
            self.assertEqual(validate_output_directory(root), root.resolve())
            first = unique_output_path(root, "分析")
            first.touch()
            self.assertNotEqual(unique_output_path(root, "分析"), first)

    def test_invalid_paths_raise_user_facing_error(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            with self.assertRaises(AnalysisError):
                validate_excel_input(root / "missing.xlsx", "總表")
            wrong = root / "source.xls"
            wrong.touch()
            with self.assertRaises(AnalysisError):
                validate_excel_input(wrong, "總表")
            with self.assertRaises(AnalysisError):
                validate_output_directory(root / "missing")


if __name__ == "__main__":
    unittest.main()
