import datetime as dt
import unittest

from app.data_engine import _convert_value, _infer_sqlite_type


class DataTypeInferenceTests(unittest.TestCase):
    def test_comma_decimal_values_are_real(self) -> None:
        values = ["1,5", "2,75"]

        self.assertEqual(_infer_sqlite_type(values), "REAL")
        self.assertEqual([_convert_value(value, "REAL") for value in values], [1.5, 2.75])

    def test_vietnamese_and_international_number_formats(self) -> None:
        values = ["1.234,56", "2,345.67"]

        self.assertEqual(_infer_sqlite_type(values), "REAL")
        self.assertEqual(
            [_convert_value(value, "REAL") for value in values],
            [1234.56, 2345.67],
        )

    def test_grouped_integers_remain_integers(self) -> None:
        values = ["1,234", "2,345"]

        self.assertEqual(_infer_sqlite_type(values), "INTEGER")
        self.assertEqual([_convert_value(value, "INTEGER") for value in values], [1234, 2345])

    def test_leading_zero_identifiers_remain_text(self) -> None:
        values = ["00123", "00456"]

        self.assertEqual(_infer_sqlite_type(values), "TEXT")
        self.assertEqual([_convert_value(value, "TEXT") for value in values], values)

    def test_mixed_text_column_remains_text(self) -> None:
        values = ["12", "khong ro"]

        self.assertEqual(_infer_sqlite_type(values), "TEXT")
        self.assertEqual(_convert_value(values[0], "TEXT"), "12")

    def test_dates_are_serialized_as_iso_text(self) -> None:
        value = dt.date(2026, 12, 17)

        self.assertEqual(_convert_value(value, "TEXT"), "2026-12-17")


if __name__ == "__main__":
    unittest.main()
