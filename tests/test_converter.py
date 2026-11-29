"""Comprehensive tests for encoding, mojibake, MySQL escapes, verbatim preservation, and 1M-row streaming."""

from __future__ import annotations

import os
import tempfile
import time
import unittest
from pathlib import Path

import openpyxl

from converter import (
    ConversionOptions,
    convert_csv_to_xlsx,
    detect_csv_profile,
)


class PureSheetConverterTests(unittest.TestCase):
    def setUp(self) -> None:
        self.tmpdir = tempfile.TemporaryDirectory()
        self.root = Path(self.tmpdir.name)

    def tearDown(self) -> None:
        self.tmpdir.cleanup()

    def test_special_chars_leading_zeros_long_ids_and_formulas_verbatim(self) -> None:
        csv_path = self.root / "tricky_mysql.csv"
        xlsx_path = self.root / "tricky_mysql.xlsx"

        rows = [
            ["id", "zip", "snowflake", "date_str", "fraction", "price_text", "formula", "utf8_text", "spaces"],
            ["1", "00421", "9876543210987654321", "03-04", "1/2", "12.50", "=SUM(A1:A2)", "Café ☕ ₹1,299 — naïve 日本語 🎉", "  padded  "],
            ["2", "00007", "-987654321098765432", "2026-11-29 09:51:00", "10-12", "+91-9876543210", "@mention", "München €450 & <xml> \"quoted\"", "normal"],
        ]

        import csv

        with open(csv_path, "w", encoding="utf-8", newline="") as f:
            writer = csv.writer(f)
            writer.writerows(rows)

        profile = detect_csv_profile(str(csv_path))
        self.assertEqual(profile.encoding, "utf-8")
        self.assertEqual(profile.delimiter, ",")

        opts = ConversionOptions(
            encoding=profile.encoding,
            delimiter=profile.delimiter,
            value_mode="verbatim",
        )
        stats = convert_csv_to_xlsx(str(csv_path), str(xlsx_path), opts)
        self.assertEqual(stats.total_rows, 3)
        self.assertEqual(stats.data_rows, 2)
        self.assertGreaterEqual(stats.special_utf8_cells, 2)
        self.assertGreaterEqual(stats.leading_zero_guarded, 2)
        self.assertGreaterEqual(stats.long_number_guarded, 2)

        # Read back via openpyxl and assert 100% exact string fidelity
        wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=False)
        ws = wb.active
        read_rows = [[cell.value for cell in row] for row in ws.iter_rows()]
        wb.close()

        self.assertEqual(read_rows, rows)

    def test_mysql_backslash_escapes_and_null_tokens(self) -> None:
        csv_path = self.root / "mysql_outfile.csv"
        xlsx_path = self.root / "mysql_outfile.xlsx"

        content = (
            'id,name,path,note,deleted_at\n'
            '1,"O\\"Reilly","C:\\\\Users\\\\mysql","Line1\\nLine2\\tTabbed",\\N\n'
            '2,"Plain","D:\\\\data","Normal",2026-11-29\n'
        )
        csv_path.write_text(content, encoding="utf-8")

        profile = detect_csv_profile(str(csv_path))
        self.assertTrue(profile.mysql_escapes)
        self.assertTrue(profile.has_null_tokens)

        opts = ConversionOptions(
            encoding=profile.encoding,
            delimiter=profile.delimiter,
            mysql_escapes=True,
            null_as_empty=True,
        )
        stats = convert_csv_to_xlsx(str(csv_path), str(xlsx_path), opts)
        self.assertGreaterEqual(stats.mysql_escapes_decoded, 4)
        self.assertEqual(stats.null_cells_handled, 1)

        wb = openpyxl.load_workbook(xlsx_path, read_only=True)
        ws = wb.active
        read_rows = [[cell.value for cell in row] for row in ws.iter_rows(max_col=5)]
        wb.close()

        self.assertEqual(read_rows[1][1], 'O"Reilly')
        self.assertEqual(read_rows[1][2], 'C:\\Users\\mysql')
        self.assertEqual(read_rows[1][3], 'Line1\nLine2\tTabbed')
        self.assertIsNone(read_rows[1][4])  # blank cell for \N
        self.assertEqual(read_rows[2][4], '2026-11-29')

    def test_mojibake_detection_and_repair(self) -> None:
        csv_path = self.root / "mojibake.csv"
        xlsx_path = self.root / "mojibake.xlsx"

        # Simulate classic MySQL double-encoded UTF-8: UTF-8 bytes decoded as latin1 then written as UTF-8
        original_text = "Café Crème — ₹1,299 🎉"
        corrupted = original_text.encode("utf-8").decode("latin1")
        csv_path.write_text(f'id,label\n1,"{corrupted}"\n', encoding="utf-8")

        profile = detect_csv_profile(str(csv_path))
        self.assertTrue(profile.mojibake_detected)

        opts = ConversionOptions(
            encoding=profile.encoding,
            delimiter=profile.delimiter,
            repair_mojibake=True,
        )
        stats = convert_csv_to_xlsx(str(csv_path), str(xlsx_path), opts)
        self.assertGreaterEqual(stats.mojibake_repaired_cells, 1)

        wb = openpyxl.load_workbook(xlsx_path, read_only=True)
        ws = wb.active
        read_rows = [[cell.value for cell in row] for row in ws.iter_rows()]
        wb.close()

        self.assertEqual(read_rows[1][1], original_text)

    def test_cp1252_source_encoding(self) -> None:
        csv_path = self.root / "cp1252.csv"
        xlsx_path = self.root / "cp1252.xlsx"

        text = "id,label\n1,Curly “quote” — €99\n"
        csv_path.write_bytes(text.encode("cp1252"))

        profile = detect_csv_profile(str(csv_path))
        self.assertIn(profile.encoding, ("cp1252", "windows-1252"))

        opts = ConversionOptions(encoding=profile.encoding, delimiter=profile.delimiter)
        convert_csv_to_xlsx(str(csv_path), str(xlsx_path), opts)

        wb = openpyxl.load_workbook(xlsx_path, read_only=True)
        ws = wb.active
        read_rows = [[cell.value for cell in row] for row in ws.iter_rows()]
        wb.close()

        self.assertEqual(read_rows[1][1], "Curly “quote” — €99")

    def test_smart_numbers_mode_preserves_ids_and_zeros(self) -> None:
        csv_path = self.root / "smart.csv"
        xlsx_path = self.root / "smart.xlsx"
        csv_path.write_text(
            "id,zip,amount,price_exact,big_id\n"
            "42,00421,150.25,12.50,123456789012345678\n",
            encoding="utf-8",
        )

        opts = ConversionOptions(value_mode="smart_numbers")
        convert_csv_to_xlsx(str(csv_path), str(xlsx_path), opts)

        wb = openpyxl.load_workbook(xlsx_path, read_only=True)
        ws = wb.active
        row = [cell.value for cell in list(ws.iter_rows())[1]]
        wb.close()

        self.assertEqual(row[0], 42)
        self.assertEqual(row[1], "00421")
        self.assertEqual(row[2], 150.25)
        self.assertEqual(row[3], "12.50")  # trailing zero preserved as text
        self.assertEqual(row[4], "123456789012345678")

    def test_large_800k_rows_streaming_performance_and_integrity(self) -> None:
        """Verify 800,000 rows convert cleanly in seconds and produce a valid XLSX."""
        csv_path = self.root / "large_800k.csv"
        xlsx_path = self.root / "large_800k.xlsx"

        row_count = 800_000
        with open(csv_path, "w", encoding="utf-8", newline="") as f:
            f.write("id,zip,tx_id,label,amount\n")
            block = [
                f'{i},"00{i % 1000:03d}","9876543210987654{i % 100:02d}","Café & Co ₹{i % 999}",{i % 500}.25\n'
                for i in range(1, 5001)
            ]
            chunk_str = "".join(block)
            for _ in range(row_count // 5000):
                f.write(chunk_str)

        t0 = time.perf_counter()
        profile = detect_csv_profile(str(csv_path))
        opts = ConversionOptions(encoding=profile.encoding, delimiter=profile.delimiter)
        stats = convert_csv_to_xlsx(str(csv_path), str(xlsx_path), opts)
        elapsed = time.perf_counter() - t0

        self.assertEqual(stats.data_rows, row_count)
        self.assertEqual(stats.total_rows, row_count + 1)
        self.assertEqual(stats.sheets_created, 1)
        self.assertTrue(os.path.isfile(xlsx_path))
        self.assertGreater(stats.output_size_bytes, 1_000_000)
        # Ensure well under 25 seconds even on loaded machines
        self.assertLess(elapsed, 25.0)
        print(f"\n[Benchmark] {row_count:,} rows converted in {elapsed:.2f}s ({stats.rows_per_second:,.0f} rows/s)")

    def test_over_one_million_rows_auto_splits_sheets(self) -> None:
        """Verify >1,048,575 data rows cleanly split across Sheet 1 and Sheet 2 with repeated header."""
        csv_path = self.root / "over_1m.csv"
        xlsx_path = self.root / "over_1m.xlsx"

        data_rows = 1_050_000
        with open(csv_path, "w", encoding="utf-8", newline="") as f:
            f.write("id,code\n")
            block = [f"{i},00{i % 100:02d}\n" for i in range(1, 10001)]
            chunk_str = "".join(block)
            for _ in range(data_rows // 10000):
                f.write(chunk_str)

        t0 = time.perf_counter()
        stats = convert_csv_to_xlsx(str(csv_path), str(xlsx_path), ConversionOptions())
        elapsed = time.perf_counter() - t0

        self.assertEqual(stats.data_rows, data_rows)
        self.assertEqual(stats.sheets_created, 2)

        wb = openpyxl.load_workbook(xlsx_path, read_only=True)
        self.assertEqual(wb.sheetnames, ["Data", "Data_2"])
        wb.close()
        print(f"\n[Benchmark 1.05M] {data_rows:,} rows across 2 sheets in {elapsed:.2f}s ({stats.rows_per_second:,.0f} rows/s)")


if __name__ == "__main__":
    unittest.main()
