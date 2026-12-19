from __future__ import annotations

import csv
import re
import subprocess
import sys
import tempfile
import unittest
from datetime import datetime
from pathlib import Path

import pdfplumber
from openpyxl import load_workbook

from scripts.build_report import ReportError, load_rows, write_report
from scripts.pdf_peek import redact_line

ROOT = Path(__file__).resolve().parents[1]
FIXTURES = ROOT / "tests" / "fixtures"
EXPECTED_CSV = FIXTURES / "expected_invoice_items.csv"


def extract_fixture_items(pdf_path: Path) -> list[dict[str, str]]:
    with pdfplumber.open(pdf_path) as pdf:
        page = pdf.pages[0]
        text = page.extract_text() or ""
        date_text = re.search(r"Invoice Date:\s*(\S+)", text)
        if date_text is None:
            raise AssertionError(f"Missing synthetic invoice date in {pdf_path.name}")
        date_value = date_text.group(1)
        date_format = "%d-%m-%Y" if "-" in date_value else "%d/%m/%Y"
        invoice_date = datetime.strptime(date_value, date_format).date().isoformat()

        tables = page.extract_tables()
        if len(tables) != 1:
            raise AssertionError(f"Expected one line-item table in {pdf_path.name}")
        table = tables[0]
        if pdf_path.name == "sample_layout_a.pdf":
            description_index, quantity_index, amount_index = 1, 2, 4
        else:
            description_index, quantity_index, amount_index = 0, 1, 2
        result = []
        for row in table[1:]:
            if not row[description_index]:
                continue
            result.append(
                {
                    "source_file": pdf_path.name,
                    "invoice_date": invoice_date,
                    "description": row[description_index],
                    "quantity": row[quantity_index],
                    "amount": row[amount_index],
                }
            )
        return result


class HelperTests(unittest.TestCase):
    def test_synthetic_layouts_match_expected_csv(self) -> None:
        with EXPECTED_CSV.open(newline="", encoding="utf-8") as file:
            expected = list(csv.DictReader(file))
        actual = []
        for name in ("sample_layout_a.pdf", "sample_layout_b.pdf"):
            actual.extend(extract_fixture_items(FIXTURES / name))
        self.assertEqual(actual, expected)

    def test_pdf_peek_reports_tables_dates_and_truncation(self) -> None:
        result = subprocess.run(
            [
                sys.executable,
                str(ROOT / "scripts" / "pdf_peek.py"),
                str(FIXTURES),
                "--max-chars",
                "300",
            ],
            check=True,
            capture_output=True,
            text=True,
        )
        self.assertEqual(result.stdout.count("Detected tables: 1"), 2)
        self.assertIn("Invoice Date: 12-03-2026", result.stdout)
        self.assertNotIn("No extractable text", result.stdout)
        self.assertIn("[REDACTED]", result.stdout)
        truncated = subprocess.run(
            [
                sys.executable,
                str(ROOT / "scripts" / "pdf_peek.py"),
                str(FIXTURES / "sample_layout_a.pdf"),
                "--max-chars",
                "10",
            ],
            check=True,
            capture_output=True,
            text=True,
        )
        self.assertIn("Truncated:", truncated.stdout)

    def test_pdf_preview_redacts_sensitive_lines_without_hiding_dates(self) -> None:
        self.assertEqual(redact_line("Order #ABC-123"), "[REDACTED]")
        self.assertEqual(redact_line("Payment method: card"), "[REDACTED]")
        self.assertEqual(redact_line("Invoice Date: 12-03-2026"), "Invoice Date: 12-03-2026")

    def test_report_groups_months_and_sums_tags(self) -> None:
        tag_by_description = {
            "Apples": "fruits",
            "Tea": "snacks",
            "Olive oil": "groceries",
            "Rice": "rice",
        }
        with EXPECTED_CSV.open(newline="", encoding="utf-8") as source:
            reader = csv.DictReader(source)
            rows = list(reader)
        with tempfile.TemporaryDirectory() as temp_dir:
            csv_path = Path(temp_dir) / "tagged.csv"
            with csv_path.open("w", newline="", encoding="utf-8") as output:
                writer = csv.DictWriter(output, fieldnames=[*reader.fieldnames, "tag"])
                writer.writeheader()
                for row in rows:
                    row["tag"] = tag_by_description[row["description"]]
                    writer.writerow(row)
            report_path = Path(temp_dir) / "report.xlsx"
            write_report(load_rows(csv_path), report_path)
            workbook = load_workbook(report_path, data_only=True)

        self.assertEqual(workbook.sheetnames, ["Summary", "2026-03", "2026-04"])
        self.assertEqual(workbook["2026-03"].max_row, 3)
        summary = {
            workbook["Summary"].cell(row, 1).value: workbook["Summary"].cell(
                row, 2
            ).value
            for row in range(2, workbook["Summary"].max_row + 1)
        }
        self.assertEqual(summary["fruits"], 5.5)
        self.assertEqual(summary["rice"], 18)
        self.assertEqual(summary["Grand total"], 43.75)

    def test_report_rejects_non_iso_dates_and_currency_amounts(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            csv_path = Path(temp_dir) / "bad.csv"
            with csv_path.open("w", newline="", encoding="utf-8") as output:
                writer = csv.writer(output)
                writer.writerow(
                    [
                        "source_file",
                        "invoice_date",
                        "description",
                        "quantity",
                        "amount",
                        "tag",
                    ]
                )
                writer.writerow(["invoice.pdf", "20260312", "Apples", "1", "$5", "fruits"])
            with self.assertRaisesRegex(ReportError, "YYYY-MM-DD"):
                load_rows(csv_path)

            with csv_path.open("w", newline="", encoding="utf-8") as output:
                writer = csv.writer(output)
                writer.writerow(
                    [
                        "source_file",
                        "invoice_date",
                        "description",
                        "quantity",
                        "amount",
                        "tag",
                    ]
                )
                writer.writerow(["invoice.pdf", "2026-03-12", "Apples", "1", "$5", "fruits"])
            with self.assertRaisesRegex(ReportError, "without a currency symbol"):
                load_rows(csv_path)

    def test_report_keeps_invoice_text_as_literal_excel_strings(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            csv_path = Path(temp_dir) / "formula-like.csv"
            with csv_path.open("w", newline="", encoding="utf-8") as output:
                writer = csv.writer(output)
                writer.writerow(
                    [
                        "source_file",
                        "invoice_date",
                        "description",
                        "quantity",
                        "amount",
                        "tag",
                    ]
                )
                writer.writerow(
                    ["invoice.pdf", "2026-03-12", "=1+1", "1", "5", "=1+1"]
                )
            report_path = Path(temp_dir) / "report.xlsx"
            write_report(load_rows(csv_path), report_path)
            workbook = load_workbook(report_path, data_only=False)

        self.assertEqual(workbook["2026-03"]["C2"].value, "=1+1")
        self.assertEqual(workbook["2026-03"]["C2"].data_type, "s")
        self.assertEqual(workbook["Summary"]["A2"].data_type, "s")


if __name__ == "__main__":
    unittest.main()
