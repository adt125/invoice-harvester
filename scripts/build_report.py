#!/usr/bin/env python3
"""Build a monthly Excel report from tagged invoice line items in a CSV."""

from __future__ import annotations

import argparse
import csv
import re
import sys
from collections import defaultdict
from datetime import date
from decimal import Decimal, InvalidOperation
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

REQUIRED_COLUMNS = (
    "source_file",
    "invoice_date",
    "description",
    "quantity",
    "amount",
    "tag",
)
AMOUNT_PATTERN = re.compile(r"[+-]?\d+(?:\.\d+)?\Z")


class ReportError(ValueError):
    """Raised when the input CSV cannot produce a trustworthy report."""


def parse_amount(value: str, row_number: int) -> Decimal:
    amount_text = value.strip()
    if not AMOUNT_PATTERN.fullmatch(amount_text):
        raise ReportError(
            f"CSV row {row_number}: amount must be a number without a currency symbol."
        )
    try:
        amount = Decimal(amount_text)
    except InvalidOperation as exc:
        raise ReportError(f"CSV row {row_number}: invalid amount {value!r}.") from exc
    if not amount.is_finite():
        raise ReportError(f"CSV row {row_number}: amount must be finite.")
    return amount


def load_rows(csv_path: Path) -> list[dict[str, str | date | Decimal]]:
    try:
        csv_file = csv_path.open(newline="", encoding="utf-8-sig")
    except OSError as exc:
        raise ReportError(f"Cannot open input CSV {csv_path}: {exc}") from exc

    with csv_file:
        reader = csv.DictReader(csv_file)
        if reader.fieldnames is None:
            raise ReportError(f"Input CSV has no header: {csv_path}")
        missing_columns = [
            name for name in REQUIRED_COLUMNS if name not in reader.fieldnames
        ]
        extra_columns = [
            name for name in reader.fieldnames if name not in REQUIRED_COLUMNS
        ]
        if missing_columns:
            raise ReportError(
                "Input CSV is missing required column(s): "
                + ", ".join(missing_columns)
            )
        if extra_columns:
            raise ReportError(
                "Input CSV contains unsupported column(s): " + ", ".join(extra_columns)
            )

        rows: list[dict[str, str | date | Decimal]] = []
        for row_number, raw in enumerate(reader, start=2):
            if None in raw:
                raise ReportError(f"CSV row {row_number}: more fields than the header.")
            if not any((value or "").strip() for value in raw.values()):
                continue
            source_file = (raw["source_file"] or "").strip()
            description = (raw["description"] or "").strip()
            tag = (raw["tag"] or "").strip()
            date_text = (raw["invoice_date"] or "").strip()
            quantity = (raw["quantity"] or "").strip()
            if not source_file:
                raise ReportError(f"CSV row {row_number}: source_file is required.")
            if not description:
                raise ReportError(f"CSV row {row_number}: description is required.")
            if not tag:
                raise ReportError(
                    f"CSV row {row_number}: tag is required; use 'unknown' if uncertain."
                )
            try:
                invoice_date = date.fromisoformat(date_text)
            except ValueError as exc:
                raise ReportError(
                    f"CSV row {row_number}: invoice_date must be YYYY-MM-DD."
                ) from exc
            if invoice_date.isoformat() != date_text:
                raise ReportError(
                    f"CSV row {row_number}: invoice_date must be YYYY-MM-DD."
                )

            rows.append(
                {
                    "source_file": source_file,
                    "invoice_date": invoice_date,
                    "description": description,
                    "quantity": quantity,
                    "amount": parse_amount(raw["amount"] or "", row_number),
                    "tag": tag,
                }
            )
    if not rows:
        raise ReportError(f"Input CSV contains no invoice line items: {csv_path}")
    return rows


def amount_cell(amount: Decimal) -> int | float:
    if amount == amount.to_integral_value():
        return int(amount)
    return float(amount)


def style_sheet(sheet, headers: list[str], rows: int) -> None:
    for cell in sheet[1]:
        cell.font = Font(bold=True)
    sheet.freeze_panes = "A2"
    if rows > 1:
        sheet.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{rows}"
    for column_number, header in enumerate(headers, start=1):
        values = [
            str(sheet.cell(row, column_number).value or "")
            for row in range(1, rows + 1)
        ]
        sheet.column_dimensions[get_column_letter(column_number)].width = min(
            max(max((len(value) for value in values), default=len(header)) + 2, 12),
            48,
        )


def append_literal_row(sheet, values: list[object], text_columns: tuple[int, ...]) -> None:
    sheet.append(values)
    for column_number in text_columns:
        sheet.cell(sheet.max_row, column_number).data_type = "s"


def write_report(rows: list[dict[str, str | date | Decimal]], output: Path) -> None:
    monthly: dict[str, list[dict[str, str | date | Decimal]]] = defaultdict(list)
    totals: dict[str, Decimal] = defaultdict(Decimal)
    for row in rows:
        invoice_date = row["invoice_date"]
        amount = row["amount"]
        tag = row["tag"]
        assert isinstance(invoice_date, date)
        assert isinstance(amount, Decimal)
        assert isinstance(tag, str)
        monthly[invoice_date.strftime("%Y-%m")].append(row)
        totals[tag] += amount

    workbook = Workbook()
    summary = workbook.active
    summary.title = "Summary"
    summary.append(["tag", "total_amount"])
    for tag in sorted(totals):
        append_literal_row(summary, [tag, amount_cell(totals[tag])], (1,))
    append_literal_row(
        summary,
        ["Grand total", amount_cell(sum(totals.values(), Decimal(0)))],
        (1,),
    )
    style_sheet(summary, ["tag", "total_amount"], summary.max_row)
    for cell in summary["B"][1:]:
        cell.number_format = "0.00"

    headers = list(REQUIRED_COLUMNS)
    for month in sorted(monthly):
        sheet = workbook.create_sheet(title=month)
        sheet.append(headers)
        for row in monthly[month]:
            invoice_date = row["invoice_date"]
            amount = row["amount"]
            assert isinstance(invoice_date, date)
            assert isinstance(amount, Decimal)
            append_literal_row(
                sheet,
                [
                    row["source_file"],
                    invoice_date.isoformat(),
                    row["description"],
                    row["quantity"],
                    amount_cell(amount),
                    row["tag"],
                ],
                (1, 2, 3, 4, 6),
            )
        style_sheet(sheet, headers, sheet.max_row)
        for cell in sheet["E"][1:]:
            cell.number_format = "0.00"

    try:
        output.parent.mkdir(parents=True, exist_ok=True)
        workbook.save(output)
    except OSError as exc:
        raise ReportError(f"Cannot write report {output}: {exc}") from exc


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Create monthly tabs and tag totals from a tagged invoice CSV."
    )
    parser.add_argument("input", type=Path, help="Tagged invoice_items.csv.")
    parser.add_argument(
        "--output",
        type=Path,
        default=Path("monthly_report.xlsx"),
        help="XLSX report path (default: monthly_report.xlsx).",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    try:
        rows = load_rows(args.input)
        write_report(rows, args.output)
    except ReportError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1
    print(f"Wrote {len(rows)} item(s) to {args.output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

