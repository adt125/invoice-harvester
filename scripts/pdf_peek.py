#!/usr/bin/env python3
"""Print local PDF text and detected tables to help identify invoice layouts."""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path
from typing import Any

from pdfminer.pdfparser import PDFSyntaxError

SENSITIVE_LINE = re.compile(
    r"\b(?:payment|paid|upi|bank|account|card|transaction|order|billing|shipping|"
    r"ship\s+to|bill\s+to|customer|email|phone|mobile|address|gstin|tax\s+id|"
    r"reference|ref(?:erence)?\s+no)\b|\binvoice\s*(?:id|no|number)\b|\binvoice\s*#",
    re.IGNORECASE,
)
TOTAL_LINE = re.compile(
    r"\b(invoice\s+total|grand\s+total|amount\s+(?:paid|payable|due)|"
    r"balance\s+due|total\s+payable|sub[- ]?total)\b|^\s*total\b",
    re.IGNORECASE,
)
EMAIL = re.compile(r"\b[\w.+-]+@[\w.-]+\.[A-Za-z]{2,}\b")
PHONE = re.compile(r"(?<!\w)(?:\+?\d[\d ()-]{7,}\d)(?!\w)")
DATE = re.compile(r"(?:\d{4}-\d{2}-\d{2}|\d{1,2}[-/]\d{1,2}[-/]\d{4})\Z")


def redact_line(value: str) -> str:
    if SENSITIVE_LINE.search(value) or TOTAL_LINE.search(value):
        return "[REDACTED]"
    redacted_email = EMAIL.sub("[REDACTED]", value)
    return PHONE.sub(
        lambda match: (
            match.group(0) if DATE.fullmatch(match.group(0).strip()) else "[REDACTED]"
        ),
        redacted_email,
    )


def redact_table(table: list[list[Any]] | None) -> list[list[str]] | None:
    if table is None:
        return None
    redacted: list[list[str]] = []
    for row in table:
        cells = ["" if cell is None else str(cell) for cell in row]
        if any(SENSITIVE_LINE.search(cell) for cell in cells):
            redacted.append(["[REDACTED]"] * len(cells))
        else:
            redacted.append([redact_line(cell) for cell in cells])
    return redacted


def find_pdfs(path: Path, recursive: bool) -> list[Path]:
    if path.is_file():
        if path.suffix.lower() != ".pdf":
            raise ValueError(f"Input file is not a PDF: {path}")
        return [path]
    if not path.exists():
        raise ValueError(f"Input path does not exist: {path}")
    if not path.is_dir():
        raise ValueError(f"Input path is neither a PDF nor a folder: {path}")

    pattern = "**/*.pdf" if recursive else "*.pdf"
    return sorted(path.glob(pattern))


def print_pdf(pdf_path: Path, max_chars: int, full_text: bool) -> None:
    import pdfplumber

    print(f"\nFile: {pdf_path.name}")
    with pdfplumber.open(pdf_path) as pdf:
        print(f"Pages: {len(pdf.pages)}")
        for page_number, page in enumerate(pdf.pages, start=1):
            text = page.extract_text() or ""
            print(f"\nPage {page_number} text:")
            if not text.strip():
                print("WARNING: No extractable text on this page (possibly scanned).")
            elif full_text or len(text) <= max_chars:
                print("\n".join(redact_line(line) for line in text.splitlines()))
            else:
                excerpt = text[:max_chars]
                print("\n".join(redact_line(line) for line in excerpt.splitlines()))
                print(
                    f"[Truncated: {len(text) - max_chars} more characters; "
                    "rerun with --full-text or a larger --max-chars value.]"
                )

            tables = [redact_table(table) for table in page.extract_tables()]
            if tables:
                print(f"Detected tables: {len(tables)}")
                for table_number, table in enumerate(tables, start=1):
                    print(f"Table {table_number}:")
                    print(json.dumps(table, ensure_ascii=False))
            else:
                print("Detected tables: none")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Inspect extractable text and tables in local invoice PDFs."
    )
    parser.add_argument("input", type=Path, help="A PDF file or folder of PDFs.")
    parser.add_argument(
        "--max-chars",
        type=int,
        default=2000,
        help="Maximum text characters to print per page (default: 2000).",
    )
    parser.add_argument(
        "--full-text",
        action="store_true",
        help="Print all extractable text on each page.",
    )
    parser.add_argument(
        "--recursive",
        action="store_true",
        help="Search folders recursively.",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    if args.max_chars < 1:
        print("Error: --max-chars must be a positive integer.", file=sys.stderr)
        return 2
    try:
        pdfs = find_pdfs(args.input, args.recursive)
        if not pdfs:
            raise ValueError(f"No PDF files found in {args.input}")
        for pdf_path in pdfs:
            print_pdf(pdf_path, args.max_chars, args.full_text)
    except (OSError, ValueError, PDFSyntaxError) as exc:
        print(f"Error inspecting PDFs: {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

