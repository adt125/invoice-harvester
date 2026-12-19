---
name: invoice-harvestor
description: Drop invoice PDFs into a folder and get an itemized monthly spreadsheet. Extract line items locally, tag descriptions using user-approved categories, and report totals without requiring Google, Microsoft, or Gemini accounts.
---

# Invoice Harvester

Turn local invoice PDFs into an itemized monthly `.xlsx` report. The default
workflow runs on the user's machine and does not require Google, Microsoft, or
Gemini accounts.

Accuracy depends on invoices having readable text. Scanned PDFs may need local
OCR; if no local OCR is available, tell the user which files need review rather
than guessing.

## Privacy and consent

- Before running any command, ask the user before using a tool or workflow that
  sends invoice data off their machine. The default workflow must stay local.
- Never print, copy into prompts, or store full order or payment details.
  Persist only the columns in `references/schema.md`, tags, and the source
  filename needed to identify a file. Do not retain raw PDF text or tables.
- Ask the user to confirm the proposed tag list in
  `references/tagging.md` before the first run. Tags are personal.
- Keep generated extractors under `<skill-directory>/scripts/`. Keep all run
  outputs in the user's working directory under `output/`.
- Do not silently drop malformed or uncertain rows. Track them in a
  needs-review list and report the source filename and reason.

## File locations

- `<skill-directory>` is the directory containing this `SKILL.md`.
- Put each generated `extract_<layout>.py` in
  `<skill-directory>/scripts/`, never beside the user's PDFs or elsewhere in
  the working directory.
- Treat the PDF folder as input-only. Create `output/` in the user's working
  directory and save `invoice_items.csv`, `needs_review.txt`, `tag_cache.json`,
  and `monthly_report.xlsx` there.

## Workflow

1. **Inspect.** Select 2–3 representative PDFs and run
   `python3 <skill-directory>/scripts/pdf_peek.py <pdf-or-folder>`. The helper
   prints capped text per page, detected table rows, page counts, and warnings
   for pages with no extractable text. Use `--full-text` only when more text is
   necessary to identify a layout; do not copy raw output into files or the
   final response. The helper redacts lines that appear to contain payment,
   order, or personal contact details. If there are multiple vendors or layouts,
   group files by layout and inspect samples from each group.
2. **Write an extractor.** For each layout, write
   `<skill-directory>/scripts/extract_<layout>.py` (not in the user's working
   folder). Extract exactly the
   columns `source_file, invoice_date, description, quantity, amount`.
   Normalize dates to `YYYY-MM-DD`; emit amounts as numbers without currency
   symbols. Do not save raw invoice text.
3. **Validate before trusting it.** For each invoice, compare the sum of
   extracted line-item amounts against the invoice's item total (account for
   documented discounts, tax, or rounding rather than silently forcing a
   match). Check every row has a valid date and that the number of items is
   plausible for that file. Any mismatch, missing date, unreadable page, or
   implausible row count goes into the needs-review list. Do not silently omit
   those rows or invoices.
4. **Run on all PDFs.** Create `output/` in the user's working directory. Use
   the layout-specific extractors on the complete input set and write
   `output/invoice_items.csv` using the five-column schema. Save the
   needs-review list as `output/needs_review.txt`.
5. **Tag.** After the user confirms their tag list, assign one tag to each
   unique description. Reuse prior mappings from
   `output/tag_cache.json` (description → tag). Save only those mappings. Use
   `unknown` when confidence is low; do not guess. Add the `tag` column to
   `output/invoice_items.csv`.
6. **Report.** Run:

   ```bash
   python3 <skill-directory>/scripts/build_report.py \
     "<working-directory>/output/invoice_items.csv" \
     --output "<working-directory>/output/monthly_report.xlsx"
   ```

   The workbook has one `YYYY-MM` tab per invoice month and a `Summary` tab
   with totals by tag. Show the user the monthly/tag totals and the
   needs-review list. Never imply that a report is complete if validation
   issues remain.

7. **Reuse.** Keep each `extract_<layout>.py` under
   `<skill-directory>/scripts/`. On later runs, match PDFs to known layouts and
   reuse the corresponding extractor; inspect and write a new extractor only
   for an unfamiliar layout.

## Helper options

- `pdf_peek.py --max-chars N` changes the per-page text limit (default 2,000).
- `pdf_peek.py --full-text` prints all extractable text for pages when needed.
- `pdf_peek.py --recursive` searches subfolders when given a directory.
- `build_report.py --help` lists report command options.
