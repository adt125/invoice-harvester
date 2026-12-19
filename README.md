# Invoice Harvester

**Drop invoice PDFs in a folder, get an itemized monthly spreadsheet.**

Invoice Harvester is a local-first agent skill. It learns each invoice layout,
creates a reusable extractor, tags line items with categories you approve, and
builds an `.xlsx` report with monthly tabs and totals by tag. No Google,
Microsoft, or Gemini account is needed.

## Use the skill

Load [`SKILL.md`](./SKILL.md) into a compatible agent and provide a folder of
invoice PDFs. The skill directs the agent to inspect samples, write
layout-specific extractors in your working folder, validate totals and dates,
tag items with your confirmed categories, and generate `monthly_report.xlsx`.
Extractors and the local `tag_cache.json` are reused on future runs.

For manual use, install the local helper dependencies and inspect PDFs:

```bash
python3 -m pip install -r requirements.txt
python3 scripts/pdf_peek.py /path/to/invoices
```

Once `invoice_items.csv` contains the five output columns and a user-confirmed
`tag` column, build the workbook:

```bash
python3 scripts/build_report.py invoice_items.csv --output monthly_report.xlsx
```

See [`references/schema.md`](./references/schema.md) for the CSV contract and
[`references/tagging.md`](./references/tagging.md) for proposed tags and cache
format.

## Privacy and accuracy

The default workflow processes local PDFs and does not send their contents to
any service. Ask before using any workflow that would send invoice data
elsewhere.
The PDF preview helper redacts lines that appear to contain payment, order, or
personal contact details.
The user must confirm the tag list before the first run. Accuracy depends on
invoices having readable text; scanned or unfamiliar layouts may require local
OCR or manual review.

## Listing description

Drop in PDFs, get an itemized monthly spreadsheet.

License: MIT
