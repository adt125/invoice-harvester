# Output schema

Each extracted line item is one CSV row with these columns, in this order:

| Column | Meaning | Format |
| --- | --- | --- |
| `source_file` | PDF filename used to identify the source invoice | Filename only |
| `invoice_date` | Invoice date | ISO date, `YYYY-MM-DD` |
| `description` | Purchased line-item description | Text |
| `quantity` | Line-item quantity as shown on the invoice | Number or concise unit-bearing text |
| `amount` | Line-item amount | Number without a currency symbol |

After tagging, add a `tag` column. The final CSV order is the five columns above
followed by `tag`. Do not add customer, address, order, payment, account, or
invoice-total details. Keep validation notes in the needs-review list, not as
extra CSV fields.

The PDF preview helper redacts likely payment, order, and personal contact
details when displaying extracted text and tables. Do not save raw PDF text.

The report builder requires all six columns, rejects missing dates/tags and
non-numeric amounts, and writes numeric amounts to Excel. Accuracy depends on
the PDF containing readable text and a layout the extractor can interpret.

