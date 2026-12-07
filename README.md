# Invoice PDF Generator

A local desktop invoice manager built with Python, Tkinter, SQLite, and ReportLab.

## Install

Requires Python 3.10+ and Tkinter (usually bundled with Python).

```bash
python -m pip install -r requirements.txt
python invoice_pdf_generator.py
```

## Workflow

1. Enter company and customer information.
2. Enter invoice number, dates, currency, tax and discount percentages.
3. Add one or more invoice items.
4. Save invoice to local SQLite database (located in `~/.invoice_pdf_generator/invoices.sqlite3`).
5. Export or preview a PDF.
6. Use Invoice History to load, delete, or export invoice summaries as CSV.

## Notes

- Tax is calculated **after** discount. The discount is a percentage of subtotal.
- Currency is a display code only; no exchange conversion occurs.
- PDF output uses standard Helvetica fonts. Non-Latin scripts require adding and registering a Unicode font.
- Dates use `YYYY-MM-DD`.
- Preview opens a temporary PDF with your system default handler.
- The app stores client data locally and does not send it online.
- For real tax invoices, confirm applicable tax and invoice-numbering rules for your jurisdiction.
