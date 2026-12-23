# Invoice Review

Convert a folder of text-based USD invoices into an Excel workbook with a separate review queue. The parser runs locally with Python, pypdf and openpyxl. No API keys or cloud uploads are required.

![Example invoice and extracted Excel fields](docs/InvoiceReview-01.png)

## Try it on Windows

Install Python 3.12 with Tk, extract the project and open PowerShell in the project folder.

~~~powershell
py -3.12 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe invoice_review.py
~~~

Choose **Run sample** or **Select PDF folder**. The tool reads the top level of a writable folder and creates a new timestamped workbook there. Use trusted PDF files. Keep client data outside this repository.

For the command line, activate your environment or use its Python executable directly.

~~~sh
python invoice_review.py --demo
python invoice_review.py "path/to/invoices"
python -m unittest -v
~~~

## Reproduce the example

The [sample folder](samples) contains 24 synthetic invoices in two layouts. Compare your output with the [example workbook](docs/example.xlsx).

| Result | Files | Explanation |
| --- | ---: | --- |
| Accepted | 18 | Validated totals add up to USD 11,385.00 |
| Duplicate | 1 | 19.pdf repeats the fields of 01.pdf |
| Conflicting values | 2 | 20.pdf and 21.pdf differ by USD 110.00 |
| Invalid date | 1 | February 30 |
| Missing tax | 1 | Tax was omitted |
| Arithmetic mismatch | 1 | Total exceeds subtotal plus tax by USD 1.00 |

![Review worksheet with conflicting totals highlighted](docs/InvoiceReview-02.png)

## Validation rules and limits

Each PDF should contain one invoice. Each field must occur once on a single line as a label, colon and value. The accepted labels are defined in the LABELS dictionary in invoice_review.py.

| Field | Accepted labels |
| --- | --- |
| Supplier | Supplier, Vendor |
| Invoice ID | Invoice No, Invoice ID, Invoice # |
| Date | Invoice Date, Issued |
| Subtotal | Subtotal, Net |
| Tax | Tax, Sales Tax |
| Total | Total, Invoice Total |

Use YYYY-MM-DD or YYYY/MM/DD dates and nonnegative USD values like USD 1,210.00. Totals must equal subtotal plus tax exactly. Supplier and invoice ID form a case-insensitive key. When all parsed values agree, the first valid file in filename order passes. Conflicting or incomplete groups with a known key go to review together. This comparison covers the six extracted fields only.

This AI-assisted portfolio demo uses synthetic documents. Image-only scans require OCR, and other layouts may require new parsing rules. There is no line-item extraction or payment authorization. Check the results against original documents before using them.
