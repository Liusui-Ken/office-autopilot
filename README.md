# Office Autopilot · Excel report merging and batch PDF documents

**Python automation for the office work that eats Monday mornings.** Three jobs, each available as a simple web app *and* a command you can schedule:

1. **Merge messy Excel exports** from different branches or systems into one clean, formatted workbook, with every fix listed.
2. **Batch invoices:** one spreadsheet of line items in, one branded PDF invoice per customer out.
3. **Batch certificates:** a list of names in, a numbered certificate for each person out, plus one PDF ready to print.

**[▶ Live demo](https://office-autopilot.streamlit.app/)** (each page starts with deliberately messy sample files, or upload your own)

Installed on your own computer, files never leave it. The online demo processes uploads in memory and never saves them.

![Merging three messy exports](docs/screenshot-report.png)

## 1. Merge messy Excel exports

Real exports never line up. This handles, automatically:

| Problem in the files | What happens |
|---|---|
| Different column names (`Order Date` / `date` / `Purchased On`) | Matched to the right field; you can override any match in the app or with `--map` |
| Title lines above the header | Header row found automatically |
| A workbook with a sheet per month | Every sheet with data is read and listed separately |
| CSV saved by Excel on Windows, or with `;` separators | Accents kept (`Café`), separator detected |
| Money stored as text: `$1,129.00`, `1.234,50 €`, `(12.00)` | Converted to numbers |
| Day-first dates (13/07/2026) in one file, ISO in another | Detected per file; truly ambiguous files are flagged |
| A `TOTAL` line at the bottom | Dropped, never counted as a sale |
| The same order exported twice, even across two files | Kept once; the report names both places it appeared |
| `North` / `north ` / `NORTH` | One spelling (short codes like `US` keep their capitals) |
| Blank region | Filled from the file's only region, or from the file name |
| Unreadable rows (`n/a` quantity, missing date) | Dropped and listed with the row number you see in Excel |
| A file missing key columns | Skipped with a clear message; the other files still run |
| Prices in different currencies (`$` in one file, `€` in another) | Flagged: totals can't be trusted until converted |

**Output:** one Excel workbook with

- **Summary:** revenue, orders, units, average order, top region; revenue by region and month (with live `=SUM()` totals); stacked monthly chart; top 10 products.
- **Data:** the merged rows as a real Excel table with filters, frozen header and number formats, each row traceable to its source file and row.
- **Issues:** every row fixed or dropped, and why.
- **Sources:** how each file was read (header row, date order, column matches, rows kept).

![Every fix is listed](docs/screenshot-issues.png)

## 2. Batch invoices

One row per line item; rows with the same invoice number become one invoice.

- Exact money: Decimal arithmetic, rounded half-up per line, so the PDF always adds up.
- Prices as people write them: `$1,234.50`, `1.234,50 €`, `12,5`, and discounts in brackets `(50.00)`.
- Day-first dates (`13/07/2026`) are read correctly; a date that can't be read holds the invoice back instead of becoming today's date.
- Tax per line (blank = default rate, `0` = exempt, `8` or `0.08` both mean 8 %), several rates on one invoice.
- Due date from the sheet or from your payment terms.
- **An invoice with a bad line is held back whole** and reported, never sent half-filled.
- Branded A4 PDF: your name, colour, optional logo, payment instructions, page numbers; long invoices continue onto more pages with the table header repeated.
- ZIP of all PDFs plus an **invoice register** (CSV) for your accounts.

| Sample invoice | Sample certificate |
|---|---|
| ![Invoice](docs/sample-invoice.png) | ![Certificate](docs/sample-certificate.png) |

## 3. Batch certificates

- Landscape certificate with border, company name, recipient, course, date and hours, signature line.
- Sequential numbers (`CERT-2026-0001`) and a **verification code** made from the details with your private key (`--secret`, `AUTOPILOT_CERT_SECRET`, or `certificate_secret` in Streamlit secrets), so an edited or made-up certificate can be spotted. Without a key no code is printed, since a code anyone can compute proves nothing; the online demo uses a random key per visit.
- Long names shrink to fit. Duplicates and blank names are skipped and listed.
- Accented names work out of the box (Ł prints as L). A name the font can't show (Chinese, Cyrillic, Greek…) is held back and listed, never printed as "???"; set a TTF font that has those letters in `brand.toml` to print them. Right-to-left scripts (Arabic, Hebrew) are held back for now. Invoices follow the same rule.
- A list with first and last name in two columns ("Name" + "Surname") gets the full name.
- Individual PDFs, one multi-page PDF for printing, and a CSV list.

![Certificates, dark mode](docs/screenshot-certificates-dark.png)

## Run it

Python 3.11+.

```bash
python -m venv .venv
.venv\Scripts\activate          # macOS/Linux: source .venv/bin/activate
pip install -r requirements.txt -c constraints.txt

streamlit run app.py            # the web app, opens in your browser
```

The app starts with sample files loaded so you can see results immediately, then switch to **Upload my own**.

### Command line (for scheduled jobs)

```bash
python -m autopilot report "exports/*.xlsx" "exports/*.csv" -o weekly_report.xlsx --title "Weekly sales"
python -m autopilot report exports/*.csv --map "Purchased On=date"      # force a column match
python -m autopilot invoices invoice_items.xlsx -o invoices/ --brand brand.toml
python -m autopilot certificates attendees.csv -o certificates/ --brand brand.toml --course "First Aid" --date 2026-11-21
```

Exit code `0` = done, `1` = done but something was left out (a file, a row of sales, an invoice or a certificate; printed on screen), `2` = nothing could be done (no files, bad settings), `3` = the program itself failed. Windows Task Scheduler or cron can run these unattended and alert on a non-zero exit.

### Company details

`samples/input/brand.toml` holds the name, address, colour, currency, tax rate, payment terms and instructions, signer, and optional logo and font. Typos in setting names are reported instead of silently ignored. In the web app the same details can be edited on the page.

## Samples

`samples/input/` has deliberately messy inputs (made by `scripts/make_samples.py`) and `samples/output/` the results: the Excel report, 7 invoices (one held back for a typo in its quantity) with the register, and 13 certificates (one duplicate and one blank name skipped).

## Tests

```bash
pip install -r requirements-dev.txt -c constraints.txt
pytest
```

97 tests, each stating *why* the behaviour matters: text money formats, day-first detection, totals rows, duplicates across files, row numbers in the issue list, an end-to-end check that the sample report's revenue matches an independent calculation from the raw files to the cent, invoice rounding and tax, held-back invoices, page breaks, certificate verification codes, names that look like Excel formulas kept as plain text in every spreadsheet and CSV, the CLI exit codes, and the three app pages (via Streamlit's `AppTest`).

## Tech

Python · pandas · openpyxl (formatted workbooks, tables, charts) · fpdf2 (PDFs) · Streamlit (web app). All dependencies pinned; transitive ones in `constraints.txt`.

Easy to extend: emailing each invoice or certificate to its recipient, watching a folder, or adding your own report sheets.
