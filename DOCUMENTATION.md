# P6 — PDF to Excel Conversion Pipeline: Full Documentation

I am Muhammad Hashir. This document explains my PDF to Excel conversion project in full detail. It covers the problem, the sample data, the extraction method, the database, the checks, and the honest limits.

The short README in this repo gives the quick summary. This file gives the complete detail behind it.

One point comes first. The supplier and all five buyers in this sample are fictional. I generated the five invoice PDFs myself for this sample. What is real is the pipeline. The extractor reads only the PDF text. It never sees the generator's numbers. Every total in the workbook is checked back against the PDF it came from.

## 1. Overview

I built a pipeline that converts invoice PDFs into one structured Excel workbook. It reads every line item from each PDF. It stores the lines and the invoice totals in a small database. It then builds a workbook with three data sheets and a read-me sheet.

The sample run converted:

- 5 SAMPLE invoice PDFs, INV-2026-001 to INV-2026-005.
- 20 line items in total.
- A grand total of PKR 184,457.60 across all five invoices.

Nothing was re-typed. Code read the PDFs, and code built the sheet. The totals printed on each PDF act as a checksum. If the extracted lines do not sum to the printed subtotal, the checks fail loudly instead of shipping a wrong sheet.

The extraction method is word-box parsing with PyMuPDF. I group the raw words on each page into rows by their vertical position. A row whose last three tokens are an integer, a money value, and a money value is a line item. Everything else is ignored by construction. That includes the table header, the thank-you note, and the PAID stamp on INV-2026-003.

This is a SAMPLE delivery. The fictional invoices prove the method. On a real order, the same pipeline runs on the client's own PDFs.

## 2. Business problem

Invoices and reports arrive as PDFs. Somebody then re-types every line into Excel by hand. That is slow. Worse, it is risky. One mistyped zero ruins a month's accounts, and nobody notices until the totals refuse to reconcile.

The business question behind this project is simple:

> Turn this pile of invoice PDFs into a spreadsheet I can actually total, filter and reconcile, without re-typing anything.

There are four needs inside that one question:

1. Every line item, not just the totals. A totals-only sheet cannot be filtered by item, buyer, or date.
2. Numbers as numbers. Quantities, unit prices, and amounts must land in Excel as values that sum, not as text that looks like money.
3. Proof against the source. The sheet must show that its line sums match the totals printed on the PDFs. Trust comes from reconciliation, not from a promise.
4. No manual cleanup per document. Stamps, footers, and notes on real PDFs must be ignored by the method itself, not by a hand-kept blocklist that breaks on the next batch.

## 3. What it delivers

This project delivers four things.

First, the Excel workbook: `outputs/invoices_SAMPLE.xlsx`. It is committed in this repo. It has four sheets:

- `Lines` — every line item from every invoice. 20 data rows plus a header, in an Excel Table named `Lines`. Columns: Invoice No, Date, Buyer, Item, Qty, Unit Price (PKR), Amount (PKR). Money columns use the `#,##0.00` number format.
- `Invoices` — one row per invoice. 5 data rows plus a header. Columns: Invoice No, Date, Buyer, Subtotal (PKR), Tax 18% (PKR), Total (PKR). These values are exactly as printed on each PDF.
- `Summary` — one row per invoice, plus a GRAND TOTAL row. Columns: Invoice No, Lines, Line-sum (PKR, formula), PDF total (PKR), Match? The line count is a live COUNTIF formula over the Lines sheet. The line-sum is a live SUMIF formula. Match? compares line-sum plus the tax printed on that invoice against the PDF total, and reads OK or CHECK.
- `Read-me` — 13 rows of plain notes. What the file is, the SAMPLE label, how the sheets relate, and how to re-run and verify.

Second, the extracted database: `data/processed/extracted.db`. It is a SQLite file with two tables, `invoices` and `lines`. This file is local-only. It is not in this repo. The schema is in `sql/schema.sql`, and the extractor rebuilds the database from the PDFs on each run.

Third, the sample input itself: the five PDFs in `data/raw/`, committed in this repo. Anyone can open a PDF, read its printed total, and compare it with the workbook. That openness is deliberate. The proof should not need my machine.

Fourth, the reproducible code in `src/`:

- `src/make_sample_pdfs.py` — generates the five SAMPLE PDFs with reportlab.
- `src/extract.py` — the pipeline. Word-box rows become line items and totals in the database.
- `src/build_excel.py` — builds the workbook from the database.
- `src/checks.py` — 25 data-quality checks as code.

There is also `screenshots/summary.png`, a render of the Summary sheet from the live workbook, and `PACKAGE-NOTE.md`, which describes how I package this work as a service: three tiers, what is not included, and the delivery promise.

## 4. Data

The input data is five SAMPLE invoice PDFs in `data/raw/`:

| File | Date on PDF | Buyer on PDF | Lines | Total (PKR) |
|---|---|---|---|---|
| INV-2026-001.pdf | 05 Oct 2026 | Al-Noor Book Depot, Hyderabad | 4 | 25,204.80 |
| INV-2026-002.pdf | 09 Oct 2026 | City School Stationery Store, Lahore | 3 | 29,264.00 |
| INV-2026-003.pdf | 14 Oct 2026 | Bright Future Academy, Karachi | 5 | 42,362.00 |
| INV-2026-004.pdf | 19 Oct 2026 | Al-Noor Book Depot, Hyderabad | 2 | 44,958.00 |
| INV-2026-005.pdf | 26 Oct 2026 | Home Office Solutions, Islamabad | 6 | 42,668.80 |

The supplier on every PDF is Karachi Office Supplies. The supplier and all buyers are fictional. I generated the PDFs on 2 November 2026 with `src/make_sample_pdfs.py`, using reportlab. The invoice dates printed on the PDFs run from 05 Oct 2026 to 26 Oct 2026.

Each PDF has the same shape:

- Supplier name and address at the top.
- Invoice number, date, and "Bill to" buyer.
- An item table: Item, Qty, Unit Price (PKR), Amount (PKR).
- Three totals rows: Subtotal, Sales Tax (18%), TOTAL.
- A thank-you note with payment terms.

INV-2026-003 also carries a "PAID - Thank you" stamp. That stamp is a test. The extractor must ignore it, and the checks prove no PAID text leaked into the lines.

The generator computes each amount as quantity times unit price. Tax is 18% of the subtotal, rounded to two decimals per invoice. Total is subtotal plus tax. Those computed values are printed on the PDF. The extractor then reads them back from the PDF text only. It never imports the generator and never sees its numbers.

Across the five invoices: 20 line items, 321 total quantity across all lines, subtotals summing to PKR 156,320.00, tax summing to PKR 28,137.60, and a grand total of PKR 184,457.60.

The data dictionary is in `data/README.md`. No real business data is involved anywhere in this project. The word SAMPLE stays on the workbook file name and inside the workbook.

## 5. Architecture / pipeline

The pipeline has three main steps, plus the sample generator before them.

Step 0 — Generate the sample. `src/make_sample_pdfs.py` writes the five PDFs to `data/raw/` with reportlab. This step exists only for the sample. A real order skips it and starts from the client's PDFs. reportlab is in `requirements.txt` for this step only. It is not needed to convert client PDFs.

Step 1 — Extract. `src/extract.py` opens each PDF in `data/raw/` with PyMuPDF, in sorted file order. For each page, it takes the word boxes: each word with its position. It groups words into rows by vertical position, rounding the top coordinate into buckets of 3 points. Inside a row, words are ordered left to right. Each row becomes one line of text tokens.

Then each row is classified by pattern:

- A row containing an invoice number like INV-2026-001 sets the invoice number.
- A row starting with "Date:" sets the date.
- A row starting with "Bill to:" sets the buyer.
- A two-token row starting with "Subtotal" sets the subtotal.
- A two-token row starting with "TOTAL" sets the total.
- A row starting with "Sales Tax" sets the tax, from its last token.
- A row whose last three tokens are an integer, a money value, and a money value is a line item. Everything before those three tokens is the description.

Any other row is ignored. Headers, notes, and stamps fail every pattern, so they never reach the data.

If a PDF ends without an invoice number, date, buyer, at least one item, and all three totals, the extractor raises an error naming the file and what was missing. A half-parsed invoice never enters the database quietly.

The extractor then rebuilds the database. It deletes any existing `data/processed/extracted.db`, creates the two tables, and inserts the invoices and lines. A re-run replaces the store. It does not append duplicates.

Step 2 — Build the workbook. `src/build_excel.py` reads the database with openpyxl and writes the four sheets. Lines are ordered by invoice number, then by their stored row order, which is the order they appeared on the PDF. Each line row also carries its invoice date and buyer, so the Lines sheet can be filtered without joining back to the Invoices sheet.

Step 3 — Check. `src/checks.py` reopens the workbook and re-reads the PDF totals straight from PDF text, without using the extractor. It runs 25 checks and exits with a non-zero code on any failure.

The flow looks like this:

```text
data/raw/INV-2026-00*.pdf  (5 SAMPLE PDFs, in repo)
        |
        v
src/extract.py  (PyMuPDF word boxes, row patterns)
        |
        v
data/processed/extracted.db  (SQLite, local-only)
        |
        v
src/build_excel.py  (openpyxl)
        |
        v
outputs/invoices_SAMPLE.xlsx  (Lines + Invoices + Summary + Read-me)
        |
        v
src/checks.py  (25 checks, incl. re-reading PDF text)
```

Why word boxes and not a table finder: on these PDFs, PyMuPDF's table finder mangled the money columns. Spaces were stripped and decimals were split. Row-grouping the raw word boxes parsed every figure exactly. I kept the method that survived a head-to-head test on the actual input.

## 6. Database design

The database is SQLite. It has two tables. The schema is documented in `sql/schema.sql` and created by `src/extract.py`:

```sql
CREATE TABLE invoices (
    invoice_no TEXT PRIMARY KEY,
    date TEXT,
    buyer TEXT,
    subtotal REAL,
    tax REAL,
    total REAL
);

CREATE TABLE lines (
    invoice_no TEXT,
    description TEXT,
    qty INTEGER,
    unit_price REAL,
    amount REAL
);
```

Table 1: `invoices` — one row per PDF.

| Column | Type | Meaning |
|---|---|---|
| `invoice_no` | TEXT, primary key | Invoice number as printed, for example INV-2026-001. |
| `date` | TEXT | Invoice date as printed, for example 05 Oct 2026. |
| `buyer` | TEXT | Buyer name and city as printed. |
| `subtotal` | REAL | Sum of line amounts, PKR, as printed. |
| `tax` | REAL | Sales tax, PKR, as printed. |
| `total` | REAL | Subtotal plus tax, PKR, as printed. |

Table 2: `lines` — one row per extracted line item.

| Column | Type | Meaning |
|---|---|---|
| `invoice_no` | TEXT | Invoice this line belongs to. |
| `description` | TEXT | Item description as printed. |
| `qty` | INTEGER | Quantity. |
| `unit_price` | REAL | Unit price, PKR. |
| `amount` | REAL | Quantity times unit price, PKR, as printed. |

Design choices, stated plainly:

- The invoice number is the primary key. One PDF, one invoice row. A duplicate invoice number would fail on insert instead of doubling silently.
- The `lines` table has no primary key and no enforced foreign key. The link to `invoices` is by `invoice_no` value. The checks prove every line's invoice number exists in the workbook's Invoices sheet. For a store this size, that check carries the weight a constraint would.
- Dates are stored as printed text, not converted to ISO dates. The sheet shows what the PDF shows. Sorting by date is not a need in this sample. A client who needs date arithmetic gets a parsed date column added as a clear extra step.
- Money is stored as REAL values in PKR, read from the printed figures. Amounts are stored as printed, not recomputed. The checks then prove each printed amount equals quantity times unit price. Storing the printed value and checking it is stronger than storing my own recomputation.
- Tax is read from each PDF, never assumed. The extractor takes the printed tax figure. The 18% rate is a fact of these sample PDFs, not a rule baked into the extractor.

One honest code note: `src/extract.py` creates the tables from schema text inside the script. It does not read `sql/schema.sql`. The two match today, and the SQL file documents the design. But they are two copies of one schema, so a future schema change must be made in both places. I have left the code untouched in this documentation pass and note it here.

The database file is not in this repo. The PDFs and the workbook are in the repo, and the extractor rebuilds the database from the PDFs in seconds.

## 7. Transformation & analysis logic

The heart of this project is the row-pattern logic in `src/extract.py`. Here it is in full.

Money pattern. A money token must match this shape: one to three digits, then optional comma groups of three digits, then an optional decimal part of one or two digits. So `480`, `1,250`, `1,250.5`, and `1,250.50` all parse. `1,25.00` does not, because the comma group is wrong. Plain text does not.

That pattern carries a fix worth stating. The old pattern required exactly two decimals. Whole-rupee and one-decimal amounts, which real invoices print, silently failed to parse. The current pattern accepts all three forms, and a check guards the fix: it feeds whole, one-decimal, two-decimal, and invalid tokens through the parser and asserts the results.

Quantity pattern. A quantity token is digits only. That is what separates the quantity column from the money columns in a row.

Line item rule. A row is a line item when it has at least four tokens and its last three tokens are: integer, money, money. Those three are quantity, unit price, and amount. Every token before them, joined with spaces, is the description. This is why descriptions with numbers inside them still parse. "A4 Paper Ream (500 sheets)" keeps its full text, because only the last three tokens are taken as figures.

Totals rules. Subtotal and TOTAL rows must be exactly two tokens: the label and the money value. The Sales Tax row starts with the tokens "Sales" and "Tax", and its last token is the tax value. That shape lets the label carry the rate, "Sales Tax (18%)", without breaking the parse.

Header rules. The invoice number is found by pattern: INV, a four-digit year, and a three-digit number. The date is found on the "Date:" row by pattern: two digits, a three-letter month, four digits. The buyer is the text after "Bill to:".

Noise filtering. There is no blocklist. The table header row ends with "(PKR)" tokens, not money, so it fails the line rule. The thank-you note has no integer-money-money ending. The PAID stamp fails every pattern. New stamps, footers, and notes on a client's PDFs are ignored the same way, as long as they do not accidentally end with an integer and two money values.

Completeness gate. After reading a PDF, the extractor requires: invoice number, date, buyer, at least one item, and exactly the three totals. Missing any one raises an error with the file name and the partial result. The run stops. Nothing half-parsed is stored.

Workbook logic. The Summary sheet does the reconciliation in live Excel formulas:

- Lines per invoice: `COUNTIF` over the Lines sheet invoice column.
- Line-sum per invoice: `SUMIF` over the Lines sheet amount column.
- Match?: line-sum plus the tax from the Invoices sheet, looked up by invoice number, rounded to two decimals, compared with the PDF total. OK if equal, CHECK if not.
- GRAND TOTAL row: sums of the line counts, line-sums, and PDF totals.

So the workbook proves itself every time it is opened. Edit a line amount and the Match? cell flips to CHECK. That is the behaviour a client reconciling accounts actually needs.

There is no forecasting or modelling in this project. The analysis is extraction plus reconciliation. The value is that every number in the sheet traces to a printed number on a PDF, and the sheet says so in formulas, not in words alone.

## 8. Outputs

Output 1: `outputs/invoices_SAMPLE.xlsx`. This is the main deliverable, and it is committed in this repo.

- `Lines` sheet: range A1:G21. Header plus 20 line items, 7 columns, in an Excel Table named `Lines`. The first data row is INV-2026-001, 05 Oct 2026, Al-Noor Book Depot, Hyderabad, "A4 Paper Ream (500 sheets)", quantity 10, unit price PKR 850.00, amount PKR 8,500.00.
- `Invoices` sheet: range A1:F6. Header plus 5 invoices, 6 columns.
- `Summary` sheet: range A1:E7. Header, 5 invoice rows, and the GRAND TOTAL row. Line counts, line-sums, and Match? are live formulas. The PDF total column holds the printed totals as values.
- `Read-me` sheet: range A1:A13. Title plus 12 note rows.

Output 2: the local database, `data/processed/extracted.db`. Five invoice rows and 20 line rows. It is not in this repo, as explained in the Database design section.

Output 3: `screenshots/summary.png`. A render of the Summary sheet from the live workbook, made with LibreOffice on 7 November 2026. It shows each invoice's line-sum against its PDF total, all Match OK, with the grand total PKR 184,457.60. It is committed in this repo so the result can be seen without opening Excel.

The word SAMPLE stays on the workbook file name and in the Read-me sheet. The pipeline is the product. The fictional invoices are the proof.

## 9. Data-quality checks

`src/checks.py` holds 25 checks as code. I run it after extraction and workbook building, before any delivery. It prints PASS or FAIL for each check, with detail. It exits with a non-zero code if any check fails.

The checks are independent of the extractor's database wherever possible. PDF totals are re-read straight from PDF text inside the checks, then compared against the workbook. So a bug shared by the extractor and the database cannot hide.

Workbook shape checks, 7 in total:

1. Workbook has 5 invoices.
2. Workbook has 20 lines.
3. Money pattern accepts whole, one-decimal, and two-decimal amounts, and rejects invalid tokens. This guards the decimals fix.
4. Every line amount equals quantity times unit price, within half a paisa.
5. No PAID-stamp text leaked into lines.
6. No header row leaked into lines.
7. All line invoice numbers exist in the Invoices sheet.

Per-invoice checks, 3 per invoice, 15 in total. For each of the five invoices:

8. Subtotal plus tax equals total, as printed.
9. Line items sum to the PDF subtotal.
10. Workbook totals match the PDF text, re-read independently.

Summary checks, 3 in total:

11. Summary sheet has a SUMIF formula per invoice.
12. Summary grand-total row is present.
13. Grand total across invoices equals PKR 184,457.60.

That is 7 plus 15 plus 3, which is 25 checks. On the sample data, all 25 pass. The exact per-invoice figures are listed in the Results section.

Two honest notes about the checks. First, they expect this sample's exact shape: 5 invoices, 20 lines, and the grand total PKR 184,457.60. They are delivery checks for the frozen sample. A client batch gets its expectations set from that batch. Second, the PDF re-read inside the checks looks for subtotal and total figures with exactly two decimals. The sample PDFs print that form, so it works here. The extractor itself accepts whole and one-decimal amounts too. The check's re-read pattern is narrower than the extractor, and I note that plainly.

## 10. How to run / reproduce

From a fresh clone of this repo, five steps:

1. Install the dependencies: `pip install -r requirements.txt`. That installs PyMuPDF for extraction, openpyxl 3.1.2 for the workbook and checks, and reportlab 5.0.1 for regenerating the sample PDFs only.
2. Optional: regenerate the sample PDFs with `python3 src/make_sample_pdfs.py`. The five PDFs are already in the repo, so this step is only needed to prove they are reproducible, or after changing the sample data.
3. Convert: `python3 src/extract.py`. This reads every PDF in `data/raw/` and rebuilds `data/processed/extracted.db`. It prints one line per invoice with item counts and totals.
4. Rebuild the sheet: `python3 src/build_excel.py`. This writes `outputs/invoices_SAMPLE.xlsx` from the database.
5. Check the data: `python3 src/checks.py`. All 25 checks must pass. Any failure exits with a non-zero code and names the invoice or rule that failed.

If you only want the deliverable, open `outputs/invoices_SAMPLE.xlsx`. It is already in the repo. No install is needed for that.

To reuse it for a real client, replace the PDFs in `data/raw/` with the client's PDFs of the same invoice shape, then run steps 3 to 5. The workbook builder needs no changes. The checks need their expected counts and grand total set from the client's batch. For a different invoice layout, the row-pattern rules in `src/extract.py` are the one place to adapt.

## 11. Results

Here are the verified results from the sample run. I recomputed each number from the database and the workbook, and the checks re-read the PDF text independently.

Per invoice:

| Invoice | Lines | Subtotal (PKR) | Tax (PKR) | Total (PKR) |
|---|---|---|---|---|
| INV-2026-001 | 4 | 21,360.00 | 3,844.80 | 25,204.80 |
| INV-2026-002 | 3 | 24,800.00 | 4,464.00 | 29,264.00 |
| INV-2026-003 | 5 | 35,900.00 | 6,462.00 | 42,362.00 |
| INV-2026-004 | 2 | 38,100.00 | 6,858.00 | 44,958.00 |
| INV-2026-005 | 6 | 36,160.00 | 6,508.80 | 42,668.80 |
| **Total** | **20** | **156,320.00** | **28,137.60** | **184,457.60** |

Headline results:

- 5 invoices converted, 20 line items extracted.
- Grand total PKR 184,457.60, reconciled to the paisa.
- Largest invoice: INV-2026-004 at PKR 44,958.00, from only 2 lines.
- Tax rate on the PDFs: 18% sales tax, rounded per invoice. The extractor reads the printed tax figure. It does not assume the rate.
- Every invoice's lines sum to its printed subtotal. Every subtotal plus printed tax equals its printed total. The workbook totals match the PDF text on all five invoices.
- The PAID stamp on INV-2026-003 produced no line item. No header row leaked into the lines.

Checks run: `python3 src/checks.py` passes all 25 checks. Workbook shape, money pattern, line arithmetic, stamp and header exclusion, invoice references, three reconciliations per invoice, Summary formulas, grand-total row, and the grand total itself.

I also reopened the workbook independently. Lines spans A1:G21, Invoices A1:F6, Summary A1:E7, Read-me A1:A13. The Summary formulas are intact: COUNTIF for line counts, SUMIF for line-sums, and the Match? comparison with a tax lookup per invoice.

## 12. Limitations & honest notes

The sample data is fictional. The supplier, the buyers, and the numbers were generated for this sample. No real business's invoices are involved. The pipeline, the checks, and the workbook structure are the product. The numbers exist to prove them.

One invoice layout. The row-pattern rules are written for this invoice shape: a "Bill to:" line, an item table ending each row with quantity, unit price, and amount, and Subtotal, Sales Tax, and TOTAL rows. A different layout is the one place to adapt, in `src/extract.py`. The database, workbook builder, and check structure carry over.

Text-layer PDFs only. Scanned or image-only PDFs have no text for PyMuPDF to read. OCR is a separate service, quoted on seeing a sample page. This pipeline will fail its completeness gate on such a PDF rather than guessing, which is the safe failure.

The invoice number and date patterns are specific. Invoice numbers must look like INV-2026-001. Dates must look like 05 Oct 2026, on a row starting with "Date:". A client whose documents use another format needs those patterns adjusted. That is a small, known change, stated here instead of discovered later.

Quantities must be whole numbers. A line with a fractional quantity, such as 2.5 kg, would fail the integer token rule and be skipped, and then the subtotal reconciliation would catch the missing line. The check would fail loudly. Supporting fractional quantities is an adaptation, not a silent fix.

Descriptions are joined from word tokens with single spaces. Original spacing and line breaks inside a description are not preserved. For invoice items, that is fine. It would matter for documents where exact text layout is the deliverable.

The Invoices sheet header says "Tax 18% (PKR)". That label is fixed text in the workbook builder. The tax values themselves are read from each PDF, never assumed. But if a client's PDFs carried a different rate, the header label would need changing to match. I note it so nobody trusts the label over the figures.

The schema lives in two places: `sql/schema.sql` and inside `src/extract.py`. They match today. A future change must update both. The extractor does not read the SQL file.

The checks expect this sample's exact counts and grand total, and their PDF re-read expects two-decimal printed totals. Both are delivery checks for the frozen sample. A client batch sets its own expectations.

The database file is not in this repo. A fresh clone has the PDFs, the workbook, the screenshot, and the code. Running the extractor rebuilds the database from the PDFs.

## 13. File structure

Files in this repo:

```text
p6-pdf-to-excel-conversion/
├── .gitignore                  # keeps caches and virtualenvs out of the repo
├── LICENSE                     # proprietary licence
├── PACKAGE-NOTE.md             # service tiers and what is not included
├── README.md                   # short project summary
├── DOCUMENTATION.md            # this full documentation
├── requirements.txt            # PyMuPDF, openpyxl, reportlab (sample only)
├── data/
│   ├── README.md               # data note and data dictionary
│   └── raw/
│       ├── .gitkeep            # keeps the raw folder in the repo
│       ├── INV-2026-001.pdf    # SAMPLE invoice, 4 lines
│       ├── INV-2026-002.pdf    # SAMPLE invoice, 3 lines
│       ├── INV-2026-003.pdf    # SAMPLE invoice, 5 lines, PAID stamp
│       ├── INV-2026-004.pdf    # SAMPLE invoice, 2 lines
│       └── INV-2026-005.pdf    # SAMPLE invoice, 6 lines
├── outputs/
│   ├── .gitkeep                # keeps the outputs folder in the repo
│   └── invoices_SAMPLE.xlsx    # the deliverable workbook
├── screenshots/
│   └── summary.png             # Summary sheet render, all Match OK
├── sql/
│   └── schema.sql              # invoices + lines schema
└── src/
    ├── build_excel.py          # builds the workbook from the DB
    ├── checks.py               # 25 data-quality checks
    ├── extract.py              # word-box extraction pipeline
    └── make_sample_pdfs.py     # generates the SAMPLE PDFs
```

Local-only files, generated by running the code, not in the repo:

```text
data/processed/extracted.db   # SQLite store (5 invoices, 20 lines)
```

The PDFs and the workbook are the generated files that are committed. The PDFs are the auditable input. The workbook is the deliverable. Both belong in the repo where a buyer can check one against the other.
