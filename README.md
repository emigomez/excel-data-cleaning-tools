# Excel Data Cleaning Tools

Small, practical Python tool to clean messy Excel/CSV data and turn PDF
tables into tidy spreadsheets — with a client-ready report that proves
what was fixed and that the totals still match. Everything runs
locally; no client data is uploaded anywhere.

**Principle: a small core that works very well and is validated,
before many features that work so-so.** Only the core below is
promised. Everything else in the code is marked experimental.

## Core v1 (promised, covered by tests)

- **Messy Excel/CSV**: finds the real header row under titles/blank
  rows (or detects there is no header and keeps every row), processes
  all visible Excel sheets, reports hidden sheets and formula cells
  (values kept, formulas not), fills vertically merged cells and
  flags horizontal merges, removes repeated header rows, empty
  rows/columns and ghost columns. UTF-8, cp1252 and UTF-16 (Excel's
  export) CSVs; quoted cells with line breaks; empty, binary or
  ragged files fail with a clear message, never a silent empty output.
- **Duplicates**: exact duplicates are removed and counted. Repeated
  emails or SKUs on *different* rows are kept and flagged for review —
  never silently deleted.
- **Formats**: invisible characters and disguised nulls (`N/A`,
  `null`, `-`, `sin datos`…) cleaned; emails fixed and validated;
  international phones normalized to `+<country><number>` (extensions
  kept, per-row country supported); country names to ISO codes;
  name/city capitalization without breaking `McDonald`, `O'Brien` or
  `ACME SL`; postal codes and codes keep leading zeros.
- **Money and dates**: European and US amounts (`1.234,56 €`,
  `$1,234.56`, accounting negatives) parsed without destroying
  thousands; ambiguous amounts (`1.234` with no context) flagged, not
  guessed; mixed currencies split into their own column (no silent FX
  conversion); percentages as points; invoice money columns
  (precio unitario, base imponible, cuota IVA, subtotal, total
  factura) reconciled too, while counts (total unidades) and rates
  (tipo IVA) are not summed as money; Subtotal / Total general /
  Grand Total rows kept, excluded from report totals and checked
  against their detail sum (never double-counted);
  before/after totals reconciled in the report. Dates unified to ISO
  (including `3 ene 2026` / `Jan 4, 2026`), day/month order detected
  per column, invalid or ambiguous dates flagged instead of guessed.
- **PDF tables → Excel**: digital PDFs with ruled tables, same-
  structure tables merged across pages with repeated headers removed,
  warnings on complex merged tables. Scanned PDFs (no selectable
  text) and text-only PDFs stop with a clear, distinct message
  instead of delivering garbage. **OCR is not included.**
- **Deliverable**: `RESUMEN` in plain language, cleaned data with
  filters and frozen headers, `INFORME_CAMBIOS` with before/after
  totals, and `FILAS_REVISAR` listing every doubtful cell (original
  row, column, value, reason). Doubtful cells are always kept.
  The client's original file is never overwritten.

## Experimental (in the code, NOT promised)

Merge files (`--fusionar`), split by column (`--dividir-por`), pivot
summary (`--resumen-por`), fuzzy duplicate candidates (`--fuzzy`,
off by default), name/city/contact splitting (`--separar-*`),
JSON/XML input and JSON output. They have basic tests but are not
validated to core level and are not offered as a service until they
are. OCR is not implemented.

## Usage

```bash
pip install pandas openpyxl pdfplumber
python clean_data.py input.csv output.xlsx
python clean_data.py input.xlsx output.xlsx            # all visible sheets
python clean_data.py input.xlsx output.xlsx --hoja Clients
python clean_data.py input.pdf output.xlsx             # --pdf-origen adds page
```

Useful core flags: `--numeros eu|us|auto`, `--fechas dmy|mdy|auto`,
`--pais US` (default country for national phone numbers),
`--sin-dedupe` (keep exact duplicates, e.g. repeated measurements).

## Tests

```bash
python3 -m unittest discover -s tests -v
```

82 tests: unit cases, realistic client scenarios (dirty CRM, product
list, bank statement, invoices), edge cases (empty/binary/UTF-16 CSV,
headerless files, repeated/blank columns, quoted line breaks,
Unicode/emoji, leading-zero codes, ambiguous amounts, Subtotal /
Total-general row reconciliation, European invoice money columns
(precio unitario, base imponible, cuota IVA) reconciled without
summing counts or VAT rates as money, text starting with "=" kept as
text instead of becoming an Excel formula, E-mail/Mobile/WhatsApp
contact columns normalized (Mailing address and Mobile app left
alone), English invoice amounts (amount due, vat amount, pvp)
reconciled instead of being read as dates or tax IDs (due date and
vat number still dates/IDs, vat_rate not summed), Excel 1900 dates, merged
cells, corrupt Excel/PDF, text-only PDF, CLI guards), multi-page
bank-statement PDF, and public
datasets (Titanic, UCI Wine Quality, UCI Bank Marketing, UCI Online
Retail, Iris, Tips, Gapminder) when present locally.

## Examples (fictional data)

- `examples/customers_before_messy.csv` — duplicates, mixed formats,
  European amounts, inconsistent phones and dates.
- `examples/customers_after_clean.csv` — the same data, cleaned.

## ¿Hablas español?

Herramientas para limpiar Excel/CSV y convertir tablas de PDF a
Excel, con formatos de España y Latinoamérica (importes con coma,
fechas dd/mm/aaaa, teléfonos, IVA) e informe de cambios en cada
entrega. Núcleo v1 validado; el resto, experimental y no ofrecido.
