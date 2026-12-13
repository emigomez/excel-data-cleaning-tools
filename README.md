# Excel Data Cleaning Tools

Small, practical Python tools to clean messy Excel/CSV data and turn PDF
tables into tidy spreadsheets — with a client-ready report that proves what
was fixed and that the totals still match. Everything runs locally; no
client data is uploaded anywhere.

## What it does (v3, all covered by tests)

- **Messy structure**: finds the real header row under titles/blank rows,
  processes **all visible Excel sheets**, reports hidden sheets and formula
  cells (values are kept, formulas are not), removes repeated header rows
  and ghost columns from trailing delimiters.
- **Duplicates**: exact duplicates and duplicates by email are removed;
  **fuzzy duplicates** (same customer with a typo, e.g. `Ana García` /
  `Ana Garsía`) are listed in a `POSIBLES_DUPLICADOS` sheet with a score
  and reason — never deleted automatically.
- **Contacts/CRM**: trims invisible characters, turns disguised nulls
  (`N/A`, `null`, `-`, `sin datos`…) into real blanks, fixes emails with
  spaces, validates email syntax, normalizes international phones to
  `+<country><number>` (extensions kept, per-row country supported),
  normalizes country names to ISO codes, unifies name/city capitalization
  without breaking `McDonald` or `ACME SL`, and can split first/last name,
  city/postal code, or a mixed contact column (originals always kept).
- **Money and dates**: parses European and US amounts (`1.234,56 €`,
  `$1,234.56`, accounting negatives) without destroying thousands, detects
  mixed currencies into their own column (no silent FX conversion),
  percentages as points (`12,5%` → `12.5`), and unifies dates to ISO —
  including `3 ene 2026` / `Jan 4, 2026` — auto-detecting day/month vs
  month/day per column and flagging ambiguous or invalid dates instead of
  guessing.
- **Products/finance**: SKUs uppercased (repeated SKUs flagged, kept as
  possible variants), stock as integers, IBAN check-digit validation,
  postal codes keep leading zeros, bank-statement total rows are kept and
  flagged so they are not double-counted.
- **PDF**: extracts tables with pdfplumber, merges same-structure tables
  across pages (repeated headers removed), warns on complex merged tables,
  and stops with a clear OCR message on scanned PDFs instead of delivering
  garbage.
- **File operations**: merge several files with a `archivo_origen` column,
  split into one sheet per value of a column, pivot summary
  (count + sum), and CSV/XLSX/JSON/XML in, XLSX/CSV/JSON out.
- **Deliverable**: `RESUMEN` in plain language, cleaned data with filters
  and frozen headers, `INFORME_CAMBIOS` with before/after totals,
  `POSIBLES_DUPLICADOS` and `FILAS_REVISAR` for anything doubtful —
  doubtful cells are always kept, never silently dropped.

## Usage

```bash
pip install pandas openpyxl pdfplumber
python clean_data.py input.csv output.xlsx
python clean_data.py input.xlsx output.xlsx            # all visible sheets
python clean_data.py input.xlsx output.xlsx --hoja Clients
python clean_data.py input.pdf output.xlsx             # --pdf-origen adds page
python clean_data.py jan.csv feb.csv output.xlsx --fusionar
python clean_data.py clients.csv output.xlsx --dividir-por ciudad
python clean_data.py sales.csv output.xlsx --resumen-por ciudad --resumen-valor importe
python clean_data.py clients.csv output.xlsx --separar-nombre --separar-ciudad-cp
```

Useful flags: `--numeros eu|us|auto`, `--fechas dmy|mdy|auto`,
`--pais US` (default country for national phone numbers), `--sin-dedupe`,
`--sin-fuzzy`, `--fuzzy-umbral 0.9`.

## Tests

```bash
python3 -m unittest discover -s tests -v
```

17 tests: unit cases, realistic client scenarios (dirty CRM, product list,
bank statement, invoices), displaced headers, multi-sheet workbooks,
merge/split/pivot, JSON/XML, multi-page bank-statement PDF, scanned-PDF
detection, and public datasets (Titanic, UCI Wine Quality, UCI Bank
Marketing, UCI Online Retail) when present locally.

## Examples (fictional data)

- `examples/customers_before_messy.csv` — duplicates, mixed formats,
  European amounts, inconsistent phones and dates.
- `examples/customers_after_clean.csv` — the same data, cleaned.

## ¿Hablas español?

Herramientas para limpiar Excel/CSV y convertir tablas de PDF a Excel,
con formatos de España y Latinoamérica (importes con coma, fechas
dd/mm/aaaa, teléfonos, IVA) e informe de cambios en cada entrega.
