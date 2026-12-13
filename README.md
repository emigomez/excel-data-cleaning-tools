# Excel Data Cleaning Tools

Small, practical Python tools to clean messy Excel/CSV data and turn
PDF tables into tidy spreadsheets — with a change report that proves
what was fixed and that the totals still match.

## What it does

- Removes exact duplicate rows and duplicates by email
- Trims extra spaces and unifies name/city capitalization
- Normalizes emails and phone numbers (Spanish +34 prefix)
- Parses European amounts (`1.234,56 €`) into real numbers
- Unifies mixed date formats into ISO `YYYY-MM-DD`
- Writes the cleaned data plus a `INFORME_CAMBIOS` (change report) sheet

Everything runs locally. No client data is uploaded anywhere.

## Usage

```bash
pip install pandas openpyxl
python clean_data.py input.csv output.xlsx
python clean_data.py input.xlsx output.xlsx --hoja Sheet1
```

## Examples (fictional data)

- `examples/customers_before_messy.csv` — duplicates, mixed formats,
  European amounts, inconsistent phones and dates.
- `examples/customers_after_clean.csv` — the same data, cleaned.

## ¿Hablas español?

Herramientas para limpiar Excel/CSV y convertir tablas de PDF a Excel,
con formatos de España y Latinoamérica (importes con coma, fechas
dd/mm/aaaa, teléfonos, IVA) e informe de cambios en cada entrega.
