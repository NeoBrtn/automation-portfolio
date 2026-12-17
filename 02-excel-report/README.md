# 02 · Messy CSVs → clean Excel report

![Preview](preview.png)

## The problem
Three shops each send a weekly sales export, and every file is different:

| File | Separator | Dates | Prices | Encoding | Problems |
|---|---|---|---|---|---|
| `ventes_nancy.csv` | `;` | `05/10/2026` | `12,00` | UTF-8 + BOM | blank line, a "TOTAL" row typed in, a duplicated ticket |
| `sales_metz.csv` | `,` | `2026-10-05` | `12.00` | UTF-8 | a block imported twice, a missing quantity |
| `export_epinal.csv` | `,` | both formats | `"12,00 €"` and `12.00` | Windows-1252 | an impossible date, an unknown product, returns as negative quantities |

All three use different column names and inconsistent product spelling (`MUG CÉRAMIQUE`, `  mug céramique `). Someone spends hours every month merging them by hand.

## The solution
`report.py` reads each file with its own small config (encoding, separator, column mapping), then:

- **Normalizes** dates, decimal commas, euro signs and product names (matched against the catalog regardless of case and spacing).
- **Validates** every row. Unreadable dates, unknown products and missing quantities are rejected.
- **Removes duplicates** using ticket number + product.
- **Keeps returns** (negative quantities) and labels them so they reduce revenue correctly.
- **Explains everything.** Every rejected row goes to an **Issues** sheet with its file, line number, raw content and the reason. Nothing disappears silently.

The output is [`output/sales_report.xlsx`](output/sales_report.xlsx), which has three sheets:

1. **Summary.** KPIs (net revenue, units, sales lines, returns, rejected rows), revenue by month × shop with totals, a stacked bar chart and a product ranking.
2. **Data.** Every clean row in a filterable Excel table, with proper date and € formats and a frozen header.
3. **Issues.** The 11 problem rows and why each was rejected.

```
Nancy    420 rows kept,  2 rejected
Metz     379 rows kept,  7 rejected
Epinal   300 rows kept,  2 rejected
```

## How to run
```bash
pip install pandas openpyxl
python generate_sample_data.py   # recreate the messy sample files in input/
python report.py                 # -> output/sales_report.xlsx
```

## Adapting it
A new shop or file format is one more `Source(...)` entry: file name, encoding, separator and column mapping. The same logic can also write to Google Sheets or run on a schedule, for example every Monday morning, with the report sent by email.
