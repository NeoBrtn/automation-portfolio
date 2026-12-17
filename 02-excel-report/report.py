"""Turn messy sales exports from several shops into one clean, formatted Excel report.

    python report.py                 # input/*.csv -> output/sales_report.xlsx
    python report.py --out my.xlsx

Every rejected or corrected row is listed on an "Issues" sheet with the reason,
so nothing disappears silently.
"""

from __future__ import annotations

import argparse
import csv
import io
import re
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

HERE = Path(__file__).parent

# The product catalog: the reference every row is matched against.
CATALOG = [
    "Café en grains 1kg", "Thé vert 100g", "Mug céramique", "Théière fonte",
    "Chocolat noir 70%", "Coffret dégustation", "Filtres papier x100", "Moulin à café",
]
CATALOG_LOOKUP = {name.casefold(): name for name in CATALOG}


@dataclass
class Source:
    """How to read one shop's export. Adding a shop means adding one of these."""
    shop: str
    filename: str
    encoding: str
    delimiter: str
    columns: dict[str, str]  # their header -> our field


SOURCES = [
    Source("Nancy", "ventes_nancy.csv", "utf-8-sig", ";",
           {"N° ticket": "ticket", "Date": "date", "Produit": "product", "Qté": "qty", "Prix unitaire": "unit_price"}),
    Source("Metz", "sales_metz.csv", "utf-8", ",",
           {"order_id": "ticket", "date": "date", "product": "product", "quantity": "qty", "unit_price": "unit_price"}),
    Source("Epinal", "export_epinal.csv", "cp1252", ",",
           {"Order #": "ticket", "Order Date": "date", "Item": "product", "Qty": "qty", "Price (€)": "unit_price"}),
]


class RowError(ValueError):
    pass


def parse_date(text: str) -> datetime:
    text = text.strip()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y"):
        try:
            return datetime.strptime(text, fmt)
        except ValueError:
            continue
    raise RowError(f"unreadable date '{text}'")


def parse_number(text: str) -> float:
    cleaned = re.sub(r"[€\s\u00a0]", "", text or "").replace(",", ".")
    if not cleaned:
        raise RowError("empty number")
    try:
        return float(cleaned)
    except ValueError:
        raise RowError(f"not a number '{text}'") from None


def parse_product(text: str) -> str:
    key = " ".join((text or "").split()).casefold()
    if key not in CATALOG_LOOKUP:
        raise RowError(f"unknown product '{text.strip()}'")
    return CATALOG_LOOKUP[key]


def load(source: Source, input_dir: Path) -> tuple[list[dict], list[dict]]:
    rows, issues = [], []
    raw = (input_dir / source.filename).read_text(encoding=source.encoding)
    reader = csv.DictReader(io.StringIO(raw), delimiter=source.delimiter)
    seen: dict[tuple, int] = {}
    for record in reader:
        line_no = reader.line_num
        raw_line = source.delimiter.join(v or "" for v in record.values())

        def issue(reason: str) -> None:
            issues.append({"shop": source.shop, "file": source.filename, "line": line_no,
                           "raw": raw_line, "issue": reason})

        values = {field: (record.get(col) or "").strip() for col, field in source.columns.items()}
        if not any(values.values()):
            continue  # fully empty line
        if values["product"] == "" and "TOTAL" in (values["ticket"] + values["date"]).upper():
            issue("subtotal row typed into the data")
            continue
        try:
            date = parse_date(values["date"])
            product = parse_product(values["product"])
            if not values["qty"]:
                raise RowError("missing quantity")
            qty = int(parse_number(values["qty"]))
            unit_price = parse_number(values["unit_price"])
        except RowError as exc:
            issue(str(exc))
            continue

        key = (values["ticket"], product)
        if key in seen:
            issue(f"duplicate of line {seen[key]}: same ticket and product (imported twice)")
            continue
        seen[key] = line_no

        rows.append({"ticket": values["ticket"], "date": date, "month": date.strftime("%Y-%m"), "shop": source.shop,
                     "product": product, "qty": qty, "unit_price": unit_price,
                     "revenue": round(qty * unit_price, 2),
                     "type": "Return" if qty < 0 else "Sale"})
    return rows, issues


# ---------- Excel formatting ----------

NAVY = "1F3A5F"
HEADER_FILL = PatternFill("solid", fgColor=NAVY)
HEADER_FONT = Font(bold=True, color="FFFFFF")
TITLE_FONT = Font(bold=True, size=16, color=NAVY)
THIN = Side(style="thin", color="D0D7E2")
EUR = '#,##0.00 "€"'


def style_header(ws, row: int, first_col: int, last_col: int) -> None:
    for col in range(first_col, last_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill, cell.font = HEADER_FILL, HEADER_FONT
        cell.alignment = Alignment(horizontal="center")


def write_block(ws, top: int, left: int, df: pd.DataFrame, money_cols=(), total_row=False) -> int:
    """Write a DataFrame with a styled header. Returns the last row used."""
    for j, name in enumerate(df.columns):
        ws.cell(row=top, column=left + j, value=str(name))
    style_header(ws, top, left, left + len(df.columns) - 1)
    for i, record in enumerate(df.itertuples(index=False), start=1):
        for j, value in enumerate(record):
            cell = ws.cell(row=top + i, column=left + j, value=value)
            cell.border = Border(bottom=THIN)
            if df.columns[j] in money_cols:
                cell.number_format = EUR
    last = top + len(df)
    if total_row:
        for j in range(len(df.columns)):
            ws.cell(row=last, column=left + j).font = Font(bold=True)
    return last


def build_workbook(data: pd.DataFrame, issues: pd.DataFrame, out: Path) -> None:
    wb = Workbook()

    # --- Summary ---
    ws = wb.active
    ws.title = "Summary"
    ws.sheet_view.showGridLines = False
    ws["A1"] = "Sales report: all shops"
    ws["A1"].font = TITLE_FONT
    ws["A2"] = (f"{data['date'].min():%d/%m/%Y} to {data['date'].max():%d/%m/%Y} · "
                f"generated {datetime.now():%d/%m/%Y %H:%M}")
    ws["A2"].font = Font(italic=True, color="666666")

    sales = data[data["type"] == "Sale"]
    kpis = [
        ("Net revenue", round(data["revenue"].sum(), 2), EUR),
        ("Units sold", int(sales["qty"].sum()), "#,##0"),
        ("Sales lines", len(sales), "#,##0"),
        ("Returns", len(data) - len(sales), "#,##0"),
        ("Rows rejected", len(issues), "#,##0"),
    ]
    for j, (label, value, fmt) in enumerate(kpis):
        col = 1 + j * 2
        ws.cell(row=4, column=col, value=label).font = Font(color="666666")
        cell = ws.cell(row=5, column=col, value=value)
        cell.font, cell.number_format = Font(bold=True, size=14, color=NAVY), fmt

    # Revenue by month x shop, with totals
    pivot = data.pivot_table(index="month", columns="shop", values="revenue", aggfunc="sum", fill_value=0)
    pivot["Total"] = pivot.sum(axis=1)
    pivot.loc["Total"] = pivot.sum()
    pivot = pivot.round(2).reset_index().rename(columns={"month": "Month"})
    ws["A7"] = "Revenue by month and shop"
    ws["A7"].font = Font(bold=True, size=12)
    last = write_block(ws, 8, 1, pivot, money_cols=set(pivot.columns) - {"Month"}, total_row=True)

    chart = BarChart()
    chart.type, chart.grouping, chart.overlap = "col", "stacked", 100
    chart.title, chart.y_axis.title = "Revenue by month", "€"
    shops = len(pivot.columns) - 2
    chart.add_data(Reference(ws, min_col=2, max_col=1 + shops, min_row=8, max_row=last - 1), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=1, min_row=9, max_row=last - 1))
    chart.height, chart.width = 7.5, 16
    ws.add_chart(chart, "H7")

    # Top products
    top = (sales.groupby("product", as_index=False)
           .agg(Units=("qty", "sum"), Revenue=("revenue", "sum"))
           .sort_values("Revenue", ascending=False)
           .rename(columns={"product": "Product"}))
    start = last + 3
    ws.cell(row=start - 1, column=1, value="Products by revenue").font = Font(bold=True, size=12)
    write_block(ws, start, 1, top, money_cols={"Revenue"})

    for col, width in zip("ABCDEFGHI", (22, 14, 14, 14, 14, 3, 3, 3, 3)):
        ws.column_dimensions[col].width = width

    # --- Data ---
    wd = wb.create_sheet("Data")
    cols = ["ticket", "date", "shop", "product", "qty", "unit_price", "revenue", "type"]
    wd.append([c.replace("_", " ").title() for c in cols])
    for record in data[cols].itertuples(index=False):
        wd.append(list(record))
    for row in wd.iter_rows(min_row=2):
        row[1].number_format = "dd/mm/yyyy"
        row[5].number_format = row[6].number_format = EUR
    table = Table(displayName="Sales", ref=f"A1:{get_column_letter(len(cols))}{wd.max_row}")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    wd.add_table(table)
    wd.freeze_panes = "A2"
    for col, width in zip("ABCDEFGH", (10, 12, 10, 24, 8, 12, 12, 10)):
        wd.column_dimensions[col].width = width

    # --- Issues ---
    wi = wb.create_sheet("Issues")
    wi.append(["Shop", "File", "Line", "Raw content", "Issue"])
    for record in issues.itertuples(index=False):
        wi.append(list(record))
    style_header(wi, 1, 1, 5)
    wi.freeze_panes = "A2"
    for col, width in zip("ABCDE", (10, 20, 7, 50, 50)):
        wi.column_dimensions[col].width = width

    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--input", type=Path, default=HERE / "input")
    parser.add_argument("--out", type=Path, default=HERE / "output" / "sales_report.xlsx")
    args = parser.parse_args()

    all_rows, all_issues = [], []
    for source in SOURCES:
        rows, issues = load(source, args.input)
        print(f"{source.shop:7} {len(rows):4} rows kept, {len(issues):2} rejected")
        all_rows += rows
        all_issues += issues

    data = pd.DataFrame(all_rows).sort_values(["date", "shop"]).reset_index(drop=True)
    issues = pd.DataFrame(all_issues, columns=["shop", "file", "line", "raw", "issue"])
    build_workbook(data, issues, args.out)
    print(f"Report written to {args.out}")


if __name__ == "__main__":
    main()
