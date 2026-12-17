"""Generate three deliberately messy CSV exports, as three shops' tills would produce them.

Each shop uses its own column names, separator, date format and decimal style,
and the files contain duplicates, blank lines, typos and missing values,
which is what real client files look like.
"""

import random
from datetime import date, timedelta
from pathlib import Path

random.seed(42)
OUT = Path(__file__).parent / "input"
OUT.mkdir(exist_ok=True)

PRODUCTS = {
    "Café en grains 1kg": 18.90,
    "Thé vert 100g": 7.50,
    "Mug céramique": 12.00,
    "Théière fonte": 39.90,
    "Chocolat noir 70%": 4.20,
    "Coffret dégustation": 29.00,
    "Filtres papier x100": 3.90,
    "Moulin à café": 54.00,
}
START = date(2026, 7, 1)


def random_sales(n, prefix):
    for i in range(n):
        d = START + timedelta(days=random.randint(0, 152))  # Jul -> Nov
        product = random.choice(list(PRODUCTS))
        qty = random.choices([1, 2, 3, 4, 6], weights=[50, 25, 12, 8, 5])[0]
        yield f"{prefix}{10000 + i}", d, product, qty, PRODUCTS[product]


def messy_name(name):
    """Inconsistent casing and stray spaces, like manual entry."""
    r = random.random()
    if r < 0.1:
        return name.upper()
    if r < 0.2:
        return f"  {name.lower()} "
    return name


# Nancy: French Excel export (semicolons, decimal commas, dd/mm/yyyy)
lines = ["N° ticket;Date;Produit;Qté;Prix unitaire"]
for t, d, p, q, price in random_sales(420, "N"):
    lines.append(f"{t};{d:%d/%m/%Y};{messy_name(p)};{q};{price:.2f}".replace(".", ","))
lines.insert(50, "")                                  # blank line
lines.insert(120, ";TOTAL;;;")                         # someone's subtotal row
lines.append(lines[10])                               # duplicate
(OUT / "ventes_nancy.csv").write_text("\n".join(lines) + "\n", encoding="utf-8-sig")

# Metz: clean-ish ISO export, but with a block imported twice and a missing quantity
lines = ["order_id,date,product,quantity,unit_price"]
for t, d, p, q, price in random_sales(380, "M"):
    lines.append(f"{t},{d:%Y-%m-%d},{messy_name(p)},{q},{price:.2f}")
lines += lines[200:206]                               # an import that ran twice
parts = lines[77].split(",")
parts[3] = ""                                         # missing quantity
lines[77] = ",".join(parts)
(OUT / "sales_metz.csv").write_text("\n".join(lines) + "\n", encoding="utf-8")

# Epinal: mixed date formats, prices typed as "12,50 €", returns as negative qty
lines = ["Order #,Order Date,Item,Qty,Price (€)"]
for i, (t, d, p, q, price) in enumerate(random_sales(300, "E")):
    ds = f"{d:%d/%m/%Y}" if i % 3 else f"{d:%Y-%m-%d}"
    if i % 41 == 0:
        q = -1                                        # a customer return
    lines.append(f'{t},{ds},{messy_name(p)},{q},"{price:.2f} €"'.replace(".", ",", 1) if i % 2 else f"{t},{ds},{messy_name(p)},{q},{price:.2f}")
lines.append("E90001,31/13/2026,Mug céramique,1,12.00")      # impossible date
lines.append("E90002,15/10/2026,Produit inconnu,2,9.99")     # product not in catalog
(OUT / "export_epinal.csv").write_text("\n".join(lines) + "\n", encoding="cp1252")  # old Windows encoding

print("Wrote", *sorted(p.name for p in OUT.iterdir()))
