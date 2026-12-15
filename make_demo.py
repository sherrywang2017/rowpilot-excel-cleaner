"""Generate two local synthetic order exports with deliberate quality issues."""

import csv
from pathlib import Path

from openpyxl import Workbook

out = Path(__file__).parent / "examples"
out.mkdir(exist_ok=True)
head = ["Order ID", "Date", "Region", "Product", "Units", "Amount (USD)"]
items = ["USB adapter", "Thermal probe", "Sensor kit", "Test cable", "Relay module"]
rows = []
for i in range(240):
    units = 1 + (i * 7) % 12
    price = [12, 28, 45, 9, 32][i % 5]
    rows.append(
        [
            f"SO-{4100 + i}",
            f"2026-06-{i // 10 + 1:02d}",
            ["West", "North", "East", "South"][i % 4],
            " " + items[i % 5] + " ",
            str(units),
            str(units * price),
        ]
    )
a, b = rows[:120], rows[120:]
for i in range(8):
    b.insert(i * 14 + 1, a[i * 11].copy())
for i in range(3):
    b.insert(3 + i * 25, [*a[i * 8 + 4][:-1], "150"])
for i in range(4):
    b.insert(i * 28 + 7, ["", *a[i][1:]])
b.insert(8, [""] * 6)
b.insert(54, [""] * 6)
with (out / "orders-01.csv").open("w", encoding="utf-8-sig", newline="") as f:
    csv.writer(f).writerows([head, *a])
wb = Workbook()
wb.properties.creator = wb.properties.lastModifiedBy = ""
for row in [head, *b]:
    wb.active.append(row)
wb.save(out / "orders-02.xlsx")
