"""Generate sample_stock.xlsx: fictional data in the same layout as the real workbook.

Layout: sheet "STOCK", title on rows 1-2, headers on row 3, one product per row from row 4.
"""
import random
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, PatternFill

MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
PRODUCTS = [
    "Canned Sardines 24x155g", "Jasmine Rice 10kg", "Soy Sauce 6x640ml", "Instant Noodles 30x85g",
    "Coconut Milk 24x400ml", "Green Peas 24x400g", "Luncheon Meat 24x340g", "Oyster Sauce 12x510g",
    "Rice Vermicelli 30x400g", "Sesame Oil 12x320ml", "Baked Beans 24x425g", "Condensed Milk 48x390g",
    "Curry Paste 24x200g", "Canned Tuna 48x185g", "Chili Sauce 12x340g", "Corn Kernels 24x410g",
    "Mushroom Soup 24x300g", "Peanut Butter 12x340g", "Tomato Ketchup 12x325g", "Palm Sugar 20x500g",
]


def build(path: Path, seed: int = 42):
    rng = random.Random(seed)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "STOCK"
    ws["A2"] = "2026/27 stock out (SAMPLE DATA)"
    ws["A2"].font = Font(bold=True)
    headers = ["Product", *MONTHS, "Stock bal", "Average", "Wilson's Threshold"]
    ws.append(headers)
    for cell in ws[3]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="DDEBF7")

    for name in PRODUCTS:
        base = rng.randint(150, 1500)
        sales = [max(0, int(base * rng.uniform(0.6, 1.4))) for _ in range(10)] + [None, None]
        avg = round(sum(s for s in sales if s is not None) / 10, 2)
        stock = int(avg * rng.uniform(0.3, 3.0))
        threshold = rng.choice([200, 300, 500, 800, 1000])
        ws.append([name, *sales, stock, avg, threshold])

    # A couple of messy rows, like real spreadsheets have, to show the "Remarks" section.
    ws.append(["Fish Balls 40x500g", *[300] * 10, None, None, "TBC", 300.0, 400])
    ws.append(["Rice Crackers 24x150g", *[120] * 10, None, None, 90, "#DIV/0!", 100])

    ws.column_dimensions["A"].width = 28
    wb.save(path)
    return path


if __name__ == "__main__":
    out = build(Path(__file__).with_name("sample_stock.xlsx"))
    print(f"Wrote {out}")
