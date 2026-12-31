"""Generate synthetic examples; no customer or real pricing data used."""
from pathlib import Path
from openpyxl import Workbook

def create(path, data):
    wb = Workbook()
    ws = wb.active
    ws.title = "Estimate"
    ws.append(["ID", "Description", "Unit", "Quantity", "Unit price"])
    for row in data:
        ws.append(row)
    wb.save(path)

if __name__ == "__main__":
    root = Path(__file__).resolve().parent
    create(root / "before.xlsx", [
        ("001", "Concrete", "m3", 10, 100),
        ("002", "Steel", "kg", 200, 5),
        ("003", "Temporary fencing", "m", 20, 10),
        ("004", "Roof panel", "m2", 50, 20),
    ])
    create(root / "after.xlsx", [
        ("001", "Concrete", "m3", 12, 110),
        ("002", "Steel", "kg", 200, 5),
        ("004", "Roof panel", "m2", 50, 20),
        ("005", "Painting", "m2", 30, 8),
    ])
