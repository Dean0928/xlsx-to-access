"""Generate synthetic data only. Run from the repository root."""
from pathlib import Path
from datetime import date
from openpyxl import Workbook

folder = Path("data/incoming")
folder.mkdir(parents=True, exist_ok=True)
book = Workbook()
sheet = book.active
sheet.title = "Orders"
sheet.append(["c-file-name", "c-valid-from-date", "订单 编号", "Paid"])
sheet.append(["0001", date(2026, 1, 2), 12.5, True])
sheet.append(["0002", date(2026, 1, 3), 24, False])
sheet = book.create_sheet("Items")
sheet.append(["SKU", "Description"])
sheet.append(["DEMO-A", "Synthetic item only"])
book.save(folder / "demo.xlsx")
print(folder / "demo.xlsx")
