"""Create the 5 test stock items in ERPNext. Safe to re-run.
Needs load_sales.py and keys.txt in the same folder."""
import load_sales as erp

ITEMS = [  # code, name, unit
    ("TST-PIPE", "Steel Pipe 4 inch", "Meter"),
    ("TST-SPRK", "Sprinkler Head", "Nos"),
    ("TST-SMOKE", "Smoke Detector", "Nos"),
    ("TST-DUCT", "GI Duct Sheet", "Nos"),
    ("TST-SUPP", "Steel Support", "Nos"),
]

key, secret = (erp.HERE / "keys.txt").read_text(encoding="utf-8-sig").split()[:2]
erp.session.headers["Authorization"] = f"token {key}:{secret}"

for code, name, unit in ITEMS:
    if erp.find("Item", [["name", "=", code]]):
        print(f"{code}: already exists")
        continue
    erp.create("Item", {"item_code": code, "item_name": name, "item_group": "Raw Material",
                        "stock_uom": unit, "is_stock_item": 1})
    print(f"{code}: created")
