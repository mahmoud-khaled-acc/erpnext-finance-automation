"""Receive the test items into the test company's store. Safe to re-run.
Needs load_sales.py and keys.txt in the same folder."""
import load_sales as erp

COMPANY = "MEP Stock Test"  # never the main company
WAREHOUSE = "Stores - MST"
ITEMS = [("TST-PIPE", 500, 45), ("TST-SPRK", 200, 35), ("TST-SMOKE", 100, 120),
         ("TST-DUCT", 150, 90), ("TST-SUPP", 300, 15)]  # code, qty, rate

key, secret = (erp.HERE / "keys.txt").read_text(encoding="utf-8-sig").split()[:2]
erp.session.headers["Authorization"] = f"token {key}:{secret}"

found = erp.find("Stock Entry", [["company", "=", COMPANY],
                                 ["stock_entry_type", "=", "Material Receipt"],
                                 ["docstatus", "<", 2]], ("name", "docstatus"))
if not found:
    found = [erp.create("Stock Entry", {
        "company": COMPANY, "stock_entry_type": "Material Receipt",
        "items": [{"item_code": c, "qty": q, "basic_rate": r, "t_warehouse": WAREHOUSE}
                  for c, q, r in ITEMS]})]
name = found[0]["name"]
if found[0]["docstatus"] == 0:
    erp.submit("Stock Entry", name)

bins = erp.find("Bin", [["warehouse", "=", WAREHOUSE]], ("item_code", "actual_qty", "stock_value"))
print(f"Receipt {name}")
for b in sorted(bins, key=lambda b: b["item_code"]):
    print(f"  {b['item_code']:<10} qty {b['actual_qty']:>8,.0f}  value {b['stock_value']:>10,.2f}")
print(f"Total stock value {sum(b['stock_value'] for b in bins):,.2f}")
