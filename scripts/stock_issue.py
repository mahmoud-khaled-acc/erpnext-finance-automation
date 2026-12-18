"""Issue test items from the store to a demo project (test company only). Safe to re-run.
Needs load_sales.py and keys.txt in the same folder."""
import load_sales as erp

COMPANY = "MEP Stock Test"  # never the main company
WAREHOUSE = "Stores - MST"
PROJECT = "TST - Demo Site"
ITEMS = [("TST-PIPE", 200), ("TST-SPRK", 80), ("TST-SMOKE", 40),
         ("TST-DUCT", 60), ("TST-SUPP", 100)]  # code, qty

key, secret = (erp.HERE / "keys.txt").read_text(encoding="utf-8-sig").split()[:2]
erp.session.headers["Authorization"] = f"token {key}:{secret}"

project = erp.find("Project", [["project_name", "=", PROJECT], ["company", "=", COMPANY]])
if not project:
    project = [erp.create("Project", {"project_name": PROJECT, "company": COMPANY})]
project = project[0]["name"]

found = erp.find("Stock Entry", [["company", "=", COMPANY],
                                 ["stock_entry_type", "=", "Material Issue"],
                                 ["docstatus", "<", 2]], ("name", "docstatus"))
if not found:
    found = [erp.create("Stock Entry", {
        "company": COMPANY, "stock_entry_type": "Material Issue", "project": project,
        "items": [{"item_code": c, "qty": q, "s_warehouse": WAREHOUSE, "project": project}
                  for c, q in ITEMS]})]
name = found[0]["name"]
if found[0]["docstatus"] == 0:
    erp.submit("Stock Entry", name)

issued = -sum(e["stock_value_difference"] for e in erp.find(
    "Stock Ledger Entry", [["voucher_no", "=", name], ["is_cancelled", "=", 0]],
    ("stock_value_difference",)))
bins = erp.find("Bin", [["warehouse", "=", WAREHOUSE]], ("item_code", "actual_qty", "stock_value"))
print(f"Issue {name} to {PROJECT}: {issued:,.2f}")
print("Left in store:")
for b in sorted(bins, key=lambda b: b["item_code"]):
    print(f"  {b['item_code']:<10} qty {b['actual_qty']:>8,.0f}  value {b['stock_value']:>10,.2f}")
print(f"Total stock value {sum(b['stock_value'] for b in bins):,.2f}")
