"""Load FY2025 supplier invoices, supplier payments and site costs into ERPNext.
Needs load_sales.py, keys.txt and the data workbook in the same folder.

python load_purchases.py             -> check only, nothing is written
python load_purchases.py --limit 3   -> load 3 supplier invoices and 3 site costs
python load_purchases.py --go        -> load everything (safe to re-run)
"""
import calendar
import sys

import openpyxl

import load_sales as erp
from load_sales import COMPANY, day, money

# CostCategory: (item code, expense account number)
CATEGORIES = {
    "Materials": ("COST-MAT", "5101"),
    "Subcontract": ("COST-SUB", "5102"),
    "Equipment": ("COST-EQP", "5104"),
    "Transport": ("COST-TRN", "5105"),
}
SITE = {"Labor": "5103", "Site Overheads": "5106"}


def submit_if_draft(doctype, doc):
    if doc["docstatus"] == 0:
        erp.submit(doctype, doc["name"])
    return doc["name"]


def purchase(inv, supplier, project, accounts, cost_center):
    no, date = inv["InvoiceNo"], day(inv["InvoiceDate"])
    net, vat, total = money(inv["NetAmount"]), money(inv["VATAmount"]), money(inv["TotalAmount"])
    found = erp.find("Purchase Invoice", [["bill_no", "=", no], ["docstatus", "<", 2]],
                     ("name", "docstatus"))
    if not found:
        item, account = CATEGORIES[inv["CostCategory"]]
        doc = erp.create("Purchase Invoice", {
            "company": COMPANY, "supplier": supplier, "project": project,
            "bill_no": no, "bill_date": date,
            "set_posting_time": 1, "posting_date": date,
            "due_date": max(day(inv["DueDate"]), date),
            "disable_rounded_total": 1, "ignore_pricing_rule": 1,
            "items": [{"item_code": item, "qty": 1, "rate": net, "project": project,
                       "description": inv["Description"], "cost_center": cost_center,
                       "expense_account": accounts[account]}],
            "taxes": [{"charge_type": "Actual", "account_head": accounts["1401"],
                       "tax_amount": vat, "category": "Total", "add_deduct_tax": "Add",
                       "description": "VAT 15%", "cost_center": cost_center}],
        })
        if abs(doc["grand_total"] - total) > 0.005:
            raise RuntimeError(f"{no}: ERPNext total {doc['grand_total']} != data {total}. "
                               f"Left as draft {doc['name']}.")
        found = [doc]
    name = submit_if_draft("Purchase Invoice", found[0])

    amount = money(inv["AmountPaid"])
    if amount:
        paid = erp.find("Payment Entry", [["reference_no", "=", no], ["payment_type", "=", "Pay"],
                                          ["docstatus", "<", 2]], ("name", "docstatus"))
        if not paid:
            paid_date = day(inv["PaidDate"])
            paid = [erp.create("Payment Entry", {
                "company": COMPANY, "payment_type": "Pay", "posting_date": paid_date,
                "party_type": "Supplier", "party": supplier,
                "paid_from": accounts["1102"], "paid_to": accounts["2101"],
                "paid_amount": amount, "received_amount": amount,
                "source_exchange_rate": 1, "target_exchange_rate": 1,
                "reference_no": no, "reference_date": paid_date, "project": project,
                "references": [{"reference_doctype": "Purchase Invoice",
                                "reference_name": name, "allocated_amount": amount}],
            })]
        submit_if_draft("Payment Entry", paid[0])
    return name


def site_cost(row, project, accounts, cost_center):
    """Labour and overheads: assumed paid from the bank at month end."""
    month = row["Month"]
    last = calendar.monthrange(month.year, month.month)[1]
    date = f"{month.year}-{month.month:02d}-{last}"
    ref = f"SC-{month.year}-{month.month:02d}-{row['ProjectID']}-{SITE[row['CostCategory']]}"
    amount = money(row["Amount"])
    found = erp.find("Journal Entry", [["cheque_no", "=", ref], ["docstatus", "<", 2]],
                     ("name", "docstatus"))
    if not found:
        line = {"project": project, "cost_center": cost_center}
        found = [erp.create("Journal Entry", {
            "company": COMPANY, "voucher_type": "Journal Entry", "posting_date": date,
            "cheque_no": ref, "cheque_date": date,
            "accounts": [
                {**line, "account": accounts[SITE[row["CostCategory"]]],
                 "debit_in_account_currency": amount},
                {**line, "account": accounts["1102"], "credit_in_account_currency": amount},
            ]})]
    return submit_if_draft("Journal Entry", found[0])


def reconcile(invoices, costs, accounts):
    expected = {number: 0 for number in ["2101", "1401"]}
    expected["2101"] = -sum(money(i["TotalAmount"]) - money(i["AmountPaid"]) for i in invoices)
    expected["1401"] = sum(money(i["VATAmount"]) for i in invoices)
    for category, (_, number) in CATEGORIES.items():
        expected[number] = sum(money(i["NetAmount"]) for i in invoices
                               if i["CostCategory"] == category)
    for category, number in SITE.items():
        expected[number] = sum(money(c["Amount"]) for c in costs if c["CostCategory"] == category)
    print("\nReconciliation (debit - credit)")
    for number in sorted(expected):
        gl = erp.find("GL Entry", [["account", "=", accounts[number]], ["is_cancelled", "=", 0]],
                      ("debit", "credit"))
        balance = sum(e["debit"] - e["credit"] for e in gl)
        ok = "OK" if abs(balance - expected[number]) < 1 else "CHECK"
        print(f"  {number}: ERPNext {balance:>16,.2f} | data {expected[number]:>16,.2f}  {ok}")


def main():
    key, secret = (erp.HERE / "keys.txt").read_text(encoding="utf-8-sig").split()[:2]
    erp.session.headers["Authorization"] = f"token {key}:{secret}"
    wb = openpyxl.load_workbook(erp.DATA, data_only=True)
    invoices = sorted(erp.rows(wb, "Purchase_Invoices"), key=lambda i: i["InvoiceNo"])
    costs = erp.rows(wb, "Site_Costs")
    vendors = {v["VendorID"]: v["VendorName"] for v in erp.rows(wb, "Vendors")}

    accounts = {a["account_number"]: a["name"] for a in
                erp.find("Account", [["company", "=", COMPANY]], ("name", "account_number"))}
    cost_center = erp.find("Company", [["name", "=", COMPANY]], ("cost_center",))[0]["cost_center"]
    erp_projects = erp.find("Project", [["company", "=", COMPANY]], ("name", "project_name"))
    projects = {e["project_name"].split(" - ")[0]: e["name"] for e in erp_projects}
    suppliers = {s["supplier_name"]: s["name"] for s in
                 erp.find("Supplier", [], ("name", "supplier_name"))}
    missing = [v for v in vendors.values() if v not in suppliers]
    if missing or not cost_center:
        raise RuntimeError(f"Missing suppliers {missing} / cost center '{cost_center}'")

    print(f"Connected. {len(invoices)} supplier invoices, {len(costs)} site cost lines.")
    limit = None
    if "--limit" in sys.argv:
        limit = int(sys.argv[sys.argv.index("--limit") + 1])
    elif "--go" not in sys.argv:
        print("Check only: nothing written. Use --limit 3, then --go.")
        return

    for item, _ in CATEGORIES.values():
        if not erp.find("Item", [["name", "=", item]]):
            erp.create("Item", {"item_code": item, "item_group": "Services",
                                "stock_uom": "Nos", "is_stock_item": 0})

    for count, inv in enumerate(invoices[:limit], 1):
        name = purchase(inv, suppliers[vendors[inv["VendorID"]]], projects[inv["ProjectID"]],
                        accounts, cost_center)
        print(f"{count:>3}. {inv['InvoiceNo']} {inv['ProjectID']} -> {name}")
    for count, row in enumerate(costs[:limit], 1):
        name = site_cost(row, projects[row["ProjectID"]], accounts, cost_center)
        print(f"{count:>3}. site cost {row['ProjectID']} {row['CostCategory']} -> {name}")

    if limit is None:
        reconcile(invoices, costs, accounts)


if __name__ == "__main__":
    try:
        main()
    except Exception as error:
        print(f"\nSTOPPED: {error}")
        sys.exit(1)
