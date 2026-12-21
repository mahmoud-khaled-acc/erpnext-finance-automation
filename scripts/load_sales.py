"""Load FY2025 sales cycle (advances, progress certificates, receipts) into ERPNext.

python load_sales.py             -> check only, nothing is written
python load_sales.py --limit 3   -> load the first 3 invoices of the workbook
python load_sales.py --go        -> load everything (safe to re-run)
"""
import json
import os
import sys
from pathlib import Path

import openpyxl
import requests

# Connection settings (override with environment variables if needed)
URL = os.environ.get("ERPNEXT_URL", "http://localhost:8080")
COMPANY = os.environ.get("ERPNEXT_COMPANY", "Gulf Shield MEP Contracting")

HERE = Path(__file__).parent
DATA = HERE / "MEP_Simulated_Data_FY2025.xlsx"
SERVICES = {  # ServiceType: (item code, revenue account number)
    "HVAC": ("SRV-HVAC", "4101"),
    "Fire Suppression": ("SRV-FS", "4102"),
    "Fire Alarm": ("SRV-FA", "4103"),
    "Fire Doors": ("SRV-FD", "4104"),
}

session = requests.Session()


def api(method, path, **kw):
    r = session.request(method, f"{URL}/api/{path}", timeout=120, **kw)
    if not r.ok:
        try:
            body = r.json()
            msg = body.get("_server_messages") or body.get("exception") or body
        except ValueError:
            msg = r.text[:500]
        raise RuntimeError(f"{method} {path} -> {r.status_code}: {msg}")
    return r.json()


def find(doctype, filters, fields=("name",)):
    params = {"filters": json.dumps(filters), "fields": json.dumps(list(fields)),
              "limit_page_length": 0}
    return api("GET", f"resource/{doctype}", params=params)["data"]


def create(doctype, doc):
    return api("POST", f"resource/{doctype}", json=doc)["data"]


def submit(doctype, name):
    return api("PUT", f"resource/{doctype}/{name}", json={"docstatus": 1})["data"]


def rows(wb, sheet):
    values = wb[sheet].iter_rows(values_only=True)
    head = next(values)
    return [dict(zip(head, v)) for v in values if v[0]]


def day(value):
    return str(value)[:10]


def money(value):
    return round(float(value or 0) + 1e-9, 2)


def load_invoice(inv, project, accounts):
    """Create (or find) the invoice document. Returns (doctype, name)."""
    no, date = inv["InvoiceNo"], day(inv["InvoiceDate"])
    gross, vat, net = money(inv["GrossAmount"]), money(inv["VATAmount"]), money(inv["NetReceivable"])
    customer = project["ClientName"]

    if inv["InvoiceType"] == "Advance":
        found = find("Journal Entry", [["cheque_no", "=", no], ["docstatus", "<", 2]],
                     ("name", "docstatus"))
        if not found:
            line = {"project": project["erp_name"]}
            doc = create("Journal Entry", {
                "company": COMPANY, "voucher_type": "Journal Entry", "posting_date": date,
                "cheque_no": no, "cheque_date": date,
                "accounts": [
                    {**line, "account": accounts["1201"], "party_type": "Customer",
                     "party": customer, "debit_in_account_currency": net},
                    {**line, "account": accounts["2103"], "credit_in_account_currency": gross},
                    {**line, "account": accounts["2201"], "credit_in_account_currency": vat},
                ]})
            found = [doc]
        if found[0]["docstatus"] == 0:
            submit("Journal Entry", found[0]["name"])
        return "Journal Entry", found[0]["name"]

    # Progress certificate: gross is 80% of the work, 20% recovers the advance
    found = find("Sales Invoice", [["customer", "=", customer], ["posting_date", "=", date],
                                   ["project", "=", project["erp_name"]], ["docstatus", "<", 2]],
                 ("name", "docstatus", "grand_total"))
    found = [d for d in found if abs(d["grand_total"] - net) < 0.05]
    if not found:
        item, income = SERVICES[project["ServiceType"]]
        revenue = money(gross / (1 - float(project["AdvancePct"])))
        charges = [("2103", -money(revenue - gross), "Advance recovery"),
                   ("2201", vat, "VAT 15%"),
                   ("1202", -money(gross + vat - net), "Retention")]
        doc = create("Sales Invoice", {
            "company": COMPANY, "customer": customer, "project": project["erp_name"],
            "set_posting_time": 1, "posting_date": date,
            "due_date": max(day(inv["DueDate"]), date), "po_no": no,
            "disable_rounded_total": 1, "ignore_pricing_rule": 1,
            "items": [{"item_code": item, "qty": 1, "rate": revenue,
                       "income_account": accounts[income], "project": project["erp_name"]}],
            "taxes": [{"charge_type": "Actual", "account_head": accounts[a],
                       "tax_amount": amount, "description": text}
                      for a, amount, text in charges if amount],
        })
        if abs(doc["grand_total"] - net) > 0.005:
            raise RuntimeError(f"{no}: ERPNext total {doc['grand_total']} != data {net}. "
                               f"Left as draft {doc['name']}.")
        found = [doc]
    if found[0]["docstatus"] == 0:
        submit("Sales Invoice", found[0]["name"])
    return "Sales Invoice", found[0]["name"]


def load_receipt(inv, project, accounts, ref_type, ref_name):
    amount = money(inv["AmountPaid"])
    if not amount:
        return
    no, date = inv["InvoiceNo"], day(inv["PaidDate"])
    found = find("Payment Entry", [["reference_no", "=", no], ["payment_type", "=", "Receive"],
                                   ["docstatus", "<", 2]], ("name", "docstatus"))
    if not found:
        found = [create("Payment Entry", {
            "company": COMPANY, "payment_type": "Receive", "posting_date": date,
            "party_type": "Customer", "party": project["ClientName"],
            "paid_from": accounts["1201"], "paid_to": accounts["1102"],
            "paid_amount": amount, "received_amount": amount,
            "source_exchange_rate": 1, "target_exchange_rate": 1,
            "reference_no": no, "reference_date": date, "project": project["erp_name"],
            "references": [{"reference_doctype": ref_type, "reference_name": ref_name,
                            "allocated_amount": amount}],
        })]
    if found[0]["docstatus"] == 0:
        submit("Payment Entry", found[0]["name"])


def reconcile(invoices, projects, accounts):
    progress = [i for i in invoices if i["InvoiceType"] != "Advance"]
    advances = [i for i in invoices if i["InvoiceType"] == "Advance"]
    revenue = sum(money(money(i["GrossAmount"]) / (1 - float(projects[i["ProjectID"]]["AdvancePct"])))
                  for i in progress)
    expected = {  # debit minus credit
        "1201": sum(money(i["NetReceivable"]) - money(i["AmountPaid"]) for i in invoices),
        "1202": sum(money(money(i["GrossAmount"]) + money(i["VATAmount"]) - money(i["NetReceivable"]))
                    for i in progress),
        "2103": (revenue - sum(money(i["GrossAmount"]) for i in progress)
                 - sum(money(i["GrossAmount"]) for i in advances)),
        "2201": -sum(money(i["VATAmount"]) for i in invoices),
        "1102": sum(money(i["AmountPaid"]) for i in invoices),
    }
    print("\nReconciliation (debit - credit)")
    total_revenue = 0
    for number in ["1201", "1202", "2103", "2201", "1102", "4101", "4102", "4103", "4104"]:
        gl = find("GL Entry", [["account", "=", accounts[number]], ["is_cancelled", "=", 0]],
                  ("debit", "credit"))
        balance = sum(e["debit"] - e["credit"] for e in gl)
        if number.startswith("4"):
            total_revenue -= balance
            continue
        ok = "OK" if abs(balance - expected[number]) < 1 else "CHECK"
        print(f"  {number}: ERPNext {balance:>16,.2f} | data {expected[number]:>16,.2f}  {ok}")
    ok = "OK" if abs(total_revenue - revenue) < 1 else "CHECK"
    print(f"  Revenue: ERPNext {total_revenue:>13,.2f} | data {revenue:>16,.2f}  {ok}")


def main():
    key, secret = (HERE / "keys.txt").read_text(encoding="utf-8-sig").split()[:2]
    session.headers["Authorization"] = f"token {key}:{secret}"

    wb = openpyxl.load_workbook(DATA, data_only=True)
    projects = {p["ProjectID"]: p for p in rows(wb, "Projects")}
    invoices = sorted(rows(wb, "Sales_Invoices"),
                      key=lambda i: (day(i["InvoiceDate"]), i["InvoiceNo"]))

    accounts = {a["account_number"]: a["name"] for a in
                find("Account", [["company", "=", COMPANY]], ("name", "account_number"))}
    erp_projects = find("Project", [["company", "=", COMPANY]], ("name", "project_name"))
    for pid, p in projects.items():
        match = [e["name"] for e in erp_projects if e["project_name"].startswith(pid + " - ")]
        if len(match) != 1:
            raise RuntimeError(f"Project {pid}: found {len(match)} in ERPNext")
        p["erp_name"] = match[0]

    print(f"Connected. {len(invoices)} invoices, {len(projects)} projects.")
    limit = None
    if "--limit" in sys.argv:
        limit = int(sys.argv[sys.argv.index("--limit") + 1])
    elif "--go" not in sys.argv:
        print("Check only: nothing written. Use --limit 3, then --go.")
        return

    for item, _ in SERVICES.values():
        if not find("Item", [["name", "=", item]]):
            create("Item", {"item_code": item, "item_group": "Services",
                            "stock_uom": "Nos", "is_stock_item": 0})

    for count, inv in enumerate(invoices[:limit], 1):
        project = projects[inv["ProjectID"]]
        ref_type, ref_name = load_invoice(inv, project, accounts)
        load_receipt(inv, project, accounts, ref_type, ref_name)
        print(f"{count:>3}. {inv['InvoiceNo']} {inv['ProjectID']} -> {ref_name}")

    if limit is None:
        reconcile(invoices, projects, accounts)


if __name__ == "__main__":
    try:
        main()
    except Exception as error:
        print(f"\nSTOPPED: {error}")
        sys.exit(1)
