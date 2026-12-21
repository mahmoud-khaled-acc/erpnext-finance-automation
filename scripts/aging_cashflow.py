"""Receivable aging, payable aging and monthly cash flow from the ERPNext ledger.
Needs load_sales.py, keys.txt and the data workbook in the same folder.

python aging_cashflow.py   -> writes AR_AP_CashFlow.xlsx
"""
import sys
from collections import defaultdict
from datetime import date, datetime

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

import load_sales as erp
from load_sales import COMPANY

AS_OF = date(2025, 12, 31)
BUCKETS = ["0 Not due", "1-30", "31-60", "61-90", "Over 90"]


def bucket(due):
    days = (AS_OF - due).days
    if days <= 0:
        return BUCKETS[0]
    return BUCKETS[1] if days <= 30 else BUCKETS[2] if days <= 60 else BUCKETS[3] if days <= 90 else BUCKETS[4]


def to_date(value):
    if isinstance(value, datetime):
        return value.date()
    return value if isinstance(value, date) else date.fromisoformat(str(value)[:10])


def receivables(sales_invoices, advance_gl, paid_by_ref, due_by_no, project_id):
    """Open customer balances: progress invoices plus advance-payment journal entries."""
    rows = []
    for s in sales_invoices:
        if s["outstanding_amount"] > 0.005:
            no = s.get("po_no") or s["name"]
            rows.append((no, s["customer"], project_id.get(s.get("project"), ""),
                         to_date(s["posting_date"]), to_date(due_by_no.get(no, s["due_date"])),
                         round(s["outstanding_amount"], 2)))
    for g in advance_gl:
        no = g["cheque_no"]
        open_amount = round(g["debit"] - paid_by_ref.get(no, 0), 2)
        if open_amount > 0.005:
            rows.append((no, g["party"], project_id.get(g.get("project"), ""),
                         to_date(g["posting_date"]), to_date(due_by_no.get(no, g["posting_date"])),
                         open_amount))
    return sorted(rows, key=lambda r: (r[4], r[0]))


def cash_flow(bank_gl, payment_type, cheque_of):
    """Monthly bank movements grouped by what caused them."""
    months = defaultdict(lambda: defaultdict(float))
    opening = 0.0
    for e in bank_gl:
        amount = e["debit"] - e["credit"]
        if e["voucher_type"] == "Payment Entry":
            label = ("Collections from customers" if payment_type[e["voucher_no"]] == "Receive"
                     else "Payments to suppliers")
        else:
            ref = cheque_of.get(e["voucher_no"]) or ""
            if ref.startswith("SC-"):
                label = "Site costs (labor and overheads)"
            elif ref.startswith("GA-"):
                label = "G&A payments"
            else:
                opening += amount
                continue
        months[to_date(e["posting_date"]).month][label] += amount
    return opening, months


LINES = ["Collections from customers", "Payments to suppliers",
         "Site costs (labor and overheads)", "G&A payments"]


def style(sheet, width):
    fill = PatternFill("solid", fgColor="1F3864")
    for cell in sheet[1]:
        cell.font, cell.fill = Font(bold=True, color="FFFFFF"), fill
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
    for index, size in enumerate(width):
        sheet.column_dimensions[chr(65 + index)].width = size
    sheet.freeze_panes = "A2"


def aging_sheet(book, title, rows, party_label):
    """rows: (no, party, project, date, due, amount). Writes summary then detail sheet."""
    summary = book.create_sheet(title)
    summary.append([party_label] + BUCKETS + ["Total"])
    table = defaultdict(lambda: defaultdict(float))
    for no, party, _, _, due, amount in rows:
        table[party][bucket(due)] += amount
    for index, party in enumerate(sorted(table, key=lambda p: -sum(table[p].values())), 2):
        summary.append([party] + [round(table[party][b], 2) for b in BUCKETS] + [f"=SUM(B{index}:F{index})"])
    last = len(table) + 1
    summary.append(["Total"] + [f"=SUM({c}2:{c}{last})" for c in "BCDEFG"])
    for cell in summary[last + 1]:
        cell.font = Font(bold=True)
    for row in summary.iter_rows(min_row=2, min_col=2):
        for cell in row:
            cell.number_format = "#,##0.00"
    style(summary, (38, 16, 16, 16, 16, 16, 18))
    detail = book.create_sheet(title + "_Detail")
    detail.append(["Document", party_label, "Project", "Date", "Due date", "Days overdue",
                   "Bucket", "Outstanding"])
    for no, party, project, posted, due, amount in rows:
        detail.append([no, party, project, posted, due, max((AS_OF - due).days, 0), bucket(due), amount])
        detail.cell(detail.max_row, 8).number_format = "#,##0.00"
    style(detail, (18, 38, 10, 12, 12, 14, 12, 16))
    return summary


def write(path, ar, ap, opening, months):
    book = openpyxl.Workbook()
    book.remove(book.active)
    aging_sheet(book, "AR_Aging", ar, "Customer")
    aging_sheet(book, "AP_Aging", ap, "Supplier")
    sheet = book.create_sheet("Cash_Flow")
    names = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
    sheet.append(["Item"] + names + ["Year"])
    sheet.append(["Opening cash"] + [opening if m == 1 else f"={chr(64 + m)}8" for m in range(1, 13)]
                 + ["=B2"])
    for label in LINES:
        row = sheet.max_row + 1
        sheet.append([label] + [round(months[m][label], 2) for m in range(1, 13)] + [f"=SUM(B{row}:M{row})"])
    sheet.append(["Net cash movement"] + [f"=SUM({chr(65 + m)}3:{chr(65 + m)}6)" for m in range(1, 14)])
    sheet.append(["Closing cash"] + [f"={chr(65 + m)}2+{chr(65 + m)}7" for m in range(1, 13)] + ["=M8"])
    for row in sheet.iter_rows(min_row=2, min_col=2):
        for cell in row:
            cell.number_format = "#,##0;[Red]-#,##0"
    for row in (7, 8):
        for cell in sheet[row]:
            cell.font = Font(bold=True)
    style(sheet, (36,) + (13,) * 13)
    notes = book.create_sheet("Notes")
    for line in ["Source: ERPNext ledger, as of 31-12-2025.",
                 "AR = open progress invoices and advance invoices; retention (1202) is held separately.",
                 "Aging is measured from the due date.",
                 "Cash flow = movements on bank account 1102; opening entry shown as opening cash.",
                 "Site costs and G&A are assumed paid from the bank when booked."]:
        notes.append([line])
    book.save(path)


def main():
    key, secret = (erp.HERE / "keys.txt").read_text(encoding="utf-8-sig").split()[:2]
    erp.session.headers["Authorization"] = f"token {key}:{secret}"
    wb = openpyxl.load_workbook(erp.DATA, data_only=True)
    due_by_no = {i["InvoiceNo"]: i["DueDate"] for i in erp.rows(wb, "Sales_Invoices")}

    number_of = {a["account_number"]: a["name"] for a in
                 erp.find("Account", [["company", "=", COMPANY]], ("name", "account_number"))}
    erp_projects = erp.find("Project", [["company", "=", COMPANY]], ("name", "project_name"))
    project_id = {p["name"]: p["project_name"].split(" - ")[0] for p in erp_projects}
    base = [["company", "=", COMPANY], ["docstatus", "=", 1]]

    sales = erp.find("Sales Invoice", base, ("name", "customer", "project", "posting_date",
                                              "due_date", "outstanding_amount", "po_no"))
    advance_gl = erp.find("GL Entry", [["company", "=", COMPANY], ["is_cancelled", "=", 0],
                                       ["account", "=", number_of["1201"]],
                                       ["voucher_type", "=", "Journal Entry"]],
                          ("voucher_no", "posting_date", "party", "project", "debit"))
    journals = {j["name"]: j["cheque_no"] for j in
                erp.find("Journal Entry", base, ("name", "cheque_no"))}
    for g in advance_gl:
        g["cheque_no"] = journals.get(g["voucher_no"]) or ""
    advance_gl = [g for g in advance_gl if g["cheque_no"].startswith("INV-")]
    payments = erp.find("Payment Entry", base, ("name", "payment_type", "reference_no", "paid_amount"))
    paid_by_ref = defaultdict(float)
    for p in payments:
        if p["payment_type"] == "Receive":
            paid_by_ref[p["reference_no"]] += p["paid_amount"]
    ar = receivables(sales, advance_gl, paid_by_ref, due_by_no, project_id)

    purchases = erp.find("Purchase Invoice", base, ("name", "supplier", "project", "posting_date",
                                                     "due_date", "outstanding_amount", "bill_no"))
    ap = [(p["bill_no"], p["supplier"], project_id.get(p.get("project"), ""), to_date(p["posting_date"]),
           to_date(p["due_date"]), round(p["outstanding_amount"], 2))
          for p in purchases if p["outstanding_amount"] > 0.005]
    ap.sort(key=lambda r: (r[4], r[0]))

    bank_gl = erp.find("GL Entry", [["company", "=", COMPANY], ["is_cancelled", "=", 0],
                                    ["account", "=", number_of["1102"]]],
                       ("voucher_type", "voucher_no", "posting_date", "debit", "credit"))
    opening, months = cash_flow(bank_gl, {p["name"]: p["payment_type"] for p in payments}, journals)
    write(erp.HERE / "AR_AP_CashFlow.xlsx", ar, ap, opening, months)

    ledger = {}
    for number in ("1201", "2101", "4101", "4102", "4103", "4104"):
        gl = erp.find("GL Entry", [["account", "=", number_of[number]], ["is_cancelled", "=", 0]],
                      ("debit", "credit"))
        ledger[number] = sum(e["debit"] - e["credit"] for e in gl)
    ar_total, ap_total = sum(r[5] for r in ar), sum(r[5] for r in ap)
    revenue = -sum(ledger[n] for n in ("4101", "4102", "4103", "4104"))
    print("Saved AR_AP_CashFlow.xlsx")
    print(f"Receivables {ar_total:,.2f} | ledger 1201 {ledger['1201']:,.2f}  "
          f"{'OK' if abs(ar_total - ledger['1201']) < 1 else 'CHECK'}")
    print(f"Payables    {ap_total:,.2f} | ledger 2101 {-ledger['2101']:,.2f}  "
          f"{'OK' if abs(ap_total + ledger['2101']) < 1 else 'CHECK'}")
    closing = opening + sum(v for m in months.values() for v in m.values())
    print(f"Opening cash {opening:,.2f} | closing cash {closing:,.2f}")
    overdue = sum(r[5] for r in ar if bucket(r[4]) != BUCKETS[0])
    print(f"Overdue receivables {overdue:,.2f} ({overdue / ar_total:.0%}) | "
          f"DSO {ar_total / revenue * 365:.0f} days")


if __name__ == "__main__":
    try:
        main()
    except Exception as error:
        print(f"\nSTOPPED: {error}")
        sys.exit(1)
