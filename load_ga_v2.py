"""Clean the raw G&A export, save an audit file, and load it into ERPNext.
Needs load_sales.py, keys.txt and the data workbook in the same folder.

python load_ga.py        -> clean only: writes GA_Cleaned.xlsx, ERPNext untouched
python load_ga.py --go   -> also post the journal entries (safe to re-run)
"""
import re
import sys
from collections import defaultdict
from datetime import datetime

import openpyxl

import load_sales as erp
from load_sales import COMPANY

# Standard account name (taken from the description) -> account number
ACCOUNTS = {
    "Admin Salaries": "6101", "Office Rent": "6102", "Utilities": "6103", "Insurance": "6104",
    "Vehicle Expenses": "6105", "Marketing": "6106", "Professional Fees": "6107",
    "Bank Charges": "6108", "Other Expenses": "6119", "Depreciation": "6120",
}


def clean():
    sheet = openpyxl.load_workbook(erp.DATA, data_only=True)["GA_Expenses_Raw"]
    lines, log, seen, started = [], [], {}, False
    for number, row in enumerate(sheet.iter_rows(values_only=True), 1):
        date, raw_account, text, raw_amount, note = row[:5]
        if not started:
            started = date == "Date"
            continue
        if not text or text == "Total" or not date:
            log.append((number, "Removed blank / total row", str(text or "")))
            continue
        if isinstance(date, str):
            log.append((number, "Text date converted", date))
            date = datetime.strptime(date, "%Y-%m-%d")
        amount_text = str(raw_amount)
        if "SAR" in amount_text:
            log.append((number, "Currency text removed from amount", amount_text))
        amount = round(float(re.sub(r"[^0-9.\-]", "", amount_text)), 2)
        account = text.split(" - ")[0].strip()
        if account not in ACCOUNTS:
            raise RuntimeError(f"Row {number}: unknown account in description '{text}'")
        if raw_account != account:
            log.append((number, "Account name standardised", f"'{raw_account}' -> '{account}'"))
        key = (date, text, amount)
        if key in seen:
            log.append((number, "Duplicate removed", f"same as row {seen[key]}: {text}"))
            continue
        seen[key] = number
        if note:
            log.append((number, "Note kept for review", f"{note}: {text}"))
        lines.append({"row": number, "date": date.strftime("%Y-%m-%d"), "account": account,
                      "number": ACCOUNTS[account], "text": text, "amount": amount})
    months = defaultdict(int)
    for line in lines:
        months[(line["account"], line["text"].split(" - ")[1])] += 1
    repeated = [k for k, v in months.items() if v > 1]
    if len(lines) != 120 or repeated:
        raise RuntimeError(f"Expected 120 unique lines, got {len(lines)}; repeated {repeated}")
    return lines, log


def save(lines, log):
    book = openpyxl.Workbook()
    data = book.active
    data.title = "Clean_Data"
    data.append(["Source row", "Date", "Account No", "Account", "Description", "Amount"])
    for l in lines:
        data.append([l["row"], l["date"], l["number"], l["account"], l["text"], l["amount"]])
    audit = book.create_sheet("Cleaning_Log")
    audit.append(["Source row", "Action", "Detail"])
    for entry in log:
        audit.append(list(entry))
    for sheet in book:
        for column, width in zip("ABCDEF", (12, 36, 45, 20, 36, 14)):
            sheet.column_dimensions[column].width = width
    book.save(erp.HERE / "GA_Cleaned.xlsx")


def post(lines):
    key, secret = (erp.HERE / "keys.txt").read_text(encoding="utf-8-sig").split()[:2]
    erp.session.headers["Authorization"] = f"token {key}:{secret}"
    accounts = {a["account_number"]: a["name"] for a in
                erp.find("Account", [["company", "=", COMPANY]], ("name", "account_number"))}
    cost_center = erp.find("Company", [["name", "=", COMPANY]], ("cost_center",))[0]["cost_center"]
    for count, l in enumerate(lines, 1):
        ref = f"GA-{l['date'][:7]}-{l['number']}"
        found = erp.find("Journal Entry", [["cheque_no", "=", ref], ["docstatus", "<", 2]],
                         ("name", "docstatus"))
        if not found:
            # Depreciation is non-cash; everything else is assumed paid from the bank
            credit = accounts["1502" if l["number"] == "6120" else "1102"]
            found = [erp.create("Journal Entry", {
                "company": COMPANY, "posting_date": l["date"],
                "voucher_type": "Depreciation Entry" if l["number"] == "6120" else "Journal Entry",
                "cheque_no": ref, "cheque_date": l["date"], "user_remark": l["text"],
                "accounts": [
                    {"account": accounts[l["number"]], "cost_center": cost_center,
                     "debit_in_account_currency": l["amount"]},
                    {"account": credit, "credit_in_account_currency": l["amount"]},
                ]})]
        if found[0]["docstatus"] == 0:
            erp.submit("Journal Entry", found[0]["name"])
        print(f"{count:>3}. {ref} -> {found[0]['name']}")

    print("\nReconciliation (ERPNext vs cleaned data)")
    for name, number in ACCOUNTS.items():
        gl = erp.find("GL Entry", [["account", "=", accounts[number]], ["is_cancelled", "=", 0]],
                      ("debit", "credit"))
        balance = sum(e["debit"] - e["credit"] for e in gl)
        expected = sum(l["amount"] for l in lines if l["number"] == number)
        ok = "OK" if abs(balance - expected) < 1 else "CHECK"
        print(f"  {number} {name:<18} {balance:>14,.2f} | {expected:>14,.2f}  {ok}")


def main():
    lines, log = clean()
    save(lines, log)
    counts = defaultdict(int)
    for _, action, _ in log:
        counts[action] += 1
    print(f"Clean lines: {len(lines)} | total {sum(l['amount'] for l in lines):,.2f}")
    for action, count in counts.items():
        print(f"  {action}: {count}")
    print("Saved GA_Cleaned.xlsx")
    if "--go" in sys.argv:
        post(lines)
    else:
        print("ERPNext not touched. Review the file, then run with --go.")


if __name__ == "__main__":
    try:
        main()
    except Exception as error:
        print(f"\nSTOPPED: {error}")
        sys.exit(1)
