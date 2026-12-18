"""Project profitability report straight from the ERPNext ledger.
Needs load_sales.py, keys.txt and the data workbook in the same folder.

python project_profitability.py   -> writes Project_Profitability.xlsx
"""
import sys
from collections import defaultdict

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

import load_sales as erp
from load_sales import COMPANY

REVENUE = {"4101": "HVAC", "4102": "Fire Suppression", "4103": "Fire Alarm", "4104": "Fire Doors"}
COSTS = {"5101": "Materials", "5102": "Subcontractors", "5103": "Labor",
         "5104": "Equipment", "5105": "Transport", "5106": "Site Overheads"}
BALANCE = {"1201": "Receivable", "1202": "Retention", "2103": "Advances"}


def summarise(entries, number_of, project_id_of):
    """entries: GL rows. Returns {project: {metric: value}} and unassigned totals."""
    table = defaultdict(lambda: defaultdict(float))
    for e in entries:
        number = number_of[e["account"]]
        project = project_id_of.get(e.get("project"), "Unassigned")
        net = e["debit"] - e["credit"]
        if number in REVENUE:
            table[project]["revenue"] -= net
        elif number in COSTS:
            table[project]["cost"] += net
            table[project][COSTS[number]] += net
        else:
            table[project][BALANCE[number]] += net
    return table


def write(table, projects, progress, path):
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.title = "Profitability"
    head = ["Rank", "Project", "Client", "Service", "Contract value", "Progress %",
            "Revenue", "Direct cost", "Gross profit", "Margin %", "Cost % of revenue",
            "Retention held", "Open receivable", "Unused advance",
            "Materials", "Subcontractors", "Labor", "Equipment", "Transport", "Site Overheads"]
    sheet.append(head)
    ordered = sorted((p for p in table if p in projects),
                     key=lambda p: table[p]["revenue"] - table[p]["cost"], reverse=True)
    ordered.sort(key=lambda p: (table[p]["revenue"] - table[p]["cost"]) / (table[p]["revenue"] or 1),
                 reverse=True)
    for rank, pid in enumerate(ordered, 1):
        row, info, t = rank + 1, projects[pid], table[pid]
        sheet.append([rank, f"{pid} - {info['ProjectName']}", info["ClientName"], info["ServiceType"],
                      float(info["ContractValue"]), progress.get(pid, 0),
                      round(t["revenue"], 2), round(t["cost"], 2),
                      f"=G{row}-H{row}", f"=IF(G{row}=0,0,I{row}/G{row})",
                      f"=IF(G{row}=0,0,H{row}/G{row})",
                      round(t["Retention"], 2), round(t["Receivable"], 2), round(-t["Advances"], 2),
                      *[round(t[name], 2) for name in COSTS.values() if name != "Site Overheads"],
                      round(t["Site Overheads"], 2)])
    last = len(ordered) + 1
    total = last + 1
    sheet.append(["", "Total", "", "", f"=SUM(E2:E{last})", "",
                  f"=SUM(G2:G{last})", f"=SUM(H2:H{last})", f"=G{total}-H{total}",
                  f"=I{total}/G{total}", f"=H{total}/G{total}",
                  *[f"=SUM({c}2:{c}{last})" for c in "LMNOPQRST"]])
    fill = PatternFill("solid", fgColor="1F3864")
    for cell in sheet[1]:
        cell.font, cell.fill = Font(bold=True, color="FFFFFF"), fill
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
    for cell in sheet[total]:
        cell.font = Font(bold=True)
    for row in sheet.iter_rows(min_row=2):
        for cell in row[4:]:
            cell.number_format = "#,##0.00"
        row[5].number_format = row[9].number_format = row[10].number_format = "0.0%"
    for letter, width in zip("ABCDEFGHIJKLMNOPQRST", (6, 42, 34, 18) + (16,) * 16):
        sheet.column_dimensions[letter].width = width
    sheet.freeze_panes = "C2"
    note = book.create_sheet("Notes")
    for line in ["Source: ERPNext general ledger (cancelled entries excluded), FY2025.",
                 "Revenue = income accounts 4101-4104; direct cost = 5101-5106.",
                 "Progress % = last actual cumulative progress from Project_Progress.",
                 "G&A (6xxx) is not allocated to projects.",
                 "Retention held = account 1202, open receivable = 1201, unused advance = 2103."]:
        note.append([line])
    book.save(path)
    return ordered


def main():
    key, secret = (erp.HERE / "keys.txt").read_text(encoding="utf-8-sig").split()[:2]
    erp.session.headers["Authorization"] = f"token {key}:{secret}"
    wb = openpyxl.load_workbook(erp.DATA, data_only=True)
    projects = {p["ProjectID"]: p for p in erp.rows(wb, "Projects")}
    latest = {}
    for r in sorted(erp.rows(wb, "Project_Progress"), key=lambda r: str(r["Month"])):
        latest[r["ProjectID"]] = float(r["ActualCumProgress"])

    accounts = erp.find("Account", [["company", "=", COMPANY]], ("name", "account_number"))
    number_of = {a["name"]: a["account_number"] for a in accounts if a["account_number"]}
    wanted = [n for n, num in number_of.items() if num in {**REVENUE, **COSTS, **BALANCE}]
    entries = erp.find("GL Entry", [["company", "=", COMPANY], ["is_cancelled", "=", 0],
                                    ["account", "in", wanted]],
                       ("account", "project", "debit", "credit"))
    erp_projects = erp.find("Project", [["company", "=", COMPANY]], ("name", "project_name"))
    project_id_of = {e["name"]: e["project_name"].split(" - ")[0] for e in erp_projects}

    table = summarise(entries, number_of, project_id_of)
    ordered = write(table, projects, latest, erp.HERE / "Project_Profitability.xlsx")

    revenue = sum(table[p]["revenue"] for p in table)
    cost = sum(table[p]["cost"] for p in table)
    print(f"Saved Project_Profitability.xlsx ({len(ordered)} projects)")
    print(f"Revenue {revenue:,.2f} | direct cost {cost:,.2f} | gross profit {revenue - cost:,.2f}")
    if table.get("Unassigned"):
        print("Entries without a project:", dict(table["Unassigned"]))
    print("\nBest and weakest margin:")
    for pid in ordered[:3] + ordered[-3:]:
        t = table[pid]
        print(f"  {pid}: revenue {t['revenue']:>13,.2f} | margin {(t['revenue'] - t['cost']) / t['revenue']:.1%}")


if __name__ == "__main__":
    try:
        main()
    except Exception as error:
        print(f"\nSTOPPED: {error}")
        sys.exit(1)
