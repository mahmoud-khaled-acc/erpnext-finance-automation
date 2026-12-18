"""Budget vs actual FY2025 from the data workbook and GA_Cleaned.xlsx.
Needs MEP_Simulated_Data_FY2025.xlsx and GA_Cleaned.xlsx in the same folder.

python budget_vs_actual.py -> writes Budget_vs_Actual.xlsx
"""
import sys
from collections import defaultdict
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

HERE = Path(__file__).parent
DATA, GA = HERE / "MEP_Simulated_Data_FY2025.xlsx", HERE / "GA_Cleaned.xlsx"
OUT = HERE / "Budget_vs_Actual.xlsx"
LEDGER_REVENUE, LEDGER_COST = 31493766.18, 25612683.96  # from the ERPNext ledger (part 6)
COSTS = ["Materials", "Subcontract", "Labor", "Equipment", "Transport", "Site Overheads"]


def rows(wb, sheet):
    values = wb[sheet].iter_rows(values_only=True)
    head = next(values)
    return [dict(zip(head, v)) for v in values if v[0]]


def num(x):
    return float(x or 0)


def collect():
    wb = openpyxl.load_workbook(DATA, data_only=True)
    projects = {p["ProjectID"]: p for p in rows(wb, "Projects")}
    adv = {k: num(v["AdvancePct"]) for k, v in projects.items()}
    act_rev, act_cost = defaultdict(float), defaultdict(float)
    act_cat = defaultdict(float)
    for i in rows(wb, "Sales_Invoices"):
        if i["InvoiceType"] != "Advance":  # advance is recovered inside the progress certificates
            p = i["ProjectID"]
            act_rev[p] += round(num(i["GrossAmount"]) / (1 - adv[p]), 2)
    for i in rows(wb, "Purchase_Invoices"):
        act_cost[i["ProjectID"]] += num(i["NetAmount"])
        act_cat[i["CostCategory"]] += num(i["NetAmount"])
    for i in rows(wb, "Site_Costs"):
        act_cost[i["ProjectID"]] += num(i["Amount"])
        act_cat[i["CostCategory"]] += num(i["Amount"])
    bud_rev, bud_cost, bud_cat = defaultdict(float), defaultdict(float), defaultdict(float)
    for r in rows(wb, "Budget_Monthly"):
        if r["LineType"] == "Revenue":
            bud_rev[r["ProjectID"]] += num(r["BudgetAmount"])
        else:
            bud_cost[r["ProjectID"]] += num(r["BudgetAmount"])
            bud_cat[r["Line"]] += num(r["BudgetAmount"])
    bud_ga = sum(num(r["BudgetAmount"]) for r in rows(wb, "Budget_GA"))
    ga_wb = openpyxl.load_workbook(GA, data_only=True)["Clean_Data"]
    act_ga = sum(num(r[5]) for r in ga_wb.iter_rows(min_row=2, values_only=True))
    return projects, bud_rev, act_rev, bud_cost, act_cost, bud_cat, act_cat, bud_ga, act_ga


def style(sheet, widths):
    fill = PatternFill("solid", fgColor="1F3864")
    for cell in sheet[1]:
        cell.font, cell.fill = Font(bold=True, color="FFFFFF"), fill
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
    for letter, width in zip("ABCDEFGHIJ", widths):
        sheet.column_dimensions[letter].width = width
    sheet.freeze_panes = "B2"


def money(sheet, cols, pct_cols=()):
    for row in sheet.iter_rows(min_row=2):
        for c in cols:
            row[c].number_format = "#,##0;[Red]-#,##0"
        for c in pct_cols:
            row[c].number_format = "0.0%;[Red]-0.0%"


def main():
    (projects, bud_rev, act_rev, bud_cost, act_cost, bud_cat, act_cat, bud_ga, act_ga) = collect()
    book = openpyxl.Workbook()

    # Summary: formulas so every variance can be traced
    s = book.active
    s.title = "Summary"
    s.append(["Line", "Budget", "Actual", "Variance (A-B)", "Variance %"])
    b_rev, a_rev = sum(bud_rev.values()), sum(act_rev.values())
    b_cost, a_cost = sum(bud_cost.values()), sum(act_cost.values())
    s.append(["Revenue", round(b_rev, 2), round(a_rev, 2)])
    s.append(["Direct cost", round(b_cost, 2), round(a_cost, 2)])
    s.append(["Gross profit", "=B2-B3", "=C2-C3"])
    s.append(["G&A", round(bud_ga, 2), round(act_ga, 2)])
    s.append(["Operating profit (before zakat)", "=B4-B5", "=C4-C5"])
    s.append(["Gross margin %", "=B4/B2", "=C4/C2"])
    s.append(["Direct cost % of revenue", "=B3/B2", "=C3/C2"])
    for r in range(2, 7):
        s.cell(r, 4, f"=C{r}-B{r}")
        s.cell(r, 5, f"=IF(B{r}=0,0,D{r}/B{r})")
    for r in (7, 8):
        s.cell(r, 4, f"=C{r}-B{r}")
    style(s, (34, 16, 16, 16, 12))
    money(s, (1, 2, 3), (4,))
    for r in (7, 8):
        for c in (2, 3, 4):
            s.cell(r, c).number_format = "0.0%;[Red]-0.0%"
    for r in (4, 6):
        for cell in s[r]:
            cell.font = Font(bold=True)

    # By project
    p = book.create_sheet("By_Project")
    p.append(["Project", "Service", "Budget revenue", "Actual revenue", "Revenue var",
              "Budget cost", "Actual cost", "Cost var", "Budget margin", "Actual margin"])
    for pid in sorted(projects):
        r = p.max_row + 1
        p.append([f"{pid} - {projects[pid]['ProjectName']}", projects[pid]["ServiceType"],
                  round(bud_rev[pid], 2), round(act_rev[pid], 2), f"=D{r}-C{r}",
                  round(bud_cost[pid], 2), round(act_cost[pid], 2), f"=G{r}-F{r}",
                  f"=IF(C{r}=0,0,(C{r}-F{r})/C{r})", f"=IF(D{r}=0,0,(D{r}-G{r})/D{r})"])
    last = p.max_row
    t = last + 1
    p.append(["Total", ""] + [f"=SUM({c}2:{c}{last})" for c in "CDEFGH"]
             + [f"=(C{t}-F{t})/C{t}", f"=(D{t}-G{t})/D{t}"])
    for cell in p[t]:
        cell.font = Font(bold=True)
    style(p, (48, 18, 16, 16, 14, 16, 16, 14, 14, 14))
    money(p, range(2, 8), (8, 9))

    # By category (cost lines)
    c = book.create_sheet("By_Category")
    c.append(["Cost category", "Budget", "Actual", "Variance (A-B)", "Variance %",
              "Budget % of revenue", "Actual % of revenue"])
    for name in COSTS:
        r = c.max_row + 1
        c.append([name, round(bud_cat[name], 2), round(act_cat[name], 2), f"=C{r}-B{r}",
                  f"=IF(B{r}=0,0,D{r}/B{r})", f"=B{r}/Summary!$B$2", f"=C{r}/Summary!$C$2"])
    last = c.max_row
    t = last + 1
    c.append(["Total"] + [f"=SUM({col}2:{col}{last})" for col in "BCD"]
             + [f"=D{t}/B{t}", f"=B{t}/Summary!$B$2", f"=C{t}/Summary!$C$2"])
    for cell in c[t]:
        cell.font = Font(bold=True)
    style(c, (22, 16, 16, 16, 12, 18, 18))
    money(c, (1, 2, 3), (4, 5, 6))

    n = book.create_sheet("Notes")
    for line in ["Budget: Budget_Monthly and Budget_GA sheets of the data workbook.",
                 "Actual revenue: progress certificates grossed up for the advance recovery (same rule as load_sales.py).",
                 "Actual cost: purchase invoices (net of VAT) + site costs. Actual G&A: GA_Cleaned.xlsx.",
                 "Variance = Actual - Budget. For costs a positive variance means over budget.",
                 "Budget is a plan for the planned billing, so compare cost % of revenue, not only cost amounts.",
                 "Zakat is not included (approximate entry, kept in the ledger only)."]:
        n.append([line])
    book.save(OUT)

    print(f"Saved {OUT.name}")
    print(f"Revenue budget {b_rev:,.2f} | actual {a_rev:,.2f} | var {a_rev - b_rev:,.2f}")
    print(f"Cost    budget {b_cost:,.2f} | actual {a_cost:,.2f} | var {a_cost - b_cost:,.2f}")
    print(f"G&A     budget {bud_ga:,.2f} | actual {act_ga:,.2f}")
    print(f"Check vs ledger: revenue diff {a_rev - LEDGER_REVENUE:,.2f} | cost diff {a_cost - LEDGER_COST:,.2f}")


if __name__ == "__main__":
    try:
        main()
    except Exception as error:
        print(f"\nSTOPPED: {error}")
        sys.exit(1)
