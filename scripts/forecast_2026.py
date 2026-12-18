"""FY2026 forecast (3 scenarios) from the remaining contract backlog + a new-business assumption.
Needs budget_vs_actual.py, MEP_Simulated_Data_FY2025.xlsx and GA_Cleaned.xlsx in the same folder.

python forecast_2026.py -> writes Forecast_2026.xlsx
Every assumption is an input cell in the Assumptions and Backlog sheets: change it in Excel and the model recalculates.
"""
import sys
from collections import defaultdict

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as L

import budget_vs_actual as bva

OUT = bva.HERE / "Forecast_2026.xlsx"
MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
SCEN = ["Conservative", "Base", "Optimistic"]
HEAD = PatternFill("solid", fgColor="1F3864")
INPUT = PatternFill("solid", fgColor="FFF2CC")  # yellow = you can change it
NUM, PCT = "#,##0;[Red]-#,##0", "0.0%;[Red]-0.0%"


def header(sheet, row, last_col):
    for c in range(1, last_col + 1):
        cell = sheet.cell(row, c)
        cell.font, cell.fill = Font(bold=True, color="FFFFFF"), HEAD
        cell.alignment = Alignment(horizontal="center", wrap_text=True)


def pace(wb):
    """Average monthly progress gained over the last 3 months, per project."""
    prog = defaultdict(list)
    for r in sorted(bva.rows(wb, "Project_Progress"), key=lambda r: str(r["Month"])):
        prog[r["ProjectID"]].append(bva.num(r["ActualCumProgress"]))
    return {p: (v[-1], max(0.0, (v[-1] - v[max(0, len(v) - 4)]) / min(3, len(v) - 1)) if len(v) > 1 else 0)
            for p, v in prog.items()}


def main():
    projects, _, act_rev, _, act_cost, _, _, _, act_ga = bva.collect()
    progress = pace(openpyxl.load_workbook(bva.DATA, data_only=True))
    rev25, cost25 = sum(act_rev.values()), sum(act_cost.values())
    book = openpyxl.Workbook()

    # ---- Assumptions
    a = book.active
    a.title = "Assumptions"
    a.append(["Assumption (yellow cells are inputs)"] + SCEN + ["Note"])
    a.append(["New business revenue in 2026, % of FY2025 revenue", 0, 0.4, 0.7,
              "Illustrative. Existing contracts only cover the backlog."])
    a.append(["New business start month (1-12)", 4, 4, 3, "Month the first billing of new work starts"])
    a.append(["Direct cost % of revenue on new work", 0.83, round(cost25 / rev25, 4), 0.774,
              "Base = FY2025 actual, Optimistic = FY2025 budget, Conservative = 1.7 points worse than actual"])
    a.append(["G&A growth vs FY2025", 0.08, 0.05, 0.03, "Applied to the FY2025 actual G&A, spread evenly"])
    a.append([])
    a.append(["FY2025 reference (actual)", "Value"])
    a.append(["Revenue", round(rev25, 2)])
    a.append(["Direct cost", round(cost25, 2)])
    a.append(["G&A", round(act_ga, 2)])
    for r in (2, 3, 4, 5):
        for c in (2, 3, 4):
            a.cell(r, c).fill = INPUT
        for c in (2, 3, 4):
            a.cell(r, c).number_format = PCT if r != 3 else "0"
    for r in (8, 9, 10):
        a.cell(r, 2).number_format = NUM
    header(a, 1, 5)
    header(a, 7, 2)
    for letter, width in zip("ABCDE", (52, 15, 15, 15, 78)):
        a.column_dimensions[letter].width = width

    # ---- Backlog (existing contracts)
    b = book.create_sheet("Backlog")
    b.append(["Project", "Contract value", "Progress to date", "Revenue to date", "Backlog",
              "Pace (% of contract / month)", "FY2025 cost % of revenue"] + MONTHS + ["FY2026 total"])
    ids = sorted(projects)
    for i, pid in enumerate(ids):
        r = i + 2
        done, rate = progress.get(pid, (0, 0))
        row = [f"{pid} - {projects[pid]['ProjectName']}", bva.num(projects[pid]["ContractValue"]), done,
               round(act_rev[pid], 2), f"=IF(B{r}-D{r}<1,0,ROUND(B{r}-D{r},2))", round(rate, 4),
               round(act_cost[pid] / act_rev[pid], 4)]
        for m in range(12):
            prev = f"SUM($H{r}:{L(7 + m)}{r})" if m else "0"
            row.append(f"=MAX(0,ROUND(MIN($F{r}*$B{r},$E{r}-{prev}),2))")
        row.append(f"=SUM(H{r}:S{r})")
        b.append(row)
        for c in (3, 6, 7):
            b.cell(r, c).number_format = PCT
        b.cell(r, 6).fill = INPUT
    last = len(ids) + 1
    t = last + 1
    b.append(["Total", f"=SUM(B2:B{last})", "", f"=SUM(D2:D{last})", f"=SUM(E2:E{last})", "", ""]
             + [f"=SUM({L(c)}2:{L(c)}{last})" for c in range(8, 21)])
    for row in b.iter_rows(min_row=2):
        for c in (1, 3, 4, 7) + tuple(range(7, 20)):
            row[c].number_format = NUM
    for r in range(2, t + 1):
        for c in (3, 6, 7):
            b.cell(r, c).number_format = PCT
    for cell in b[t]:
        cell.font = Font(bold=True)
    header(b, 1, 20)
    b.column_dimensions["A"].width = 48
    for c in range(2, 21):
        b.column_dimensions[L(c)].width = 14
    b.row_dimensions[1].height = 45
    b.freeze_panes = "B2"

    # ---- Forecast (3 blocks)
    f = book.create_sheet("Forecast")
    f.append(["FY2026 monthly forecast (SAR)"] + MONTHS + ["FY2026"])
    f.append(["Month number"] + list(range(1, 13)))
    header(f, 1, 14)
    labels = ["Revenue - existing contracts", "Revenue - new business", "Total revenue",
              "Direct cost - existing contracts", "Direct cost - new business", "Total direct cost",
              "Gross profit", "Gross margin %", "G&A", "Operating profit"]
    anchor = {}
    for s, name in enumerate(SCEN):
        top = 4 + s * 13
        anchor[name] = top
        col = L(2 + s)  # scenario column in Assumptions
        f.cell(top, 1, name.upper()).font = Font(bold=True, color="FFFFFF")
        for c in range(1, 15):
            f.cell(top, c).fill = HEAD
        for k, label in enumerate(labels):
            f.cell(top + 1 + k, 1, label)
        for m in range(12):
            c, bc = L(2 + m), L(8 + m)
            r = lambda k: top + 1 + k
            f[f"{c}{r(0)}"] = f"=Backlog!{bc}{t}"
            f[f"{c}{r(1)}"] = (f"=IF({c}$2>=Assumptions!${col}$3,"
                               f"Assumptions!${col}$2*Assumptions!$B$8/(13-Assumptions!${col}$3),0)")
            f[f"{c}{r(2)}"] = f"={c}{r(0)}+{c}{r(1)}"
            f[f"{c}{r(3)}"] = f"=SUMPRODUCT(Backlog!{bc}2:{bc}{last},Backlog!$G$2:$G${last})"
            f[f"{c}{r(4)}"] = f"={c}{r(1)}*Assumptions!${col}$4"
            f[f"{c}{r(5)}"] = f"={c}{r(3)}+{c}{r(4)}"
            f[f"{c}{r(6)}"] = f"={c}{r(2)}-{c}{r(5)}"
            f[f"{c}{r(7)}"] = f"=IF({c}{r(2)}=0,0,{c}{r(6)}/{c}{r(2)})"
            f[f"{c}{r(8)}"] = f"=Assumptions!$B$10*(1+Assumptions!${col}$5)/12"
            f[f"{c}{r(9)}"] = f"={c}{r(6)}-{c}{r(8)}"
        for k in (0, 1, 2, 3, 4, 5, 6, 8, 9):
            f[f"N{top + 1 + k}"] = f"=SUM(B{top + 1 + k}:M{top + 1 + k})"
        f[f"N{top + 8}"] = f"=IF(N{top + 3}=0,0,N{top + 7}/N{top + 3})"
        for k in range(10):
            for c in range(2, 15):
                f.cell(top + 1 + k, c).number_format = PCT if k == 7 else NUM
        for k in (2, 6, 9):
            for c in range(1, 15):
                f.cell(top + 1 + k, c).font = Font(bold=True)
    f.column_dimensions["A"].width = 36
    for c in range(2, 15):
        f.column_dimensions[L(c)].width = 13
    f.freeze_panes = "B3"

    # ---- Summary
    s = book.create_sheet("Summary", 0)
    s.append(["FY2026 forecast vs FY2025 actual (SAR)", "FY2025 actual"] + SCEN)
    lines = [("Revenue", 3, "=Assumptions!B8"), ("  of which existing contracts", 1, None),
             ("Direct cost", 6, "=Assumptions!B9"), ("Gross profit", 7, "=B2-B4"),
             ("Gross margin %", 8, "=B5/B2"), ("G&A", 9, "=Assumptions!B10"),
             ("Operating profit (before zakat)", 10, "=B5-B7"), ("Operating margin %", None, "=B8/B2")]
    for label, k, base in lines:
        row = [label, base]
        r = s.max_row + 1
        for name in SCEN:
            top = anchor[name]
            if k is None:
                row.append(f"={L(len(row) + 1)}8/{L(len(row) + 1)}2")
            else:
                row.append(f"=Forecast!N{top + k}")
        s.append(row)
    s["B3"] = None
    for r in range(2, 10):
        pct = r in (6, 9)
        for c in range(2, 6):
            s.cell(r, c).number_format = PCT if pct else NUM
    for r in (2, 5, 8):
        for cell in s[r]:
            cell.font = Font(bold=True)
    header(s, 1, 5)
    s.column_dimensions["A"].width = 40
    for letter in "BCDE":
        s.column_dimensions[letter].width = 17
    s.append([])
    for line in ["Existing contracts finish in Q1 2026 at their recent pace: anything beyond that needs new projects.",
                 "New business, cost ratios and G&A growth are illustrative inputs (Assumptions sheet), not predictions.",
                 "Zakat is not included. Cash timing (DSO, retention) is not modelled."]:
        s.append([line])
    book.save(OUT)
    print(f"Saved {OUT.name}")
    print(f"Backlog {sum(max(0, bva.num(projects[p]['ContractValue']) - act_rev[p]) for p in ids):,.2f}")


if __name__ == "__main__":
    try:
        main()
    except Exception as error:
        print(f"\nSTOPPED: {error}")
        sys.exit(1)
