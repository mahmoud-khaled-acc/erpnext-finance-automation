# ERPNext Finance Automation: FY2025 MEP Contractor (simulated)

End-to-end finance automation practice project on **ERPNext**, using a fully **simulated** dataset for a Saudi MEP contractor ("Gulf Shield MEP Contracting": fire fighting, fire alarm, HVAC, fire doors; 10 projects, 21 vendors). All data is fictional.

A full fiscal year was loaded into ERPNext through its REST API with Python, reconciled to the ledger, then used for reporting, dashboards, budgeting and automation.

![Receivables and cash flow](docs/images/dashboard_ar_cash.webp)

![Project profitability](docs/images/dashboard_profitability.webp)

![Budget vs actual and forecast](docs/images/dashboard_budget_forecast.webp)

## What it does

| Area | Script / file | Result |
|---|---|---|
| Load sales cycle | `load_sales.py` | Advances, progress certificates (retention, VAT, advance recovery) and receipts. Re-runnable, ends with a ledger reconciliation |
| Load purchases | `load_purchases.py` | Supplier and subcontractor invoices by project and cost category |
| Clean raw G&A file | `load_ga.py`, `GA_Cleaned.xlsx` | Messy expense export cleaned (34 conflicting account names, 3 text dates, duplicates) with a log of every change, then loaded |
| Project profitability | `project_profitability.py` | Margin per project and service, straight from the general ledger |
| Aging and cash flow | `aging_cashflow.py` | AR/AP aging, monthly cash flow from the bank account, DSO, reconciled to accounts 1201 and 2101 |
| Budget vs actual | `budget_vs_actual.py` | Revenue, cost, G&A by project and cost category |
| FY2026 forecast | `forecast_2026.py` | 3 scenarios from remaining contract backlog plus editable new-business assumptions |
| Inventory sample | `add_items.py`, `stock_receipt.py`, `stock_issue.py` | Items, receipt and issue to a project, in a separate test company |
| Power BI | `dashboard/MEP_Dashboard.pbix` | Receivables and cash flow page, project profitability page |
| n8n | `n8n/` | Weekly email of overdue receivables pulled from the ERPNext API |

## Key results (FY2025, SAR)

- Revenue 31.49M, direct cost 25.61M, gross profit 5.88M (18.7%). Trial balance balanced; report totals match the ledger.
- HVAC margin is 13.4% vs 27.2% for fire doors. The weakest project (P03, 9.6%) spends 43% of revenue on materials vs 32% on the best project.
- 38% of receivables are overdue (3.07M of 7.98M). Cash fell from 3.0M to 1.76M despite a profit, because about 10.5M is tied up in receivables and retention.
- Budget vs actual: revenue 1.26M below budget, margin 18.7% vs 22.6% planned, driven by materials (+385K) and delayed projects.
- Existing contracts only cover about 3.0M of FY2026 revenue (they finish in Q1), so any forecast beyond that depends on new work.

## Setup

1. ERPNext running locally (Docker, `http://localhost:8080`) with the company, chart of accounts and projects created.
2. API key and secret in a local `keys.txt` (one line: `key secret`). **Never commit this file.**
3. `pip install openpyxl requests`
4. From the `scripts/` folder (scripts and data stay together), for example:

```
python load_sales.py            # check only, nothing written
python load_sales.py --limit 3  # try 3 invoices
python load_sales.py --go       # load everything
python aging_cashflow.py
```

## Notes and limits

- Zakat is a simplified training entry, not a filing calculation.
- G&A is not allocated to projects (allocating it brings P03 to roughly 3% margin).
- The forecast's new-business, cost and G&A growth inputs are illustrative, not predictions.
- Inventory was done in a separate test company so it does not affect the main books.

## Tools

ERPNext, Python (openpyxl, requests), Excel, Power BI, n8n, Docker.
