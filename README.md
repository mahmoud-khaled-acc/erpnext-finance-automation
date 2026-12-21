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
| Power BI | `dashboard/MEP_Dashboard.pbix`, `dashboard/MEP_Dashboard.pdf` | Three pages: receivables and cash flow, project profitability, budget vs actual and FY2026 forecast. The PDF is there for reading without Power BI |
| n8n | `n8n/` | Weekly email of overdue receivables pulled from the ERPNext API |

## Key results (FY2025, SAR)

- Revenue 31.49M, direct cost 25.61M, gross profit 5.88M (18.7%).
- Net profit 3.82M after G&A of 2.06M. At 31-12-2025: total assets 16.47M, equity 4.34M, AR 7.98M, retention 2.52M, AP 2.89M, VAT payable 4.81M. Trial balance balanced and report totals match the ledger.
- HVAC margin is 13.4% vs 27.2% for fire doors. The weakest project (P03, 9.6%) spends 43% of revenue on materials vs 32% on the best project.
- 38% of receivables are overdue (3.07M of 7.98M), and 10.50M is held in receivables and retention (7.98M + 2.52M) at year end.
- Budget vs actual: revenue 1.26M below budget, margin 18.7% vs 22.6% planned, driven by materials (+385K) and delayed projects.
- Existing contracts only cover about 3.0M of FY2026 revenue (they finish in Q1), so any forecast beyond that depends on new work.

### Cash bridge

Cash fell from 3.00M to 1.76M despite the profit, because collections did not cover the year's payments. Each line comes from the bank account or a control account in the ledger:

| Cash bridge FY2025 | SAR |
|---|---|
| Opening cash | 3,000,000.00 |
| Collections from customers | +26,413,891.03 |
| Supplier payments | -20,428,727.70 |
| Site costs (direct labour 3,823,448.60 and site overheads 1,510,513.35) | -5,333,961.95 |
| G&A paid (G&A 2,059,852.69 less depreciation 168,000.00) | -1,891,852.69 |
| **Closing cash** | **1,759,348.69** |

## Financial statements

The four statements behind these figures are in `reports/`:

| Statement | File | What it shows |
|---|---|---|
| Profit and loss | [`reports/Profit_and_Loss_FY2025.xlsx`](reports/Profit_and_Loss_FY2025.xlsx) | Revenue 31,493,766.18, expenses 27,672,536.65, profit 3,821,229.53 |
| Balance sheet | [`reports/Balance_Sheet_FY2025.xlsx`](reports/Balance_Sheet_FY2025.xlsx) | Assets 16,472,530.66 = liabilities 8,307,301.13 + equity 4,344,000.00 + profit 3,821,229.53 |
| Trial balance | [`reports/Trial_Balance_FY2025.xlsx`](reports/Trial_Balance_FY2025.xlsx) | Debits equal credits, 125,444,981.69 each |
| Cash flow | [`reports/Cash_Flow_FY2025.xlsx`](reports/Cash_Flow_FY2025.xlsx) | Closing cash 1,759,348.69 (see the note on its profit line below) |

PDF copies of the P&L, balance sheet and trial balance are in the same folder.

## Reconciliation notes

- The ERPNext cash-flow report opens from a profit line of 3,641,082.14, while the P&L, trial balance and balance sheet all carry 3,821,229.53; the 180,147.39 difference sits in that report's own profit calculation, so 3,821,229.53 is the figure used throughout this README.
- The 3,000,000.00 opening balance was posted inside FY2025 rather than carried in from 2024, so `aging_cashflow.py` shows it as opening cash and a movement of -1,240,651.31, while the ERPNext cash-flow report starts from 0 and shows a net change of +1,759,348.69. Both end at the same closing bank balance, 1,759,348.69, which is what the trial balance shows.
- DSO is 92 days on net revenue (AR 7,975,872.42 / revenue 31,493,766.18 x 365), which is what `aging_cashflow.py` prints. The Power BI tile shows 80.38 days, the same AR over VAT-inclusive revenue.

## Setup

1. ERPNext running locally (Docker) with the company, chart of accounts and projects created. The URL and company name sit at the top of `load_sales.py`; override them with `ERPNEXT_URL` and `ERPNEXT_COMPANY` if needed.
2. API key and secret in a local `keys.txt` (one line: `key secret`). **Never commit this file.**
3. `pip install -r requirements.txt`
4. From the `scripts/` folder (scripts and data stay together), for example:

```
python load_sales.py            # check only, nothing written
python load_sales.py --limit 3  # try 3 invoices
python load_sales.py --go       # load everything
python aging_cashflow.py
```

## Notes and limits

- G&A is not allocated to projects (allocating it brings P03 to roughly 3% margin).
- The forecast's new-business, cost and G&A growth inputs are illustrative, not predictions.
- Inventory was done in a separate test company so it does not affect the main books.

## Tools

ERPNext, Python (openpyxl, requests), Excel, Power BI, n8n, Docker.
