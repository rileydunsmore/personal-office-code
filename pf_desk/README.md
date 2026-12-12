# pf_desk: Personal Finance Review Desk tools

Code for the household finance desk in `C:\00_Personal Office\40_Personal Finance`.
**No real financial data in this repo**; only code, the starter rules and a fake-data generator.

| File | What it does |
|---|---|
| `taxonomy.py` | The 5 buckets (Income, Fixed Essentials, Discretionary Living, Savings & Investments, Debt Reduction) + Transfers, and sub-categories |
| `build_templates.py` | Creates the empty ledger, budget and net worth workbooks (never overwrites) |
| `desk.py` | `refresh`: writes budget Actuals and `40_Dashboard/data.js`; `check`: ledger QA. `append_transactions()` is what the office uses to add statement lines (dedupes, applies rules, flags unknowns) |
| `category_rules.starter.csv` | Starter merchant rules (BC/Canada); the live copy is `90_Desk/category_rules.csv` |
| `dashboard/index.html` | Self-contained dashboard (no internet needed); reads `data.js` from the same folder |
| `refresh_dashboard.bat`, `serve_dashboard.bat` | Windows launchers, copied to `90_Desk/tools` |
| `parse_cibc_chequing.py` | Reads CIBC chequing PDF statements; ties each one out from the running balance |
| `parse_cibc_visa.py` | Reads CIBC Visa PDF statements and ties each one out |
| `sample_data.py` | Fills a scratch folder with fake data to preview the dashboard |

On the PC the tools run from `40_Personal Finance\90_Desk\tools\`. Needs Python 3 with `openpyxl` (`py -m pip install openpyxl`). The dashboard itself needs nothing.
