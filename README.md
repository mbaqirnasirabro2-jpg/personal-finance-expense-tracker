# Personal Finance & Expense Tracker

A lightweight command-line **Personal Finance & Expense Tracker** built in Python to log daily expenses, monitor monthly category budgets with threshold alerts, view category-wise spending summaries, and export formatted Excel reports.

## Features

- **CLI Expense Logging:** Add daily expenses with amount, category, date, payment method, and notes.
- **CSV Storage:** Stores records cleanly in `data/expenses.csv` for portability and easy inspection.
- **Budget Alerts & Warnings:** Tracks monthly spending against limits defined in `budgets.json` and triggers warnings (default `80%`) and over-budget alerts (`> 100%`).
- **Monthly Summary Table:** Displays total transactions, total spend, category budgets, remaining balances, and percentage used.
- **Excel Report Export:** Exports a multi-sheet workbook (`Monthly Summary` and `Transactions`) to `reports/` via `--excel`.

## Project Structure

```text
personal-finance-expense-tracker/
├── data/
│   └── expenses.csv
├── reports/
├── src/
│   ├── __init__.py
│   └── tracker.py
├── budgets.json
├── expense_tracker.py
├── README.md
└── requirements.txt