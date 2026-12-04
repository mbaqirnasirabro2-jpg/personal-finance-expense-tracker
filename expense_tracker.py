from __future__ import annotations

import argparse
from datetime import datetime
from pathlib import Path

from src.tracker import add_expense, generate_monthly_summary

BASE_DIR = Path(__file__).resolve().parent
CSV_PATH = BASE_DIR / "data" / "expenses.csv"
BUDGET_PATH = BASE_DIR / "budgets.json"
REPORTS_DIR = BASE_DIR / "reports"


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Personal Finance & Expense Tracker (CSV / Excel / CLI)"
    )
    subparsers = parser.add_subparsers(dest="command", required=True)

    # Add expense command
    add_p = subparsers.add_parser("add", help="Add a daily expense entry")
    add_p.add_argument("--amount", type=float, required=True, help="Expense amount")
    add_p.add_argument("--category", type=str, required=True, help="Expense category")
    add_p.add_argument(
        "--date",
        type=str,
        default=None,
        help="Date in YYYY-MM-DD format (defaults to today)",
    )
    add_p.add_argument(
        "--method",
        type=str,
        default="Cash",
        help="Payment method (Cash, Card, Bank, Wallet)",
    )
    add_p.add_argument("--note", type=str, default="", help="Short description")

    # Monthly summary command
    sum_p = subparsers.add_parser(
        "summary", help="Generate monthly expense summary and budget status"
    )
    sum_p.add_argument(
        "--month",
        type=str,
        default=datetime.now().strftime("%Y-%m"),
        help="Target month in YYYY-MM format (defaults to current month)",
    )
    sum_p.add_argument(
        "--excel",
        action="store_true",
        help="Export monthly report to an .xlsx file in reports/",
    )

    return parser


def main() -> None:
    parser = build_parser()
    args = parser.parse_args()

    if args.command == "add":
        alerts = add_expense(
            csv_file=CSV_PATH,
            budget_file=BUDGET_PATH,
            amount=args.amount,
            category=args.category,
            date_str=args.date,
            payment_method=args.method,
            note=args.note,
        )
        print(f"Saved expense: {args.amount:.2f} under [{args.category.title()}].")
        for alert in alerts:
            print(alert)

    elif args.command == "summary":
        excel_file = (
            REPORTS_DIR / f"expense_summary_{args.month}.xlsx" if args.excel else None
        )
        summary = generate_monthly_summary(
            csv_file=CSV_PATH,
            budget_file=BUDGET_PATH,
            month_str=args.month,
            export_excel_path=excel_file,
        )
        curr = summary["currency"]
        print(f"\n=== Monthly Summary: {summary['month']} ===")
        print(f"Transactions : {summary['transaction_count']}")
        print(f"Total Spent  : {curr} {summary['total_spent']:,.2f}\n")
        print(f"{'Category':<15} {'Spent':>12} {'Budget':>12} {'Remaining':>12} {'% Used':>8}")
        print("-" * 65)

        for row in summary["breakdown"]:
            spent_s = f"{row['spent']:,.2f}"
            budget_s = f"{row['budget']:,.2f}" if row["budget"] is not None else "—"
            rem_s = f"{row['remaining']:,.2f}" if row["remaining"] is not None else "—"
            pct_s = f"{row['pct_used']:.1f}%" if row["pct_used"] is not None else "—"
            print(f"{row['category']:<15} {spent_s:>12} {budget_s:>12} {rem_s:>12} {pct_s:>8}")

        if summary["alerts"]:
            print("\nBudget Alerts:")
            for alert in summary["alerts"]:
                print(f"  - {alert}")

        if excel_file:
            print(f"\nExcel report exported to: {excel_file}")


if __name__ == "__main__":
    main()