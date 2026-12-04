from __future__ import annotations

import csv
import json
from collections import defaultdict
from datetime import datetime
from pathlib import Path
from typing import Any

FIELDNAMES = ["date", "category", "amount", "payment_method", "note"]


def load_budgets(budget_file: Path) -> dict[str, Any]:
    if not budget_file.exists():
        return {
            "currency": "PKR",
            "monthly_budgets": {},
            "alert_threshold_pct": 80,
        }
    with budget_file.open("r", encoding="utf-8") as f:
        return json.load(f)


def ensure_csv(csv_file: Path) -> None:
    csv_file.parent.mkdir(parents=True, exist_ok=True)
    if not csv_file.exists():
        with csv_file.open("w", newline="", encoding="utf-8") as f:
            writer = csv.DictWriter(f, fieldnames=FIELDNAMES)
            writer.writeheader()


def validate_date(date_str: str) -> str:
    parsed = datetime.strptime(date_str, "%Y-%m-%d")
    return parsed.strftime("%Y-%m-%d")


def add_expense(
    csv_file: Path,
    budget_file: Path,
    amount: float,
    category: str,
    date_str: str | None = None,
    payment_method: str = "Cash",
    note: str = "",
) -> list[str]:
    if amount <= 0:
        raise ValueError("Amount must be greater than 0.")

    ensure_csv(csv_file)
    clean_category = category.strip().title()
    clean_date = (
        validate_date(date_str)
        if date_str
        else datetime.now().strftime("%Y-%m-%d")
    )

    row = {
        "date": clean_date,
        "category": clean_category,
        "amount": f"{amount:.2f}",
        "payment_method": payment_method.strip().title(),
        "note": note.strip(),
    }

    with csv_file.open("a", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=FIELDNAMES)
        writer.writerow(row)

    return check_budget_alerts(csv_file, budget_file, clean_date[:7], clean_category)


def read_expenses(csv_file: Path) -> list[dict[str, Any]]:
    ensure_csv(csv_file)
    records: list[dict[str, Any]] = []
    with csv_file.open("r", newline="", encoding="utf-8") as f:
        reader = csv.DictReader(f)
        for item in reader:
            if not item.get("date"):
                continue
            records.append(
                {
                    "date": item["date"].strip(),
                    "category": item["category"].strip().title(),
                    "amount": float(item["amount"]),
                    "payment_method": (item.get("payment_method") or "Cash").strip(),
                    "note": (item.get("note") or "").strip(),
                }
            )
    return records


def check_budget_alerts(
    csv_file: Path,
    budget_file: Path,
    month_str: str,
    category: str | None = None,
) -> list[str]:
    budget_cfg = load_budgets(budget_file)
    currency = budget_cfg.get("currency", "PKR")
    budgets: dict[str, float] = {
        k.title(): float(v) for k, v in budget_cfg.get("monthly_budgets", {}).items()
    }
    threshold_pct = float(budget_cfg.get("alert_threshold_pct", 80))

    spent_by_cat: dict[str, float] = defaultdict(float)
    for rec in read_expenses(csv_file):
        if rec["date"].startswith(month_str):
            spent_by_cat[rec["category"]] += rec["amount"]

    target_categories = [category.title()] if category else list(budgets.keys())
    alerts: list[str] = []

    for cat in target_categories:
        if cat not in budgets or budgets[cat] <= 0:
            continue
        limit = budgets[cat]
        spent = spent_by_cat.get(cat, 0.0)
        usage_pct = (spent / limit) * 100.0

        if spent > limit:
            alerts.append(
                f"ALERT [{cat}]: Exceeded {month_str} budget! "
                f"Spent {currency} {spent:,.2f} / {limit:,.2f} ({usage_pct:.1f}%)."
            )
        elif usage_pct >= threshold_pct:
            alerts.append(
                f"WARNING [{cat}]: Reached {usage_pct:.1f}% of {month_str} budget "
                f"({currency} {spent:,.2f} / {limit:,.2f})."
            )

    return alerts


def generate_monthly_summary(
    csv_file: Path,
    budget_file: Path,
    month_str: str,
    export_excel_path: Path | None = None,
) -> dict[str, Any]:
    budget_cfg = load_budgets(budget_file)
    currency = budget_cfg.get("currency", "PKR")
    budgets: dict[str, float] = {
        k.title(): float(v) for k, v in budget_cfg.get("monthly_budgets", {}).items()
    }

    month_rows = [r for r in read_expenses(csv_file) if r["date"].startswith(month_str)]
    category_totals: dict[str, float] = defaultdict(float)
    total_spent = 0.0

    for r in month_rows:
        category_totals[r["category"]] += r["amount"]
        total_spent += r["amount"]

    all_cats = sorted(set(category_totals.keys()) | set(budgets.keys()))
    breakdown = []
    for cat in all_cats:
        spent = category_totals.get(cat, 0.0)
        limit = budgets.get(cat)
        remaining = (limit - spent) if limit is not None else None
        pct_used = ((spent / limit) * 100.0) if (limit and limit > 0) else None
        breakdown.append(
            {
                "category": cat,
                "spent": round(spent, 2),
                "budget": round(limit, 2) if limit is not None else None,
                "remaining": round(remaining, 2) if remaining is not None else None,
                "pct_used": round(pct_used, 1) if pct_used is not None else None,
            }
        )

    summary = {
        "month": month_str,
        "currency": currency,
        "transaction_count": len(month_rows),
        "total_spent": round(total_spent, 2),
        "breakdown": breakdown,
        "alerts": check_budget_alerts(csv_file, budget_file, month_str),
    }

    if export_excel_path:
        export_summary_to_excel(summary, month_rows, export_excel_path)

    return summary


def export_summary_to_excel(
    summary: dict[str, Any],
    transactions: list[dict[str, Any]],
    output_path: Path,
) -> None:
    try:
        from openpyxl import Workbook
    except ImportError as exc:
        raise RuntimeError(
            "openpyxl is required for Excel export. Install it via: pip install openpyxl"
        ) from exc

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()

    ws_summary = wb.active
    ws_summary.title = "Monthly Summary"
    ws_summary.append(["Month", summary["month"]])
    ws_summary.append(["Currency", summary["currency"]])
    ws_summary.append(["Transactions", summary["transaction_count"]])
    ws_summary.append(["Total Spent", summary["total_spent"]])
    ws_summary.append([])
    ws_summary.append(["Category", "Spent", "Budget", "Remaining", "% Used"])

    for item in summary["breakdown"]:
        ws_summary.append(
            [
                item["category"],
                item["spent"],
                item["budget"] if item["budget"] is not None else "N/A",
                item["remaining"] if item["remaining"] is not None else "N/A",
                item["pct_used"] if item["pct_used"] is not None else "N/A",
            ]
        )

    ws_tx = wb.create_sheet(title="Transactions")
    ws_tx.append(["Date", "Category", "Amount", "Payment Method", "Note"])
    for r in transactions:
        ws_tx.append(
            [r["date"], r["category"], r["amount"], r["payment_method"], r["note"]]
        )

    wb.save(output_path)