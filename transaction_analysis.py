
from collections import defaultdict
from datetime import datetime
from decimal import Decimal, InvalidOperation


CATEGORIES = [
    "SALARY", "EMI", "CHARGES", "INTEREST",
    "UPI", "NEFT", "IMPS", "RTGS",
    "ATM", "POS", "CASH", "OTHER"
]


def to_decimal(value):
    """Convert an amount safely into Decimal."""
    try:
        return Decimal(str(value or 0).replace(",", "").strip())
    except InvalidOperation:
        raise ValueError(f"Invalid amount: {value}")


def classify_transaction(description):
    """Classify a transaction using description keywords."""

    text = str(description).upper()

    rules = {
        "SALARY": ["SALARY", "PAYROLL"],
        "EMI": ["EMI", "LOAN REPAYMENT", "LOAN INSTALMENT"],
        "CHARGES": ["CHARGE", "FEE", "PENALTY", "GST"],
        "INTEREST": ["INTEREST", "INT.PD", "INT CREDIT"],
        "UPI": ["UPI"],
        "NEFT": ["NEFT"],
        "IMPS": ["IMPS"],
        "RTGS": ["RTGS"],
        "ATM": ["ATM", "CASH WITHDRAWAL"],
        "POS": ["POS", "CARD PURCHASE", "DEBIT CARD"],
        "CASH": ["CASH DEPOSIT", "CASH PAID", "CASH DEP"],
    }

    for category, keywords in rules.items():
        if any(keyword in text for keyword in keywords):
            return category

    return "OTHER"


def analyze_transactions(transactions):
    """Analyse a list of already validated transactions."""

    category_summary = defaultdict(
        lambda: {
            "debit_count": 0,
            "credit_count": 0,
            "debit_total": Decimal("0"),
            "credit_total": Decimal("0")
        }
    )

    daily_summary = defaultdict(
        lambda: {
            "debit_count": 0,
            "credit_count": 0,
            "debit_total": Decimal("0"),
            "credit_total": Decimal("0")
        }
    )

    monthly_summary = defaultdict(
        lambda: {
            "debit_count": 0,
            "credit_count": 0,
            "debit_total": Decimal("0"),
            "credit_total": Decimal("0")
        }
    )

    total_debit = Decimal("0")
    total_credit = Decimal("0")
    debit_count = 0
    credit_count = 0

    for transaction in transactions:
        date_text = str(transaction["date"])
        date_obj = datetime.strptime(date_text, "%Y-%m-%d").date()

        debit = to_decimal(transaction.get("debit", 0))
        credit = to_decimal(transaction.get("credit", 0))

        if debit < 0 or credit < 0:
            raise ValueError("Negative transaction amounts are not allowed.")

        if debit > 0 and credit > 0:
            raise ValueError(
                f"Transaction cannot have both debit and credit: {date_text}"
            )

        if debit == 0 and credit == 0:
            raise ValueError(
                f"Transaction has no debit or credit amount: {date_text}"
            )

        category = classify_transaction(
            transaction.get("description", "")
        )

        day = date_obj.isoformat()
        month = date_obj.strftime("%Y-%m")

        for summary in (
            category_summary[category],
            daily_summary[day],
            monthly_summary[month]
        ):
            if debit > 0:
                summary["debit_count"] += 1
                summary["debit_total"] += debit
            else:
                summary["credit_count"] += 1
                summary["credit_total"] += credit

        if debit > 0:
            total_debit += debit
            debit_count += 1
        else:
            total_credit += credit
            credit_count += 1

    return {
        "transaction_count": len(transactions),
        "debit_count": debit_count,
        "credit_count": credit_count,
        "total_debit": total_debit,
        "total_credit": total_credit,
        "category_summary": dict(category_summary),
        "daily_summary": dict(daily_summary),
        "monthly_summary": dict(monthly_summary)
    }


def print_report(report):
    """Print a readable analysis report."""

    print("\n========== BALANCECHECK TRANSACTION REPORT ==========")

    print("Total transactions:", report["transaction_count"])
    print("Debit transactions:", report["debit_count"])
    print("Credit transactions:", report["credit_count"])
    print("Total debit: Rs.", report["total_debit"])
    print("Total credit: Rs.", report["total_credit"])

    print("\n---------- CATEGORY SUMMARY ----------")

    for category, data in sorted(report["category_summary"].items()):
        print(f"\n{category}")
        print("  Debit count:", data["debit_count"])
        print("  Debit total: Rs.", data["debit_total"])
        print("  Credit count:", data["credit_count"])
        print("  Credit total: Rs.", data["credit_total"])

    print("\n---------- DAILY SUMMARY ----------")

    for date, data in sorted(report["daily_summary"].items()):
        print(
            date,
            "| Debit:", data["debit_total"],
            "| Credit:", data["credit_total"]
        )

    print("\n---------- MONTHLY SUMMARY ----------")

    for month, data in sorted(report["monthly_summary"].items()):
        print(
            month,
            "| Debit:", data["debit_total"],
            "| Credit:", data["credit_total"]
        )


if __name__ == "__main__":

    # Synthetic test data only — not a real bank statement.
    sample_transactions = [
        {
            "date": "2026-11-02",
            "description": "SALARY CREDIT",
            "debit": 0,
            "credit": 5000
        },
        {
            "date": "2026-11-02",
            "description": "UPI PAYMENT",
            "debit": 1000,
            "credit": 0
        },
        {
            "date": "2026-11-03",
            "description": "ATM WITHDRAWAL",
            "debit": 2000,
            "credit": 0
        },
        {
            "date": "2026-11-04",
            "description": "NEFT CREDIT",
            "debit": 0,
            "credit": 14000
        },
        {
            "date": "2026-11-04",
            "description": "POS PURCHASE",
            "debit": 500,
            "credit": 0
        },
        {
            "date": "2026-11-05",
            "description": "EMI PAYMENT",
            "debit": 2500,
            "credit": 0
        },
        {
            "date": "2026-11-05",
            "description": "INTEREST CREDIT",
            "debit": 0,
            "credit": 25
        },
        {
            "date": "2026-11-06",
            "description": "BANK CHARGES",
            "debit": 25,
            "credit": 0
        },
        {
            "date": "2026-11-06",
            "description": "CASH DEPOSIT",
            "debit": 0,
            "credit": 3000
        },
        {
            "date": "2026-11-07",
            "description": "UNKNOWN TRANSACTION",
            "debit": 100,
            "credit": 0
        }
    ]

    report = analyze_transactions(sample_transactions)
    print_report(report)
