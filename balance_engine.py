
from datetime import date, timedelta
from decimal import Decimal
from collections import defaultdict

# ---------------------------------
# SAMPLE DATA - NOT REAL BANK DATA
# ---------------------------------

OPENING_BALANCE = Decimal("10000.00")

START_DATE = date(2026, 11, 1)
END_DATE = date(2026, 11, 5)

TRANSACTIONS = [
    {"date": "2026-11-02", "description": "SALARY CREDIT",
     "debit": "0", "credit": "5000"},

    {"date": "2026-11-02", "description": "UPI PAYMENT",
     "debit": "1000", "credit": "0"},

    {"date": "2026-11-03", "description": "ATM WITHDRAWAL",
     "debit": "2000", "credit": "0"},

    {"date": "2026-11-04", "description": "NEFT CREDIT",
     "debit": "0", "credit": "14000"},
]


def classify_transaction(description):
    text = description.upper()

    keywords = {
        "UPI": ["UPI"],
        "NEFT": ["NEFT"],
        "IMPS": ["IMPS"],
        "RTGS": ["RTGS"],
        "ATM": ["ATM", "CASH WITHDRAWAL"],
        "SALARY": ["SALARY"],
        "EMI": ["EMI", "LOAN REPAYMENT"],
        "CHARGES": ["CHARGE", "FEE"],
        "INTEREST": ["INTEREST"],
        "CASH": ["CASH DEPOSIT"],
        "POS": ["POS", "CARD PAYMENT"],
    }

    for category, terms in keywords.items():
        if any(term in text for term in terms):
            return category

    return "OTHER"


def analyse_statement(opening_balance, start_date,
                     end_date, transactions):

    opening_balance = Decimal(str(opening_balance))

    if end_date < start_date:
        raise ValueError("End date must be on or after start date.")

    daily_totals = defaultdict(
        lambda: {"debit": Decimal("0"),
                 "credit": Decimal("0")}
    )

    categories = defaultdict(
        lambda: {
            "count": 0,
            "debit": Decimal("0"),
            "credit": Decimal("0")
        }
    )

    total_debit = Decimal("0")
    total_credit = Decimal("0")
    debit_count = 0
    credit_count = 0

    for tx in transactions:

        tx_date = date.fromisoformat(tx["date"])

        if not start_date <= tx_date <= end_date:
            continue

        debit = Decimal(str(tx["debit"]))
        credit = Decimal(str(tx["credit"]))

        if debit < 0 or credit < 0:
            raise ValueError("Amounts cannot be negative.")

        if debit > 0 and credit > 0:
            raise ValueError(
                "A transaction cannot have both debit and credit."
            )

        daily_totals[tx_date]["debit"] += debit
        daily_totals[tx_date]["credit"] += credit

        total_debit += debit
        total_credit += credit

        if debit > 0:
            debit_count += 1

        if credit > 0:
            credit_count += 1

        category = classify_transaction(tx["description"])
        categories[category]["count"] += 1
        categories[category]["debit"] += debit
        categories[category]["credit"] += credit

    # Calculate daily closing balances.
    daily_balances = []
    balance = opening_balance
    current_date = start_date

    while current_date <= end_date:

        totals = daily_totals[current_date]

        balance += totals["credit"] - totals["debit"]

        daily_balances.append({
            "date": current_date,
            "debit": totals["debit"],
            "credit": totals["credit"],
            "closing_balance": balance
        })

        current_date += timedelta(days=1)

    # Average daily closing balance for the period.
    abb = (
        sum(
            (row["closing_balance"] for row in daily_balances),
            Decimal("0")
        ) / Decimal(len(daily_balances))
    )

    # Monthly averages for the selected period.
    monthly = defaultdict(list)

    for row in daily_balances:
        key = row["date"].strftime("%Y-%m")
        monthly[key].append(row["closing_balance"])

    mab = {}

    for month, balances in monthly.items():
        mab[month] = (
            sum(balances, Decimal("0")) /
            Decimal(len(balances))
        )

    return {
        "opening_balance": opening_balance,
        "closing_balance": balance,
        "abb": abb,
        "mab": mab,
        "total_debit": total_debit,
        "total_credit": total_credit,
        "debit_count": debit_count,
        "credit_count": credit_count,
        "categories": dict(categories),
        "daily_balances": daily_balances
    }


if __name__ == "__main__":

    report = analyse_statement(
        OPENING_BALANCE,
        START_DATE,
        END_DATE,
        TRANSACTIONS
    )

    print("\n===== BALANCECHECK REPORT =====")

    print("Opening balance:", report["opening_balance"])
    print("Closing balance:", report["closing_balance"])
    print("ABB:", report["abb"])

    print("\nMonthly average balance:")
    for month, amount in report["mab"].items():
        print(month, amount)

    print("\nDEBIT ANALYSIS")
    print("Count:", report["debit_count"])
    print("Total:", report["total_debit"])

    print("\nCREDIT ANALYSIS")
    print("Count:", report["credit_count"])
    print("Total:", report["total_credit"])

    print("\nTRANSACTION CATEGORIES")
    for category, values in report["categories"].items():
        print(category, values)

    print("\nDAILY BALANCES")
    for row in report["daily_balances"]:
        print(row)
