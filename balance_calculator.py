
from datetime import date, timedelta
from decimal import Decimal


def calculate_average_balance(
    opening_balance,
    start_date,
    end_date,
    transactions
):
    """
    Calculate average daily closing balance.

    opening_balance:
        Balance immediately before start_date.

    transactions:
        List of dictionaries containing:
        date, debit, credit
    """

    opening = Decimal(str(opening_balance))

    if start_date > end_date:
        raise ValueError("Start date cannot be after end date.")

    # Prepare daily transaction totals
    daily_changes = {}

    for transaction in transactions:

        transaction_date = transaction["date"]

        if isinstance(transaction_date, str):
            transaction_date = date.fromisoformat(
                transaction_date
            )

        if not start_date <= transaction_date <= end_date:
            continue

        debit = Decimal(
            str(transaction.get("debit", 0))
        )

        credit = Decimal(
            str(transaction.get("credit", 0))
        )

        if debit < 0 or credit < 0:
            raise ValueError("Amounts cannot be negative.")

        if debit and credit:
            raise ValueError(
                "A transaction cannot have both debit "
                "and credit amounts in this prototype."
            )

        change = credit - debit

        daily_changes[transaction_date] = (
            daily_changes.get(
                transaction_date,
                Decimal("0")
            ) + change
        )

    # Reconstruct daily closing balances
    daily_balances = {}
    current_balance = opening
    current_date = start_date

    while current_date <= end_date:

        current_balance += daily_changes.get(
            current_date,
            Decimal("0")
        )

        if current_balance < 0:
            raise ValueError(
                "Negative balance detected. "
                "Check the opening balance and transactions."
            )

        daily_balances[current_date] = current_balance

        current_date += timedelta(days=1)

    total = sum(
        daily_balances.values(),
        Decimal("0")
    )

    number_of_days = len(daily_balances)

    average = total / Decimal(number_of_days)

    return {
        "average_balance": average.quantize(
            Decimal("0.01")
        ),
        "number_of_days": number_of_days,
        "daily_balances": daily_balances
    }


# --------------------------------
# TEST WITH SYNTHETIC BANK DATA
# --------------------------------

if __name__ == "__main__":

    sample_transactions = [
        {
            "date": "2026-11-02",
            "debit": 0,
            "credit": 5000
        },
        {
            "date": "2026-11-04",
            "debit": 7000,
            "credit": 0
        },
        {
            "date": "2026-11-05",
            "debit": 0,
            "credit": 14000
        }
    ]

    result = calculate_average_balance(
        opening_balance=10000,
        start_date=date(2026, 11, 1),
        end_date=date(2026, 11, 5),
        transactions=sample_transactions
    )

    print("\nBALANCECHECK - TEST REPORT")
    print("-------------------------")

    for day, balance in result["daily_balances"].items():
        print(day, ":", f"Rs. {balance:,.2f}")

    print("-------------------------")
    print(
        "Average daily balance:",
        f"Rs. {result['average_balance']:,.2f}"
    )

    print("Days analysed:", result["number_of_days"])
