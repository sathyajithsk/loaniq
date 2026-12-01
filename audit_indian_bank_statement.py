
from pathlib import Path
from decimal import Decimal
from datetime import date

from indian_bank_parser import parse_indian_bank_text


file_path = Path("Pasted text.txt")

if not file_path.exists():
    print("ERROR: Pasted text.txt not found.")
    raise SystemExit

text = file_path.read_text(encoding="utf-8")
result = parse_indian_bank_text(text)

transactions = result["transactions"]

if not transactions:
    print("ERROR: No transactions found.")
    raise SystemExit


total_debit = Decimal("0.00")
total_credit = Decimal("0.00")
mismatches = []
date_errors = []

previous_balance = None
previous_date = None

for index, transaction in enumerate(transactions, start=1):

    debit = Decimal(transaction["debit"])
    credit = Decimal(transaction["credit"])
    balance = Decimal(transaction["balance"])
    transaction_date = date.fromisoformat(transaction["date"])

    total_debit += debit
    total_credit += credit

    if previous_date and transaction_date < previous_date:
        date_errors.append(index)

    if previous_balance is not None:
        expected_balance = previous_balance - debit + credit

        if abs(expected_balance - balance) > Decimal("0.01"):
            mismatches.append({
                "row": index,
                "difference": balance - expected_balance
            })

    previous_balance = balance
    previous_date = transaction_date


first_balance = Decimal(transactions[0]["balance"])
last_balance = Decimal(transactions[-1]["balance"])

implied_opening_balance = (
    first_balance
    - Decimal(transactions[0]["credit"])
    + Decimal(transactions[0]["debit"])
)

calculated_closing_balance = (
    implied_opening_balance
    - total_debit
    + total_credit
)

print("\nBALANCECHECK FINANCIAL AUDIT")
print("----------------------------")
print("Transactions:", len(transactions))
print("Rejected by parser:", result["rejected_count"])

print("\nFINANCIAL TOTALS")
print("Total debit:", total_debit)
print("Total credit:", total_credit)

print("\nBALANCE CHECK")
print("Implied opening balance:", implied_opening_balance)
print("Last transaction balance:", last_balance)
print("Calculated closing balance:", calculated_closing_balance)

print("\nDATA QUALITY")
print("Running balance mismatches:", len(mismatches))
print("Chronological date errors:", len(date_errors))

if mismatches:
    print("\nFirst 10 balance mismatches:")
    for item in mismatches[:10]:
        print(item)

if date_errors:
    print("\nFirst 10 date errors:")
    print(date_errors[:10])

print("\nAUDIT COMPLETED")
