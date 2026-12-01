
import re
from decimal import Decimal, InvalidOperation
from datetime import datetime
import pandas as pd


DATE_PATTERN = re.compile(
    r"^(\d{2}[-/]\d{2}[-/]\d{4})\s+(.*)$"
)

AMOUNT_PATTERN = re.compile(
    r"(?<!\S)-?[\d,]+\.\d{2}(?!\S)"
)


def parse_amount(value):
    try:
        return Decimal(value.replace(",", "").strip())
    except (InvalidOperation, AttributeError):
        return None


def parse_transactions(raw_rows):

    parsed = []

    for item in raw_rows:

        line = item["raw_text"].strip()
        match = DATE_PATTERN.match(line)

        if not match:
            continue

        date_text = match.group(1)
        remaining = match.group(2)

        amounts = AMOUNT_PATTERN.findall(remaining)

        if len(amounts) < 3:
            continue

        try:
            transaction_date = datetime.strptime(
                date_text.replace("/", "-"),
                "%d-%m-%Y"
            ).date()
        except ValueError:
            continue

        debit = parse_amount(amounts[-3])
        credit = parse_amount(amounts[-2])
        balance = parse_amount(amounts[-1])

        if None in (debit, credit, balance):
            continue

        description = remaining

        for amount in amounts[-3:]:
            description = description.replace(amount, "", 1)

        parsed.append({
            "date": transaction_date,
            "description": description.strip(),
            "debit": debit,
            "credit": credit,
            "balance": balance,
            "page": item["page"]
        })

    return parsed


if __name__ == "__main__":

    sample_rows = [
        {
            "page": 1,
            "raw_text": "01-11-2026 SALARY CREDIT 0.00 5000.00 15000.00"
        },
        {
            "page": 1,
            "raw_text": "02-11-2026 UPI PAYMENT 2000.00 0.00 13000.00"
        },
        {
            "page": 1,
            "raw_text": "03-11-2026 CASH DEPOSIT 0.00 3000.00 16000.00"
        }
    ]

    records = parse_transactions(sample_rows)

    df = pd.DataFrame(records)

    print("\nBALANCECHECK - SAMPLE TRANSACTION TABLE")
    print(df.to_string(index=False))

    print("\nTransactions parsed:", len(df))
