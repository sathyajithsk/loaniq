
from transaction_normalizer import normalize_statement
from statement_validator import validate_statement
from transaction_analysis import analyze_transactions, print_report
from balance_metrics import calculate_balance_metrics, print_balance_metrics


def run_balancecheck(
    opening_balance,
    raw_transactions,
    period_start,
    period_end,
    expected_closing_balance=None
):
    print("\n======================================")
    print("       BALANCECHECK ENGINE")
    print("======================================")

    # STEP 1: NORMALISATION
    print("\nSTEP 1: NORMALISING TRANSACTIONS")

    normalisation = normalize_statement(raw_transactions)

    print("Input rows:", len(raw_transactions))
    print("Accepted rows:", normalisation["accepted_count"])
    print("Rejected rows:", normalisation["rejected_count"])

    if normalisation["rejected_count"] > 0:
        print("\nSTOP: Rejected transactions require review.")
        for item in normalisation["rejected"]:
            print("Row", item["row_number"], ":", item["reason"])

        return {"success": False, "stage": "normalisation"}

    transactions = normalisation["accepted"]

    # STEP 2: VALIDATION
    print("\nSTEP 2: VALIDATING STATEMENT")

    validation = validate_statement(
        opening_balance=opening_balance,
        transactions=transactions,
        expected_closing_balance=expected_closing_balance
    )

    print("Validation status:", "PASS" if validation["valid"] else "FAILED")
    print("Opening balance:", validation["opening_balance"])
    print("Closing balance:", validation["closing_balance"])

    for issue in validation["issues"]:
        print("ISSUE:", issue)

    for warning in validation["warnings"]:
        print("WARNING:", warning)

    if not validation["valid"]:
        print("\nSTOP: Validation failed. No financial report generated.")
        return {
            "success": False,
            "stage": "validation",
            "validation": validation
        }

    # STEP 3: TRANSACTION ANALYSIS
    print("\nSTEP 3: TRANSACTION ANALYSIS")

    analysis = analyze_transactions(transactions)
    print_report(analysis)

    # STEP 4: ABB AND MAB
    print("\nSTEP 4: ABB AND MAB CALCULATION")

    metrics = calculate_balance_metrics(
        opening_balance=opening_balance,
        transactions=transactions,
        period_start=period_start,
        period_end=period_end
    )

    print_balance_metrics(metrics)

    print("\n======================================")
    print("       BALANCECHECK COMPLETED")
    print("======================================")

    return {
        "success": True,
        "stage": "completed",
        "normalisation": normalisation,
        "validation": validation,
        "analysis": analysis,
        "metrics": metrics
    }


if __name__ == "__main__":

    sample_transactions = [
        {
            "date": "02-11-2026",
            "narration": "SALARY CREDIT",
            "debit": "",
            "credit": "5000",
            "balance": "15000"
        },
        {
            "txn_date": "03/11/2026",
            "particulars": "UPI PAYMENT",
            "withdrawal": "1000",
            "deposit": "",
            "closing_balance": "14000"
        },
        {
            "transaction_date": "04-Nov-2026",
            "details": "ATM WITHDRAWAL",
            "amount": "2000",
            "type": "DR",
            "balance": "12000"
        },
        {
            "transaction_date": "05-Nov-2026",
            "details": "NEFT CREDIT",
            "amount": "14000",
            "type": "CR",
            "balance": "26000"
        }
    ]

    result = run_balancecheck(
        opening_balance="10000",
        raw_transactions=sample_transactions,
        period_start="2026-11-02",
        period_end="2026-11-05",
        expected_closing_balance="26000"
    )

    if result["success"]:
        print("\nFINAL RESULT: SUCCESS")
        print("ABB:", result["metrics"]["abb"])
    else:
        print("\nFINAL RESULT: REVIEW REQUIRED")
