
import fitz
import re
from pathlib import Path
import getpass


def extract_federal_transactions(pdf_path, password=None):

    pdf_path = Path(pdf_path)

    if not pdf_path.is_file():
        raise FileNotFoundError("PDF file not found.")

    transactions = []
    all_text = []

    doc = fitz.open(pdf_path)

    try:
        if doc.needs_pass:
            if not password:
                raise ValueError("PDF password is required.")

            if not doc.authenticate(password):
                raise ValueError("Incorrect PDF password.")

        for page_number, page in enumerate(doc, start=1):
            text = page.get_text("text")
            all_text.append(text)

            for line in text.splitlines():
                line = line.strip()

                # Collect transaction-like rows for inspection.
                if re.search(r"\d{2}[-/]\d{2}[-/]\d{4}", line):
                    transactions.append({
                        "page": page_number,
                        "raw_text": line
                    })

    finally:
        doc.close()

    return transactions, all_text


if __name__ == "__main__":

    print("BALANCECHECK - FEDERAL BANK TRANSACTION READER")

    pdf_path = input("Enter PDF path: ").strip().strip('"')
    password = input("Enter PDF password: ")

    try:
        rows, pages = extract_federal_transactions(
            pdf_path, password
        )

        print("\nPages extracted:", len(pages))
        print("Date-like rows found:", len(rows))

        for row in rows[:20]:
            print(row)

        print("\nExtraction test completed.")

    except Exception as error:
        print("\nERROR:", type(error).__name__)
        print(str(error))
