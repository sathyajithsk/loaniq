
import pdfplumber
import pandas as pd
import re

def extract_pdf_text(pdf_path, password=None):
    """Extract text from each page of a bank statement."""
    all_pages = []

    with pdfplumber.open(pdf_path, password=password) as pdf:
        for page_number, page in enumerate(pdf.pages, start=1):
            text = page.extract_text() or ""
            all_pages.append({
                "page": page_number,
                "text": text
            })

    return all_pages


def extract_tables(pdf_path, password=None):
    """Extract tables from all pages of a bank statement."""
    all_tables = []

    with pdfplumber.open(pdf_path, password=password) as pdf:
        for page_number, page in enumerate(pdf.pages, start=1):
            tables = page.extract_tables()

            for table in tables:
                if table:
                    for row in table:
                        all_tables.append({
                            "page": page_number,
                            "row": row
                        })

    return all_tables


if __name__ == "__main__":
    print("BalanceCheck PDF Transaction Extractor")
    print("This is a basic extraction test.")
    print("The next stage will identify date, debit, credit and balance.")
