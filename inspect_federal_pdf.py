
import pdfplumber
from pathlib import Path
from getpass import getpass


def read_federal_statement(pdf_path, password):
    """Read a password-protected PDF without saving its password."""

    pdf_path = Path(pdf_path)

    if not pdf_path.is_file():
        raise FileNotFoundError("PDF file not found.")

    extracted_pages = []

    with pdfplumber.open(
        pdf_path,
        password=password
    ) as pdf:

        for page_number, page in enumerate(pdf.pages, start=1):
            text = page.extract_text(
                x_tolerance=2,
                y_tolerance=3
            ) or ""

            extracted_pages.append({
                "page": page_number,
                "text": text
            })

    return extracted_pages


if __name__ == "__main__":

    print("BALANCECHECK - PASSWORD PDF READER")
    print("----------------------------------")

    pdf_path = input("Enter PDF file path: ").strip().strip('"')
    password = getpass("Enter PDF password: ")

    try:
        pages = read_federal_statement(pdf_path, password)

        print("\nPDF opened successfully.")
        print("Total pages:", len(pages))

        for page in pages[:2]:
            print(f"\n--- PAGE {page['page']} ---")
            print(page["text"][:2500])

    except Exception as error:
        print("\nUnable to read PDF.")
        print("Error type:", type(error).__name__)
        print("Details:", str(error))
