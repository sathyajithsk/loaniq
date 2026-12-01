
import fitz
from pathlib import Path

print("BALANCECHECK PDF TEST STARTED", flush=True)

pdf_path = input("1. Enter PDF path: ").strip().strip('"')

if not Path(pdf_path).is_file():
    print("ERROR: File not found.", flush=True)
    raise SystemExit

print("2. PDF file found.", flush=True)

password = input("3. Enter PDF password: ")

try:
    print("4. Opening PDF...", flush=True)

    doc = fitz.open(pdf_path)

    if doc.needs_pass:
        print("5. Password required.", flush=True)

        if not doc.authenticate(password):
            print("ERROR: Password rejected.", flush=True)
            raise SystemExit

    print("6. PDF opened successfully!", flush=True)
    print("Total pages:", len(doc), flush=True)

    for i, page in enumerate(doc[:2], start=1):
        print(f"\nPAGE {i}", flush=True)
        print(page.get_text()[:1500], flush=True)

    doc.close()

except Exception as error:
    print("PDF ERROR:", type(error).__name__, flush=True)
    print(str(error), flush=True)

print("\nTEST FINISHED", flush=True)
