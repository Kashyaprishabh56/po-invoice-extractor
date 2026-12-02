import pdfplumber
import sys

def safe_print(text):
    if text is None:
        print("None")
        return
    text = str(text).replace('\u20b9', 'Rs.')
    print(text)

# Extract PO PDF
print("=" * 80)
print("PURCHASE ORDER PDF")
print("=" * 80)
with pdfplumber.open("PurchaseOrder_GSSPO20643.pdf") as pdf:
    for i, page in enumerate(pdf.pages):
        text = page.extract_text()
        print(f"\n--- Page {i+1} ---")
        if text:
            safe_print(text)
        tables = page.extract_tables()
        if tables:
            for j, table in enumerate(tables):
                print(f"\n--- Table {j+1} ---")
                for row in table:
                    safe_row = [str(c).replace('\u20b9', 'Rs.') if c else '' for c in row]
                    print(safe_row)

# Extract Invoice PDF
print("\n" + "=" * 80)
print("INVOICE PDF")
print("=" * 80)
with pdfplumber.open("Invoice_GS_60600_A60600.pdf") as pdf:
    for i, page in enumerate(pdf.pages):
        text = page.extract_text()
        print(f"\n--- Page {i+1} ---")
        if text:
            safe_print(text)
        tables = page.extract_tables()
        if tables:
            for j, table in enumerate(tables):
                print(f"\n--- Table {j+1} ---")
                for row in table:
                    safe_row = [str(c).replace('\u20b9', 'Rs.') if c else '' for c in row]
                    print(safe_row)