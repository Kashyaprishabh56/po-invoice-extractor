#!/usr/bin/env python
"""
CLI version for batch extraction without web server.
Usage: python cli_extract.py --po-folder path/to/po --invoice-folder path/to/inv --output result.xlsx
"""
import argparse
import sys
from pathlib import Path

# Add backend to path
sys.path.insert(0, str(Path(__file__).parent / "backend"))

from main import (
    process_po_pdf, process_invoice_pdf, match_po_invoice,
    create_excel_row, EXCEL_HEADERS, detect_pdf_type
)
import pandas as pd


def extract_from_folders(po_folder: Path, invoice_folder: Path, mixed_folder: Path, output: Path):
    """Extract data from PDF folders"""
    po_files = []
    invoice_files = []
    
    # Collect PO files
    if po_folder and po_folder.exists():
        po_files = list(po_folder.glob("*.pdf"))
        print(f"Found {len(po_files)} PO PDF(s) in {po_folder}")
    
    # Collect Invoice files
    if invoice_folder and invoice_folder.exists():
        invoice_files = list(invoice_folder.glob("*.pdf"))
        print(f"Found {len(invoice_files)} Invoice PDF(s) in {invoice_folder}")
    
    # Collect from mixed folder
    if mixed_folder and mixed_folder.exists():
        all_pdfs = list(mixed_folder.glob("*.pdf"))
        print(f"Found {len(all_pdfs)} PDF(s) in mixed folder {mixed_folder}")
        for pdf_path in all_pdfs:
            pdf_type = detect_pdf_type(pdf_path)
            if pdf_type == "PO":
                po_files.append(pdf_path)
                print(f"  -> {pdf_path.name}: PO")
            elif pdf_type == "Invoice":
                invoice_files.append(pdf_path)
                print(f"  -> {pdf_path.name}: Invoice")
            else:
                print(f"  -> {pdf_path.name}: Unknown (skipped)")
    
    if not po_files and not invoice_files:
        print("No PDF files found!")
        return
    
    # Process POs
    print("\nProcessing POs...")
    po_data = []
    for po_file in po_files:
        print(f"  {po_file.name}...", end=" ")
        result = process_po_pdf(po_file)
        if result:
            po_data.append(result)
            print(f"[OK] (Order: {result.get('order_no', 'N/A')})")
        else:
            print("[FAILED]")
    
    # Process Invoices
    print("\nProcessing Invoices...")
    invoice_data = []
    for inv_file in invoice_files:
        print(f"  {inv_file.name}...", end=" ")
        result = process_invoice_pdf(inv_file)
        if result:
            invoice_data.append(result)
            print(f"[OK] (Order: {result.get('order_no', 'N/A')})")
        else:
            print("[FAILED]")
    
    # Match
    print("\nMatching POs with Invoices...")
    matched = match_po_invoice(po_data, invoice_data)
    print(f"Matched pairs: {len(matched)}")
    
    # Create Excel rows - one per line item
    rows = []
    for match in matched:
        row = create_excel_row(
            match["po"], 
            match["invoice"], 
            match["po_item"], 
            match["inv_item"]
        )
        rows.append(row)
    
    # Unmatched
    matched_po_orders = {m["po"]["order_no"] for m in matched}
    matched_inv_orders = {m["invoice"]["order_no"] for m in matched}
    
    for po in po_data:
        if po.get("order_no") not in matched_po_orders:
            for po_item in po.get("line_items", []):
                rows.append(create_excel_row(po, {}, po_item, {}))
            if not po.get("line_items"):
                rows.append(create_excel_row(po, {}, {}, {}))
    
    for inv in invoice_data:
        if inv.get("order_no") not in matched_inv_orders:
            for inv_item in inv.get("line_items", []):
                rows.append(create_excel_row({}, inv, {}, inv_item))
            if not inv.get("line_items"):
                rows.append(create_excel_row({}, inv, {}, {}))
    
    # Save
    df = pd.DataFrame(rows, columns=EXCEL_HEADERS)
    df.to_excel(output, index=False)
    print(f"\n[OK] Saved {len(rows)} rows to {output}")
    print(f"  - Matched pairs: {len(matched)}")
    print(f"  - Unmatched POs: {len(po_data) - len(matched)}")
    print(f"  - Unmatched Invoices: {len(invoice_data) - len(matched)}")


def main():
    parser = argparse.ArgumentParser(
        description="Extract data from PO and Invoice PDFs to Excel",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  # Separate folders
  python cli_extract.py --po-folder PO_Folder --invoice-folder Invoice_Folder --output result.xlsx
  
  # Mixed folder (auto-detect)
  python cli_extract.py --mixed-folder Mixed_Folder --output result.xlsx
  
  # Single files
  python cli_extract.py --po-file PO.pdf --invoice-file Invoice.pdf --output result.xlsx
        """
    )
    
    parser.add_argument("--po-folder", type=Path, help="Folder containing PO PDFs")
    parser.add_argument("--invoice-folder", type=Path, help="Folder containing Invoice PDFs")
    parser.add_argument("--mixed-folder", type=Path, help="Folder with mixed PO/Invoice PDFs (auto-detect)")
    parser.add_argument("--po-file", type=Path, help="Single PO PDF file")
    parser.add_argument("--invoice-file", type=Path, help="Single Invoice PDF file")
    parser.add_argument("--output", type=Path, default=Path("extracted_data.xlsx"), help="Output Excel file")
    
    args = parser.parse_args()
    
    # Handle single files
    if args.po_file and args.invoice_file:
        po_data = process_po_pdf(args.po_file)
        inv_data = process_invoice_pdf(args.invoice_file)
        if po_data and inv_data:
            matched = match_po_invoice([po_data], [inv_data])
            if matched:
                rows = []
                for match in matched:
                    row = create_excel_row(
                        match["po"], 
                        match["invoice"], 
                        match["po_item"], 
                        match["inv_item"]
                    )
                    rows.append(row)
                df = pd.DataFrame(rows, columns=EXCEL_HEADERS)
                df.to_excel(args.output, index=False)
                print(f"[OK] Saved {len(rows)} rows to {args.output}")
            else:
                print("Could not match PO and Invoice (different Order Numbers)")
        return
    
    # Validate folders
    if not args.po_folder and not args.invoice_folder and not args.mixed_folder:
        parser.error("At least one folder or file pair must be specified")
    
    extract_from_folders(args.po_folder, args.invoice_folder, args.mixed_folder, args.output)


if __name__ == "__main__":
    main()