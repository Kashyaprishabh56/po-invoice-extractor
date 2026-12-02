# Quick Start Guide

## Option 1: Web UI (Recommended)

### Double-click `run.bat` (Windows) or run:
```powershell
PowerShell -ExecutionPolicy Bypass -File run.ps1
```

Then open: **http://localhost:8000**

### Using the Web UI:
1. **Separate folders**: 
   - Click "Purchase Order Folder" → Select ZIP with PO PDFs
   - Click "Invoice Folder" → Select ZIP with Invoice PDFs
   - Click "Start Extraction"
   
2. **Mixed folder** (auto-detect):
   - Click "Mixed Folder" → Select ZIP with both PO & Invoice PDFs
   - Click "Start Extraction"

3. Watch real-time progress
4. Click "Download Excel" when complete

---

## Option 2: Command Line (CLI)

```bash
# Separate folders
python cli_extract.py --po-folder PO_Folder --invoice-folder Invoice_Folder --output result.xlsx

# Mixed folder (auto-detect PO vs Invoice)
python cli_extract.py --mixed-folder Mixed_Folder --output result.xlsx

# Single files
python cli_extract.py --po-file PO.pdf --invoice-file Invoice.pdf --output result.xlsx
```

---

## Option 3: API (Programmatic)

```bash
# Start server
python start_backend.py

# Upload (returns job_id)
curl -X POST http://localhost:8000/api/upload \
  -F "po_folder=@po.zip" \
  -F "invoice_folder=@inv.zip"

# Check status
curl http://localhost:8000/api/status/{job_id}

# Download result
curl -o result.xlsx http://localhost:8000/api/download/{job_id}
```

---

## File Structure

```
data extraction/
├── run.bat              # Windows batch launcher
├── run.ps1              # PowerShell launcher  
├── start_backend.py     # Start web server
├── cli_extract.py       # Command-line tool
├── README.md            # Full documentation
├── QUICKSTART.md        # This file
├── backend/
│   ├── main.py          # FastAPI app
│   ├── requirements.txt # Dependencies
│   └── start.py         # Alt startup
├── frontend/
│   └── index.html       # Tailwind CSS UI
├── test_extraction.py   # Test script
├── PurchaseOrder_GSSPO20643.pdf   # Sample PO
├── Invoice_GS_60600_A60600.pdf    # Sample Invoice
└── Header sample.xlsx   # Excel template
```

---

## Output Excel Columns (24 columns)

| # | Column | Source |
|---|--------|--------|
| 1 | Dealer Invoice No. | Invoice |
| 2 | Order Date | PO |
| 3 | Order No. | PO/Invoice |
| 4 | State (Billing) | PO Vendor |
| 5 | State (Shipping) | PO Customer / Invoice Deliver |
| 6 | City (Shipping) | PO Customer / Invoice Deliver |
| 7 | Customer Name | PO Deliver / Invoice Bill To |
| 8 | GST Number | PO Vendor / Invoice Customer |
| 9 | CONTACT NO. | PO Vendor / Invoice Customer |
| 10 | EMAIL ID | (Not in PDFs) |
| 11 | BILLING ADDRESS | PO Vendor / Invoice Bill To |
| 12 | DELIVERY ADDRESS | PO Customer / Invoice Deliver |
| 13 | PINCODE | PO/Invoice Shipping |
| 14 | CATEGORY | PO/Invoice Item |
| 15 | Qty | PO/Invoice |
| 16 | MRP | Invoice |
| 17 | PRODUCT | PO/Invoice |
| 18 | SKU | PO/Invoice |
| 19 | SALE PRICE | PO Rate |
| 20 | PO Price | PO Rate |
| 21 | PO Number | PO |
| 22 | PO Date | PO |
| 23 | Customer Invoice Number | Invoice |
| 24 | Customer Invoice Date | Invoice |

---

## Requirements

- Python 3.10+
- Auto-installs: fastapi, uvicorn, pdfplumber, pandas, openpyxl, python-multipart

---

## Test with Sample Files

```bash
# Test extraction logic
python test_extraction.py

# Test CLI with samples
python cli_extract.py --po-file PurchaseOrder_GSSPO20643.pdf --invoice-file Invoice_GS_60600_A60600.pdf --output test_output.xlsx
```

---

## Troubleshooting

| Issue | Solution |
|-------|----------|
| Python not found | Install from python.org, or use full path in scripts |
| Port 8000 busy | `taskkill /F /IM python.exe` then restart |
| PDF not parsed | Ensure PDF is text-based (not scanned images) |
| Module not found | Run `pip install -r backend/requirements.txt` |