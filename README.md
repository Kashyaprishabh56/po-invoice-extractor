# PO & Invoice Data Extraction Tool

A complete solution for extracting data from Purchase Order (PO) and Invoice PDFs, matching them by Order Number, and exporting to Excel format.

## Features

- **Dual Upload Modes**: 
  - Separate folders for PO and Invoice PDFs
  - Single mixed folder (auto-detects PO vs Invoice)
- **Bulk Processing**: Upload ZIP folders containing multiple PDFs
- **Smart Matching**: Matches POs with Invoices using Order Number as primary key
- **Complete Data Extraction**: Extracts all 24 columns from the Excel template
- **Modern Web UI**: Built with Tailwind CSS, responsive design
- **FastAPI Backend**: High-performance async Python backend
- **Real-time Progress**: Live status updates during processing
- **Excel Output**: Downloadable .xlsx file with all extracted data

## Architecture

```
data extraction/
├── backend/
│   ├── main.py          # FastAPI application
│   ├── requirements.txt # Python dependencies
│   └── start.py         # Startup script
├── frontend/
│   └── index.html       # Tailwind CSS UI
├── test_extraction.py   # Standalone test script
└── README.md            # This file
```

## Extracted Columns

The tool extracts all 24 columns from your Excel template:

| Column | Source |
|--------|--------|
| Dealer Invoice No. | Invoice |
| Order Date | PO |
| Order No. | PO/Invoice (matched) |
| State (Billing) | PO Vendor State |
| State (Shipping) | PO Customer State / Invoice Deliver State |
| City (Shipping) | PO Customer City / Invoice Deliver City |
| Customer Name | PO Deliver To / Invoice Bill To |
| GST Number | PO Vendor GST / Invoice Customer GST |
| CONTACT NO. | PO Vendor Phone / Invoice Customer Phone |
| EMAIL ID | (Not typically in PDFs) |
| BILLING ADDRESS | PO Vendor Address / Invoice Bill To Address |
| DELIVERY ADDRESS | PO Customer Address / Invoice Deliver Address |
| PINCODE | PO/Invoice Shipping Pincode |
| CATEGORY | PO/Invoice Item Category |
| Qty | PO/Invoice Quantity |
| MRP | Invoice MRP |
| PRODUCT | PO/Invoice Product Description |
| SKU | PO/Invoice SKU/HSN Code |
| SALE PRICE | PO Rate |
| PO Price | PO Rate |
| PO Number | PO Purchase Order# |
| PO Date | PO Date |
| Customer Invoice Number | Invoice Invoice# |
| Customer Invoice Date | Invoice Date |

## Quick Start

### 1. Install Dependencies

```bash
# Windows
cd "E:\User\IT\data exctraction"
python -m pip install -r backend/requirements.txt
```

### 2. Start the Backend Server

```bash
# Option 1: Using the startup script
python start_backend.py

# Option 2: Direct uvicorn
cd backend
uvicorn main:app --host 0.0.0.0 --port 8000 --reload
```

### 3. Open the UI

Navigate to: **http://localhost:8000**

The frontend is served automatically by the FastAPI backend.

## Usage

### Option 1: Separate Folders (Recommended)

1. Create a ZIP file containing all PO PDFs
2. Create a ZIP file containing all Invoice PDFs
3. In the UI:
   - Click "Purchase Order Folder" drop zone → Select PO ZIP
   - Click "Invoice Folder" drop zone → Select Invoice ZIP
   - Click "Start Extraction"

### Option 2: Mixed Folder

1. Create a single ZIP file containing both PO and Invoice PDFs
2. In the UI:
   - Click "Mixed Folder (Optional)" drop zone → Select mixed ZIP
   - Click "Start Extraction"

The system auto-detects document types (PO vs Invoice).

## Processing Flow

```
Upload ZIP(s) → Extract PDFs → Parse Each PDF → 
Match by Order No. → Build Excel Rows → Download .xlsx
```

## API Endpoints

| Method | Endpoint | Description |
|--------|----------|-------------|
| POST | `/api/upload` | Upload ZIP folders (po_folder, invoice_folder, mixed_folder) |
| GET | `/api/status/{job_id}` | Check processing status |
| GET | `/api/download/{job_id}` | Download result Excel file |
| GET | `/api/health` | Health check |

## Testing

Run the standalone test to verify extraction logic:

```bash
python test_extraction.py
```

This processes the sample PDFs and creates `test_output.xlsx`.

## Requirements

- Python 3.10+
- Dependencies (auto-installed via requirements.txt):
  - fastapi, uvicorn
  - pdfplumber (PDF parsing)
  - pandas, openpyxl (Excel generation)
  - python-multipart (file uploads)

## Sample Data

The repository includes sample files:
- `PurchaseOrder_GSSPO20643.pdf` - Sample PO
- `Invoice_GS_60600_A60600.pdf` - Sample Invoice
- `Header sample.xlsx` - Excel template with headers

## Output Format

The generated Excel file contains:
- Header row with all 24 column names
- One row per matched PO-Invoice pair
- Additional rows for unmatched POs or Invoices
- Properly formatted data ready for business use

## Troubleshooting

**Python not found**: Ensure Python is installed and in PATH, or use full path:
```
C:\Users\It\AppData\Local\Programs\Python\Python312\python.exe
```

**Port 8000 in use**: Change port in `start_backend.py` or kill existing process:
```
taskkill /F /IM python.exe
```

**PDF parsing issues**: The tool uses pdfplumber which handles most PDF formats. For scanned/image-based PDFs, OCR would be needed (not included).

## License

Internal tool for data extraction workflow automation.# Force redeploy
