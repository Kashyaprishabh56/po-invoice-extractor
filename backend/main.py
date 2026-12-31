"""
PO & Invoice Data Extraction Tool - FastAPI Backend
Extracts data from PO and Invoice PDFs, matches by Order Number, outputs Excel
"""
import os
import re
import zipfile
import shutil
import gc
import logging
import traceback
from pathlib import Path
from typing import List, Dict, Optional, Any
from datetime import datetime
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass

from fastapi import FastAPI, File, UploadFile, Form, HTTPException, BackgroundTasks
from fastapi.responses import FileResponse, JSONResponse
from fastapi.middleware.cors import CORSMiddleware
from fastapi.staticfiles import StaticFiles
import pdfplumber
import pandas as pd
from pydantic import BaseModel

# Configure logging
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

# Constants for bulk processing
MAX_WORKERS = 4  # Limit concurrent PDF processing
CHUNK_SIZE = 50  # Process files in chunks
PDF_TIMEOUT = 60  # seconds per PDF

app = FastAPI(title="PO Invoice Extractor", version="1.0.0")

# Enable CORS for frontend
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# Configuration
UPLOAD_DIR = Path("uploads")
OUTPUT_DIR = Path("outputs")
UPLOAD_DIR.mkdir(exist_ok=True)
OUTPUT_DIR.mkdir(exist_ok=True)

# Excel column headers from the template
EXCEL_HEADERS = [
    "Dealer Invoice No.", "Order Date", "Order No.", "State (Billing)",
    "State (Shipping)", "City (Shipping)", "Customer Name", "GST Number",
    "CONTACT NO.", "EMAIL ID", "BILLING ADDRESS", "DELIVERY ADDRESS",
    "PINCODE", "CATEGORY", "Qty", "MRP", "PRODUCT", "SKU",
    "SALE PRICE", "PO Price", "Total PO Amount", "PO Number", "PO Date",
    "Customer Invoice Number", "Customer Invoice Date"
]

# In-memory job storage (use Redis in production)
jobs = {}


class ExtractionJob(BaseModel):
    job_id: str
    status: str  # pending, processing, completed, failed
    message: str
    result_file: Optional[str] = None
    total_files: int = 0
    processed_files: int = 0
    po_count: int = 0
    invoice_count: int = 0
    matched_count: int = 0
    failed_files: int = 0
    errors: List[str] = []


@dataclass
class ProcessingResult:
    """Result of processing a single PDF"""
    success: bool
    data: Optional[Dict] = None
    error: Optional[str] = None
    file_name: str = ""
    file_type: str = ""  # "PO" or "Invoice"


def clean_text(text: Optional[str]) -> str:
    """Clean extracted text"""
    if not text:
        return ""
    text = text.replace('\u20b9', '')  # Remove Rs. symbol
    text = text.replace('\xa0', ' ')
    text = re.sub(r'\s+', ' ', text)
    return text.strip()


def clean_price(value: str) -> str:
    """Clean price value - remove Rs., ₹, commas, spaces"""
    if not value:
        return ""
    # Remove Rs., ₹, commas, spaces
    cleaned = re.sub(r'[Rs\.₹,\s]', '', str(value))
    return cleaned


def extract_order_no(text: str) -> Optional[str]:
    """Extract Order Number from text"""
    patterns = [
        r'Order No\.\s*:\s*(\S+)',
        r'Order No\s*:\s*(\S+)',
        r'Order Number\s*:\s*(\S+)',
    ]
    for pattern in patterns:
        match = re.search(pattern, text, re.IGNORECASE)
        if match:
            return match.group(1).strip()
    return None


def extract_po_number(text: str) -> Optional[str]:
    """Extract PO Number from text"""
    patterns = [
        r'Purchase Order#\s*:\s*(\S+)',
        r'PO Number\s*:\s*(\S+)',
        r'PO#\s*:\s*(\S+)',
    ]
    for pattern in patterns:
        match = re.search(pattern, text, re.IGNORECASE)
        if match:
            return match.group(1).strip()
    return None


def extract_po_date(text: str) -> Optional[str]:
    """Extract PO Date from text"""
    patterns = [
        r'PO Date\s*:\s*(\d{2}/\d{2}/\d{4})',
        r'Date\s*:\s*(\d{2}/\d{2}/\d{4})',
    ]
    for pattern in patterns:
        match = re.search(pattern, text)
        if match:
            return match.group(1).strip()
    return None


def extract_invoice_number(text: str) -> Optional[str]:
    """Extract Invoice Number from text"""
    patterns = [
        r'Invoice#\s*:\s*(\S+)',
        r'Invoice Number\s*:\s*(\S+)',
        r'Invoice No\.\s*:\s*(\S+)',
    ]
    for pattern in patterns:
        match = re.search(pattern, text, re.IGNORECASE)
        if match:
            return match.group(1).strip()
    return None


def extract_invoice_date(text: str) -> Optional[str]:
    """Extract Invoice Date from text"""
    patterns = [
        r'Date\s*:\s*(\d{2}/\d{2}/\d{4})',
    ]
    for pattern in patterns:
        match = re.search(pattern, text)
        if match:
            return match.group(1).strip()
    return None


def extract_place_of_supply(text: str) -> Optional[str]:
    """Extract Place of Supply from text"""
    patterns = [
        r'Place Of Supply\s*:\s*([^\n]+?)(?:\s+(?:PO Date|Date|Order|Vendor|Bill|Deliver|#|$))',
        r'Place of Supply\s*:\s*([^\n]+?)(?:\s+(?:PO Date|Date|Order|Vendor|Bill|Deliver|#|$))',
    ]
    for pattern in patterns:
        match = re.search(pattern, text, re.IGNORECASE)
        if match:
            return match.group(1).strip()
    return None


def parse_address_from_table_cell(cell_text: str) -> Dict[str, str]:
    """Parse address from table cell (preserves newlines)"""
    result = {
        "name": "", "address": "", "city": "", "state": "", "pincode": "", "phone": "", "gst": ""
    }
    if not cell_text:
        return result
    
    lines = [line.strip() for line in cell_text.split('\n') if line.strip()]
    if not lines:
        return result
    
    result["name"] = lines[0]
    
    for line in lines[1:]:
        # Phone number (10 digits)
        phone_match = re.search(r'\b(\d{10})\b', line)
        if phone_match and not result["phone"]:
            result["phone"] = phone_match.group(1)
            continue
        
        # GST number
        gst_match = re.search(r'(\d{2}[A-Z]{5}\d{4}[A-Z]\d[A-Z\d])', line)
        if gst_match and not result["gst"]:
            result["gst"] = gst_match.group(1)
            continue
        
        # State and pincode pattern: StateName (XX) - XXXXXX
        state_match = re.search(r'([A-Za-z\s]+)\s*\((\d+)\)\s*-\s*(\d{6})', line)
        if state_match:
            result["state"] = state_match.group(1).strip()
            result["pincode"] = state_match.group(3).strip()
            continue
        
        # City detection:
        # 1. ALL CAPS short word (existing)
        # 2. Known city names (proper case) that appear before state line
        # 3. Line that looks like a city (proper case, no digits, no special chars, reasonable length)
        is_city = False
        if line.isupper() and 2 < len(line) < 20 and not result["city"]:
            is_city = True
        elif not result["city"] and not result["state"]:
            # Check if line looks like a city name (proper case, alphabetic, reasonable length)
            # Common Indian city indicators
            if (len(line) > 3 and len(line) < 25 and 
                line[0].isupper() and line[1:].islower() and 
                line.replace(' ', '').isalpha()):
                is_city = True
        
        if is_city:
            result["city"] = line.title()
            continue
        
        # Address
        if not result["address"]:
            result["address"] = line
        else:
            result["address"] += ", " + line
    
    return result


def extract_addresses_from_tables(tables: List, doc_type: str) -> Dict:
    """Extract vendor/delivery or bill/deliver addresses from tables"""
    result = {}
    
    for table in tables:
        if not table or len(table) < 2:
            continue
        
        for row_idx, row in enumerate(table):
            if not row:
                continue
            row_str = ' '.join([str(c) for c in row if c])
            
            if doc_type == "PO":
                if 'Vendor Address' in row_str and 'Deliver To' in row_str:
                    if row_idx + 1 < len(table):
                        data_row = table[row_idx + 1]
                        if len(data_row) >= 3:
                            vendor_cell = data_row[0] if data_row[0] else ""
                            deliver_cell = data_row[2] if data_row[2] else ""
                            result["vendor"] = parse_address_from_table_cell(vendor_cell)
                            result["deliver"] = parse_address_from_table_cell(deliver_cell)
                            return result
            elif doc_type == "Invoice":
                if 'Bill to' in row_str and 'Deliver To' in row_str:
                    if row_idx + 1 < len(table):
                        data_row = table[row_idx + 1]
                        if len(data_row) >= 4:
                            bill_cell = data_row[0] if data_row[0] else ""
                            deliver_cell = data_row[3] if data_row[3] else ""
                            result["bill"] = parse_address_from_table_cell(bill_cell)
                            result["deliver"] = parse_address_from_table_cell(deliver_cell)
                            return result
    return result


def extract_item_details(text: str, tables: List) -> List[Dict[str, Any]]:
    """Extract ALL line items from tables - returns list of items"""
    items = []
    
    # Extract from tables - look for item rows
    for table in tables:
        if not table or len(table) < 2:
            continue
        
        # Find header row with item columns
        header_row_idx = -1
        header_map = {}  # column name -> index
        
        for row_idx, row in enumerate(table):
            if not row:
                continue
            row_str = ' '.join([str(c) for c in row if c]).lower()
            if 'item' in row_str and ('description' in row_str or 'qty' in row_str or 'rate' in row_str):
                header_row_idx = row_idx
                # Map column names to indices
                for col_idx, cell in enumerate(row):
                    if cell:
                        cell_lower = str(cell).lower()
                        if 'item' in cell_lower or 'description' in cell_lower:
                            header_map['item'] = col_idx
                        elif 'qty' in cell_lower:
                            header_map['qty'] = col_idx
                        elif 'rate' in cell_lower or 'price' in cell_lower:
                            header_map['rate'] = col_idx
                        elif 'mrp' in cell_lower:
                            header_map['mrp'] = col_idx
                        elif 'igst' in cell_lower or 'tax' in cell_lower:
                            header_map['igst'] = col_idx
                        elif 'amount' in cell_lower or 'total' in cell_lower:
                            header_map['amount'] = col_idx
                        elif 'hsn' in cell_lower:
                            header_map['hsn'] = col_idx
                break
        
        # Process ALL data rows after header (multiple line items)
        if header_row_idx >= 0:
            for data_row in table[header_row_idx + 1:]:
                if not data_row:
                    continue
                
                # Skip total/summary rows
                row_str = ' '.join([str(c) for c in data_row if c]).lower()
                if any(kw in row_str for kw in ['total', 'sub total', 'grand total', 'in words', 'authorised', 'signature', 'terms', 'condition']):
                    continue
                
                item = {
                    "category": "", "product": "", "sku": "", "qty": "", "mrp": "",
                    "rate": "", "igst": "", "amount": "", "hsn": ""
                }
                
                # Item description
                if 'item' in header_map and header_map['item'] < len(data_row):
                    cell = data_row[header_map['item']]
                    if cell:
                        cell_text = str(cell)
                        
                        # Get full description (all lines joined)
                        full_desc = clean_text(cell_text)
                        
                        # Extract product name - everything BEFORE the SKU (4-digit number > 1000)
                        # or HSN code
                        product = full_desc
                        
                        # Find SKU position (4-digit number > 1000)
                        sku_match = re.search(r'\b(\d{4})\b', full_desc)
                        if sku_match and int(sku_match.group(1)) > 1000:
                            sku_pos = full_desc.find(sku_match.group(1))
                            # Get text before SKU
                            before_sku = full_desc[:sku_pos].strip()
                            # Remove trailing separators
                            product = re.sub(r'[\s\|,;:-]+$', '', before_sku).strip()
                        
                        # Also check for HSN code
                        hsn_match = re.search(r'HSN\s*Code?:?\s*\d+', product, re.IGNORECASE)
                        if hsn_match:
                            product = product[:hsn_match.start()].strip()
                            product = re.sub(r'[\s\|,;:-]+$', '', product).strip()
                        
                        item["product"] = product
                        
                        # Extract SKU from full cell text
                        sku_match = re.search(r'\b(\d{4})\b', cell_text)
                        if sku_match and int(sku_match.group(1)) > 1000:
                            item["sku"] = sku_match.group(1)
                        # Extract category
                        if 'rim lock' in cell_text.lower():
                            item["category"] = "Rim locks"
                
                # Qty
                if 'qty' in header_map and header_map['qty'] < len(data_row):
                    cell = data_row[header_map['qty']]
                    if cell and re.match(r'^\d+$', str(cell).strip()):
                        item["qty"] = str(cell).strip()
                
                # Rate / Price
                if 'rate' in header_map and header_map['rate'] < len(data_row):
                    cell = data_row[header_map['rate']]
                    if cell and ('rs.' in str(cell).lower() or '₹' in str(cell)):
                        item["rate"] = clean_text(str(cell))
                
                # MRP
                if 'mrp' in header_map and header_map['mrp'] < len(data_row):
                    cell = data_row[header_map['mrp']]
                    if cell and re.match(r'^\d+\.?\d*$', str(cell).strip()):
                        item["mrp"] = str(cell).strip()
                
                # Amount
                if 'amount' in header_map and header_map['amount'] < len(data_row):
                    cell = data_row[header_map['amount']]
                    if cell and ('rs.' in str(cell).lower() or '₹' in str(cell)):
                        item["amount"] = clean_text(str(cell))
                
                # IGST
                if 'igst' in header_map and header_map['igst'] < len(data_row):
                    cell = data_row[header_map['igst']]
                    if cell:
                        item["igst"] = clean_text(str(cell))
                
                # HSN
                if 'hsn' in header_map and header_map['hsn'] < len(data_row):
                    cell = data_row[header_map['hsn']]
                    if cell:
                        hsn_match = re.search(r'HSN Code:?\s*(\d+)', str(cell))
                        if hsn_match:
                            item["hsn"] = hsn_match.group(1)
                
                # Only add if we have a product or qty
                if item["product"] or item["qty"]:
                    items.append(item)
    
    # Also check all rows for HSN (global)
    global_hsn = ""
    for table in tables:
        for row in table:
            if not row:
                continue
            row_str = ' '.join([str(c) for c in row if c])
            if 'hsn code' in row_str.lower():
                hsn_match = re.search(r'HSN Code:?\s*(\d+)', row_str)
                if hsn_match:
                    global_hsn = hsn_match.group(1)
                    break
    
    if global_hsn:
        for item in items:
            if not item["hsn"]:
                item["hsn"] = global_hsn
    
    # Fallback from text for category/MRP/SKU if not found in tables
    if items:
        # Category detection - first try from text, then from individual product names
        global_category = ""
        if not items[0]["category"]:
            cat_match = re.search(r'(Rim locks|Locks|Hardware|Cylindrical locks|Door handles)', text, re.IGNORECASE)
            if cat_match:
                global_category = cat_match.group(1)
        
        # Assign category to each item, inferring from product name if needed
        for item in items:
            if not item["category"]:
                if global_category:
                    item["category"] = global_category
                else:
                    # Infer from product name
                    product = item.get("product", "").lower()
                    if any(kw in product for kw in ['rim lock', 'pentabolt', 'centaur', 'tribolt', 'ultra xl']):
                        item["category"] = "Rim locks"
                    elif 'cylindrical lock' in product:
                        item["category"] = "Cylindrical locks"
                    elif 'door handle' in product or 'pull handle' in product:
                        item["category"] = "Door handles"
                    elif 'lock' in product:
                        item["category"] = "Locks"
                    else:
                        item["category"] = "Hardware"
        
        if not items[0]["mrp"]:
            mrp_match = re.search(r'MRP\s*[:\s]*(\d+\.?\d*)', text, re.IGNORECASE)
            if mrp_match:
                for item in items:
                    if not item["mrp"]:
                        item["mrp"] = mrp_match.group(1)
        
        if not items[0]["sku"]:
            sku_match = re.search(r'\b(\d{4})\b', text)
            if sku_match and int(sku_match.group(1)) > 1000:
                for item in items:
                    if not item["sku"]:
                        item["sku"] = sku_match.group(1)
        
        if not items[0]["product"]:
            item_match = re.search(r'Item & Description\s*[^\n]*\n([^\n]+)', text, re.IGNORECASE)
            if item_match:
                for item in items:
                    if not item["product"]:
                        item["product"] = clean_text(item_match.group(1))
    
    return items


def parse_amount(value: str) -> float:
    """Parse amount string like 'Rs.2348.31' or 'Rs.422.69 [18%]' to float"""
    if not value:
        return 0.0
    # Extract first number (handles 'Rs.422.69 [18%]' -> 422.69)
    match = re.search(r'([\d,]+\.?\d*)', value)
    if match:
        try:
            return float(match.group(1).replace(',', ''))
        except:
            return 0.0
    return 0.0


def process_po_pdf(pdf_path: Path) -> Optional[Dict]:
    """Process a Purchase Order PDF - extract all line items"""
    try:
        with pdfplumber.open(pdf_path) as pdf:
            full_text = ""
            all_tables = []
            for page in pdf.pages:
                text = page.extract_text()
                if text:
                    full_text += text + "\n"
                tables = page.extract_tables()
                if tables:
                    all_tables.extend(tables)
        
        full_text = clean_text(full_text)
        
        # Check if it's a PO
        if 'PURCHASE ORDER' not in full_text.upper() and 'Purchase Order' not in full_text:
            return None
        
        order_no = extract_order_no(full_text)
        po_number = extract_po_number(full_text)
        po_date = extract_po_date(full_text)
        place_of_supply = extract_place_of_supply(full_text)
        
        # Extract addresses from tables (not used for final output per requirements)
        addresses = extract_addresses_from_tables(all_tables, "PO")
        vendor_parsed = addresses.get("vendor", {})
        deliver_parsed = addresses.get("deliver", {})
        
        # Extract all line items
        line_items = extract_item_details(full_text, all_tables)
        
        # Extract total amount from PO (for PO Price column - Total = IGST + Amount)
        po_total_amount = 0.0
        for item in line_items:
            igst = parse_amount(item.get("igst", ""))
            amount = parse_amount(item.get("amount", ""))
            po_total_amount += igst + amount
        
        # Also try to extract from text - look for document total after IGST
        if po_total_amount == 0:
            # Pattern: "IGST X,XXX.XX Total X,XXX.XX" - document total comes after IGST
            total_match = re.search(r'IGST\s+(?:Rs\.?\s*)?([\d,]+\.?\d*)\s+Total\s+(?:Rs\.?\s*)?([\d,]+\.?\d*)', full_text, re.IGNORECASE)
            if total_match:
                # Second group is the document total after IGST
                po_total_amount = parse_amount(total_match.group(2))
        
        if po_total_amount == 0:
            # Fallback: Match "Total X,XXX.XX" after "IGST" and before "Please" or end
            total_match = re.search(r'IGST\s+(?:Rs\.?\s*)?[\d,]+\.?\d*\s+Total\s+(?:Rs\.?\s*)?([\d,]+\.?\d*)', full_text, re.IGNORECASE)
            if total_match:
                po_total_amount = parse_amount(total_match.group(1))
        
        if po_total_amount == 0:
            # Fallback: Match "Total X,XXX.XX" near "words" or "Rupees Only"
            total_match = re.search(r'(?:words|Rupees\s+Only).*?Total\s+(?:Rs\.?\s*)?([\d,]+\.?\d*)', full_text, re.IGNORECASE | re.DOTALL)
            if total_match:
                po_total_amount = parse_amount(total_match.group(1))
        
        if po_total_amount == 0:
            # Fallback: Last "Total" not preceded by "Sub" in the last 300 chars
            last_part = full_text[-300:] if len(full_text) > 300 else full_text
            total_matches = list(re.finditer(r'(?<!Sub\s)Total\s+(?:Rs\.?\s*)?([\d,]+\.?\d*)', last_part, re.IGNORECASE))
            if total_matches:
                po_total_amount = parse_amount(total_matches[-1].group(1))
        
        if po_total_amount == 0:
            # Last resort: any Total in the last 500 chars not Sub Total
            last_part = full_text[-500:] if len(full_text) > 500 else full_text
            total_matches = list(re.finditer(r'Total\s+(?:Rs\.?\s*)?([\d,]+\.?\d*)', last_part, re.IGNORECASE))
            if total_matches:
                # Filter out "Sub Total" matches
                for m in reversed(total_matches):
                    context = last_part[max(0, m.start()-10):m.start()]
                    if 'Sub' not in context:
                        po_total_amount = parse_amount(m.group(1))
                        break
        
        # Debug logging - will appear in Render logs
        import logging
        logger = logging.getLogger(__name__)
        logger.info(f"PO Total Amount extracted: {po_total_amount} for {pdf_path.name}")
        
        return {
            "type": "PO",
            "source_file": pdf_path.name,
            "order_no": order_no,
            "po_number": po_number,
            "po_date": po_date,
            "place_of_supply": place_of_supply,
            "vendor_name": vendor_parsed.get("name", ""),
            "vendor_address": vendor_parsed.get("address", ""),
            "vendor_city": vendor_parsed.get("city", ""),
            "vendor_state": vendor_parsed.get("state", ""),
            "vendor_pincode": vendor_parsed.get("pincode", ""),
            "vendor_phone": vendor_parsed.get("phone", ""),
            "vendor_gst": vendor_parsed.get("gst", ""),
            "customer_name": deliver_parsed.get("name", ""),
            "customer_address": deliver_parsed.get("address", ""),
            "customer_city": deliver_parsed.get("city", ""),
            "customer_state": deliver_parsed.get("state", ""),
            "customer_pincode": deliver_parsed.get("pincode", ""),
            "customer_phone": deliver_parsed.get("phone", ""),
            "line_items": line_items,
            "po_total_amount": po_total_amount,  # IGST + Amount for all items
        }
    except Exception as e:
        print(f"Error processing PO {pdf_path}: {e}")
        return None


def process_invoice_pdf(pdf_path: Path) -> Optional[Dict]:
    """Process an Invoice PDF - extract all line items"""
    try:
        with pdfplumber.open(pdf_path) as pdf:
            full_text = ""
            all_tables = []
            for page in pdf.pages:
                text = page.extract_text()
                if text:
                    full_text += text + "\n"
                tables = page.extract_tables()
                if tables:
                    all_tables.extend(tables)
        
        full_text = clean_text(full_text)
        
        # Check if it's an Invoice
        if 'TAX INVOICE' not in full_text.upper() and 'Invoice' not in full_text:
            return None
        
        order_no = extract_order_no(full_text)
        invoice_number = extract_invoice_number(full_text)
        invoice_date = extract_invoice_date(full_text)
        place_of_supply = extract_place_of_supply(full_text)
        
        # Extract addresses from tables
        addresses = extract_addresses_from_tables(all_tables, "Invoice")
        bill_parsed = addresses.get("bill", {})
        deliver_parsed = addresses.get("deliver", {})
        
        # Extract all line items
        line_items = extract_item_details(full_text, all_tables)
        
        # Extract total amount from Invoice (for Sale Price - IGST + Amount)
        inv_total_amount = 0.0
        for item in line_items:
            igst = parse_amount(item.get("igst", ""))
            amount = parse_amount(item.get("amount", ""))
            inv_total_amount += igst + amount
        
        # Also try to extract from text
        total_match = re.search(r'Total\s+Rs\.?\s*([\d,]+\.?\d*)', full_text, re.IGNORECASE)
        if total_match and inv_total_amount == 0:
            inv_total_amount = parse_amount(total_match.group(1))
        
        return {
            "type": "Invoice",
            "source_file": pdf_path.name,
            "order_no": order_no,
            "invoice_number": invoice_number,
            "invoice_date": invoice_date,
            "place_of_supply": place_of_supply,
            "bill_name": bill_parsed.get("name", ""),
            "bill_address": bill_parsed.get("address", ""),
            "bill_city": bill_parsed.get("city", ""),
            "bill_state": bill_parsed.get("state", ""),
            "bill_pincode": bill_parsed.get("pincode", ""),
            "bill_phone": bill_parsed.get("phone", ""),
            "bill_gst": bill_parsed.get("gst", ""),
            "deliver_name": deliver_parsed.get("name", ""),
            "deliver_address": deliver_parsed.get("address", ""),
            "deliver_city": deliver_parsed.get("city", ""),
            "deliver_state": deliver_parsed.get("state", ""),
            "deliver_pincode": deliver_parsed.get("pincode", ""),
            "line_items": line_items,
            "inv_total_amount": inv_total_amount,  # IGST + Amount for all items
        }
    except Exception as e:
        print(f"Error processing Invoice {pdf_path}: {e}")
        return None


def detect_pdf_type(pdf_path: Path) -> str:
    """Detect if PDF is PO or Invoice"""
    try:
        with pdfplumber.open(pdf_path) as pdf:
            text = ""
            for page in pdf.pages[:1]:  # Check first page only
                t = page.extract_text()
                if t:
                    text += t
            text = text.upper()
            if 'PURCHASE ORDER' in text:
                return "PO"
            elif 'TAX INVOICE' in text or ('INVOICE' in text and 'PURCHASE ORDER' not in text):
                return "Invoice"
    except:
        pass
    return "Unknown"


def match_po_invoice(po_list: List[Dict], invoice_list: List[Dict]) -> List[Dict]:
    """Match POs and Invoices by Order Number, and match line items"""
    # Create lookup for invoices by order_no
    invoice_by_order = {}
    for inv in invoice_list:
        if inv.get("order_no"):
            invoice_by_order[inv["order_no"]] = inv
    
    matched_pairs = []
    for po in po_list:
        order_no = po.get("order_no")
        if order_no and order_no in invoice_by_order:
            inv = invoice_by_order[order_no]
            
            po_items = po.get("line_items", [])
            inv_items = inv.get("line_items", [])
            
            # Match line items by position (1-to-1) or by product/SKU
            max_items = max(len(po_items), len(inv_items))
            for i in range(max_items):
                po_item = po_items[i] if i < len(po_items) else {}
                inv_item = inv_items[i] if i < len(inv_items) else {}
                
                matched_pairs.append({
                    "po": po,
                    "invoice": inv,
                    "po_item": po_item,
                    "inv_item": inv_item,
                    "item_index": i
                })
    
    return matched_pairs


def create_excel_row(po: Dict, inv: Dict, po_item: Dict, inv_item: Dict) -> Dict:
    """Create a single Excel row from matched PO/Invoice and their line items"""
    
    # Use Invoice for Bill To and Deliver To addresses
    bill_name = inv.get("bill_name", "")
    bill_address = inv.get("bill_address", "")
    bill_city = inv.get("bill_city", "")
    bill_state = inv.get("bill_state", "")
    bill_pincode = inv.get("bill_pincode", "")
    bill_phone = inv.get("bill_phone", "")
    
    deliver_name = inv.get("deliver_name", "")
    deliver_address = inv.get("deliver_address", "")
    deliver_city = inv.get("deliver_city", "")
    deliver_state = inv.get("deliver_state", "")
    deliver_pincode = inv.get("deliver_pincode", "")
    
    # PO details (only PO Number, PO Date, PO Price from PO)
    po_number = po.get("po_number", "")
    po_date = po.get("po_date", "")
    order_date = po.get("po_date", "")
    order_no = po.get("order_no", "")
    
    # Invoice details
    invoice_number = inv.get("invoice_number", "")
    invoice_date = inv.get("invoice_date", "")
    
    # Line item details - prefer Invoice for product details, PO for pricing
    product = inv_item.get("product", "") or po_item.get("product", "")
    sku = inv_item.get("sku", "") or po_item.get("sku", "")
    category = inv_item.get("category", "") or po_item.get("category", "")
    qty = inv_item.get("qty", "") or po_item.get("qty", "")
    mrp = inv_item.get("mrp", "")
    hsn = inv_item.get("hsn", "") or po_item.get("hsn", "")
    
    # PO Price = IGST + Amount from PO line item (no Rs. prefix)
    po_igst = parse_amount(po_item.get("igst", ""))
    po_amount = parse_amount(po_item.get("amount", ""))
    po_price = f"{po_igst + po_amount:.2f}" if (po_igst + po_amount) > 0 else ""
    
    # Sale Price = IGST + Amount from Invoice line item (no Rs. prefix)
    inv_igst = parse_amount(inv_item.get("igst", ""))
    inv_amount = parse_amount(inv_item.get("amount", ""))
    sale_price = f"{inv_igst + inv_amount:.2f}" if (inv_igst + inv_amount) > 0 else ""
    
    # If no line item data, fall back to document totals
    if not po_price and po.get("po_total_amount", 0) > 0:
        po_price = f"{po['po_total_amount']:.2f}"
    if not sale_price and inv.get("inv_total_amount", 0) > 0:
        sale_price = f"{inv['inv_total_amount']:.2f}"
    
    # GST Number = blank (per requirement)
    gst_number = ""
    
    # Contact from Invoice bill_to
    contact_no = bill_phone
    
    # Email - not typically in these PDFs
    email_id = ""
    
    # Billing Address = Bill To from Invoice
    billing_address = bill_address
    if bill_city:
        billing_address += f", {bill_city}" if billing_address else bill_city
    if bill_state:
        billing_address += f", {bill_state}" if billing_address else bill_state
    if bill_pincode:
        billing_address += f" - {bill_pincode}" if billing_address else bill_pincode
    
    # Delivery Address = Deliver To from Invoice
    delivery_address = deliver_address
    if deliver_city:
        delivery_address += f", {deliver_city}" if delivery_address else deliver_city
    if deliver_state:
        delivery_address += f", {deliver_state}" if delivery_address else deliver_state
    if deliver_pincode:
        delivery_address += f" - {deliver_pincode}" if delivery_address else deliver_pincode
    
    # Pincode = Deliver To pincode from Invoice
    pincode = deliver_pincode or bill_pincode
    
    # State (Billing) = Bill To state from Invoice
    state_billing = bill_state
    # State (Shipping) = Deliver To state from Invoice
    state_shipping = deliver_state
    # City (Shipping) = Deliver To city from Invoice
    city_shipping = deliver_city
    
    # Customer Name = Bill To name from Invoice
    customer_name = bill_name
    
    # Total PO Amount - use document-level total from PO extraction (same for all rows)
    po_total = po.get("po_total_amount", 0)
    # Debug logging
    import logging
    logger = logging.getLogger(__name__)
    logger.info(f"create_excel_row: po_total_amount from PO = {po_total} for order {order_no}")
    total_po_amount = f"{po_total:.2f}" if po_total > 0 else ""
    
    return {
        "Dealer Invoice No.": invoice_number,
        "Order Date": order_date,
        "Order No.": order_no,
        "State (Billing)": state_billing,
        "State (Shipping)": state_shipping,
        "City (Shipping)": city_shipping,
        "Customer Name": customer_name,
        "GST Number": gst_number,
        "CONTACT NO.": contact_no,
        "EMAIL ID": email_id,
        "BILLING ADDRESS": billing_address,
        "DELIVERY ADDRESS": delivery_address,
        "PINCODE": pincode,
        "CATEGORY": category,
        "Qty": qty,
        "MRP": mrp,
        "PRODUCT": product,
        "SKU": sku,
        "SALE PRICE": sale_price,
        "PO Price": po_price,
        "Total PO Amount": total_po_amount,
        "PO Number": po_number,
        "PO Date": po_date,
        "Customer Invoice Number": invoice_number,
        "Customer Invoice Date": invoice_date,
    }


def process_pdf_with_error_handling(pdf_path: Path, file_type: str) -> ProcessingResult:
    """Process a single PDF with error handling and timeout"""
    try:
        if file_type == "PO":
            result = process_po_pdf(pdf_path)
        else:
            result = process_invoice_pdf(pdf_path)
        
        if result:
            return ProcessingResult(success=True, data=result, file_name=pdf_path.name, file_type=file_type)
        else:
            return ProcessingResult(success=False, error="Failed to extract data", file_name=pdf_path.name, file_type=file_type)
    except Exception as e:
        error_msg = f"{pdf_path.name}: {str(e)}"
        logger.error(f"Error processing {pdf_path.name}: {traceback.format_exc()}")
        return ProcessingResult(success=False, error=error_msg, file_name=pdf_path.name, file_type=file_type)


def process_files_batch(files: List[Path], file_type: str, job: ExtractionJob, start_index: int) -> List[Dict]:
    """Process a batch of files with concurrent execution and error handling"""
    results = []
    
    # Process in chunks to manage memory
    for chunk_start in range(0, len(files), CHUNK_SIZE):
        chunk = files[chunk_start:chunk_start + CHUNK_SIZE]
        
        with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
            # Submit all tasks
            future_to_file = {
                executor.submit(process_pdf_with_error_handling, pdf_path, file_type): pdf_path 
                for pdf_path in chunk
            }
            
            # Collect results as they complete
            for future in as_completed(future_to_file):
                pdf_path = future_to_file[future]
                job.processed_files = start_index + chunk_start + 1
                job.message = f"Processing {file_type}: {pdf_path.name} ({job.processed_files}/{job.total_files})"
                
                try:
                    result = future.result(timeout=PDF_TIMEOUT)
                except Exception as e:
                    result = ProcessingResult(
                        success=False, 
                        error=f"Timeout or error: {str(e)}", 
                        file_name=pdf_path.name, 
                        file_type=file_type
                    )
                
                if result.success and result.data:
                    results.append(result.data)
                else:
                    job.failed_files += 1
                    error_msg = f"{result.file_name}: {result.error or 'Unknown error'}"
                    job.errors.append(error_msg)
                    logger.warning(error_msg)
                
                # Force garbage collection to manage memory
                gc.collect()
        
        # Small delay between chunks to prevent overwhelming the system
        import time
        time.sleep(0.1)
    
    return results


def process_job(job_id: str, po_folder: Optional[Path], invoice_folder: Optional[Path], mixed_folder: Optional[Path]):
    """Background job to process PDFs - optimized for bulk processing"""
    job = jobs[job_id]
    job.status = "processing"
    job.message = "Starting extraction..."
    job.errors = []
    job.failed_files = 0
    
    po_files = []
    invoice_files = []
    temp_dirs = []  # Track temp directories for cleanup
    
    try:
        # Collect PO files (recursive search)
        if po_folder and po_folder.exists():
            po_files = list(po_folder.rglob("*.pdf"))
        
        # Collect Invoice files (recursive search)
        if invoice_folder and invoice_folder.exists():
            invoice_files = list(invoice_folder.rglob("*.pdf"))
        
        # Collect from mixed folder (recursive search)
        if mixed_folder and mixed_folder.exists():
            all_pdfs = list(mixed_folder.rglob("*.pdf"))
            for pdf_path in all_pdfs:
                pdf_type = detect_pdf_type(pdf_path)
                if pdf_type == "PO":
                    po_files.append(pdf_path)
                elif pdf_type == "Invoice":
                    invoice_files.append(pdf_path)
        
        job.total_files = len(po_files) + len(invoice_files)
        job.message = f"Found {len(po_files)} PO(s) and {len(invoice_files)} Invoice(s)"
        
        if job.total_files == 0:
            job.status = "completed"
            job.message = "No PDF files found to process"
            return
        
        # Process POs in batches
        job.message = f"Processing {len(po_files)} PO file(s)..."
        po_data = process_files_batch(po_files, "PO", job, 0)
        job.po_count = len(po_data)
        
        # Process Invoices in batches
        job.message = f"Processing {len(invoice_files)} Invoice file(s)..."
        invoice_data = process_files_batch(invoice_files, "Invoice", job, len(po_files))
        job.invoice_count = len(invoice_data)
        
        # Match PO and Invoice (and line items)
        job.message = "Matching POs with Invoices..."
        matched = match_po_invoice(po_data, invoice_data)
        job.matched_count = len(matched)
        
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
        
        # Also include unmatched POs (create rows for their line items)
        matched_po_orders = {m["po"]["order_no"] for m in matched}
        matched_inv_orders = {m["invoice"]["order_no"] for m in matched}
        
        for po in po_data:
            if po.get("order_no") not in matched_po_orders:
                for po_item in po.get("line_items", []):
                    row = create_excel_row(po, {}, po_item, {})
                    rows.append(row)
                if not po.get("line_items"):
                    row = create_excel_row(po, {}, {}, {})
                    rows.append(row)
        
        for inv in invoice_data:
            if inv.get("order_no") not in matched_inv_orders:
                for inv_item in inv.get("line_items", []):
                    row = create_excel_row({}, inv, {}, inv_item)
                    rows.append(row)
                if not inv.get("line_items"):
                    row = create_excel_row({}, inv, {}, {})
                    rows.append(row)
        
        # Create DataFrame and save
        df = pd.DataFrame(rows, columns=EXCEL_HEADERS)
        
        output_file = OUTPUT_DIR / f"extraction_{job_id}.xlsx"
        df.to_excel(output_file, index=False)
        
        # Build completion message
        msg = f"Completed! Extracted {len(rows)} rows ({job.matched_count} matched pairs)"
        if job.failed_files > 0:
            msg += f" | {job.failed_files} file(s) failed"
        
        job.status = "completed"
        job.message = msg
        job.result_file = str(output_file)
        
    except Exception as e:
        job.status = "failed"
        job.message = f"Job failed: {str(e)}"
        logger.error(f"Job {job_id} failed: {traceback.format_exc()}")
    finally:
        # Cleanup temp directories
        for temp_dir in temp_dirs:
            try:
                if temp_dir.exists():
                    shutil.rmtree(temp_dir)
            except:
                pass
        gc.collect()


@app.post("/api/upload")
async def upload_files(
    background_tasks: BackgroundTasks,
    po_folder: Optional[UploadFile] = File(None),
    invoice_folder: Optional[UploadFile] = File(None),
    mixed_folder: Optional[UploadFile] = File(None),
):
    """Upload ZIP folders for processing"""
    job_id = datetime.now().strftime("%Y%m%d_%H%M%S")
    
    po_path = None
    inv_path = None
    mixed_path = None
    temp_dirs = []
    
    job = ExtractionJob(
        job_id=job_id,
        status="pending",
        message="Upload received, preparing..."
    )
    jobs[job_id] = job
    
    # Save and extract PO folder
    if po_folder:
        po_zip = UPLOAD_DIR / f"{job_id}_po.zip"
        with open(po_zip, "wb") as f:
            f.write(await po_folder.read())
        po_path = UPLOAD_DIR / f"{job_id}_po"
        with zipfile.ZipFile(po_zip, 'r') as zip_ref:
            zip_ref.extractall(po_path)
        temp_dirs.append(po_path)
        temp_dirs.append(po_zip)
    
    # Save and extract Invoice folder
    if invoice_folder:
        inv_zip = UPLOAD_DIR / f"{job_id}_inv.zip"
        with open(inv_zip, "wb") as f:
            f.write(await invoice_folder.read())
        inv_path = UPLOAD_DIR / f"{job_id}_inv"
        with zipfile.ZipFile(inv_zip, 'r') as zip_ref:
            zip_ref.extractall(inv_path)
        temp_dirs.append(inv_path)
        temp_dirs.append(inv_zip)
    
    # Save and extract Mixed folder
    if mixed_folder:
        mixed_zip = UPLOAD_DIR / f"{job_id}_mixed.zip"
        with open(mixed_zip, "wb") as f:
            f.write(await mixed_folder.read())
        mixed_path = UPLOAD_DIR / f"{job_id}_mixed"
        with zipfile.ZipFile(mixed_zip, 'r') as zip_ref:
            zip_ref.extractall(mixed_path)
        temp_dirs.append(mixed_path)
        temp_dirs.append(mixed_zip)
    
    # Attach temp_dirs to job for cleanup
    job.__dict__['_temp_dirs'] = temp_dirs
    
    # Start background processing
    background_tasks.add_task(process_job, job_id, po_path, inv_path, mixed_path)
    
    return {"job_id": job_id, "status": "pending"}


@app.get("/api/status/{job_id}")
async def get_status(job_id: str):
    """Get job status"""
    if job_id not in jobs:
        raise HTTPException(status_code=404, detail="Job not found")
    job = jobs[job_id]
    return {
        "job_id": job.job_id,
        "status": job.status,
        "message": job.message,
        "total_files": job.total_files,
        "processed_files": job.processed_files,
        "po_count": job.po_count,
        "invoice_count": job.invoice_count,
        "matched_count": job.matched_count,
        "failed_files": job.failed_files,
        "errors": job.errors,
    }


@app.get("/api/download/{job_id}")
async def download_result(job_id: str):
    """Download the extracted Excel file"""
    if job_id not in jobs:
        raise HTTPException(status_code=404, detail="Job not found")
    job = jobs[job_id]
    if job.status != "completed" or not job.result_file:
        raise HTTPException(status_code=400, detail="Job not completed")
    if not os.path.exists(job.result_file):
        raise HTTPException(status_code=404, detail="Result file not found")
    
    return FileResponse(
        job.result_file,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=f"extracted_data_{job_id}.xlsx"
    )


@app.get("/api/health")
async def health_check():
    return {"status": "healthy"}

# Alias for convenience
@app.get("/health")
async def health_check_alias():
    return {"status": "healthy"}


# Serve frontend - handle both development and production paths
frontend_path = Path("../frontend")
if not frontend_path.exists():
    frontend_path = Path("frontend")
if frontend_path.exists():
    app.mount("/", StaticFiles(directory=str(frontend_path), html=True), name="frontend")


if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=8000)