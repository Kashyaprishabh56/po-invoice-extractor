"""Test extraction with the sample PDFs - standalone test"""
import pdfplumber
import pandas as pd
import re
from pathlib import Path

EXCEL_HEADERS = [
    "Dealer Invoice No.", "Order Date", "Order No.", "State (Billing)",
    "State (Shipping)", "City (Shipping)", "Customer Name", "GST Number",
    "CONTACT NO.", "EMAIL ID", "BILLING ADDRESS", "DELIVERY ADDRESS",
    "PINCODE", "CATEGORY", "Qty", "MRP", "PRODUCT", "SKU",
    "SALE PRICE", "PO Price", "PO Number", "PO Date",
    "Customer Invoice Number", "Customer Invoice Date"
]

def clean_text(text):
    if not text:
        return ""
    text = text.replace('\u20b9', 'Rs.')
    text = text.replace('\xa0', ' ')
    text = re.sub(r'\s+', ' ', text)
    return text.strip()

def extract_order_no(text):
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

def extract_po_number(text):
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

def extract_po_date(text):
    patterns = [
        r'PO Date\s*:\s*(\d{2}/\d{2}/\d{4})',
        r'Date\s*:\s*(\d{2}/\d{2}/\d{4})',
    ]
    for pattern in patterns:
        match = re.search(pattern, text)
        if match:
            return match.group(1).strip()
    return None

def extract_invoice_number(text):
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

def extract_invoice_date(text):
    patterns = [
        r'Date\s*:\s*(\d{2}/\d{2}/\d{4})',
    ]
    for pattern in patterns:
        match = re.search(pattern, text)
        if match:
            return match.group(1).strip()
    return None

def extract_place_of_supply(text):
    patterns = [
        r'Place Of Supply\s*:\s*([^\n]+?)(?:\s+(?:PO Date|Date|Order|Vendor|Bill|Deliver|#|$))',
        r'Place of Supply\s*:\s*([^\n]+?)(?:\s+(?:PO Date|Date|Order|Vendor|Bill|Deliver|#|$))',
    ]
    for pattern in patterns:
        match = re.search(pattern, text, re.IGNORECASE)
        if match:
            return match.group(1).strip()
    return None

def parse_address_from_table_cell(cell_text):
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
        
        # City (usually all caps, short)
        if line.isupper() and 2 < len(line) < 20 and not result["city"]:
            result["city"] = line.title()
            continue
        
        # Address
        if not result["address"]:
            result["address"] = line
        else:
            result["address"] += ", " + line
    
    return result

def extract_addresses_from_tables(tables, doc_type):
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
                    # Find the data row (next row usually)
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

def extract_item_details(text, tables):
    result = {
        "category": "", "product": "", "sku": "", "qty": "", "mrp": "",
        "rate": "", "igst": "", "amount": "", "hsn": ""
    }
    
    # Extract from tables - look for item row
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
        
        # Process data row after header
        if header_row_idx >= 0 and header_row_idx + 1 < len(table):
            data_row = table[header_row_idx + 1]
            if data_row:
                # Item description
                if 'item' in header_map and header_map['item'] < len(data_row):
                    cell = data_row[header_map['item']]
                    if cell:
                        result["product"] = clean_text(str(cell).split('\n')[0])
                        # Extract SKU from description
                        sku_match = re.search(r'\b(\d{4})\b', str(cell))
                        if sku_match and int(sku_match.group(1)) > 1000:
                            result["sku"] = sku_match.group(1)
                        # Extract category
                        if 'rim lock' in str(cell).lower():
                            result["category"] = "Rim locks"
                
                # Qty
                if 'qty' in header_map and header_map['qty'] < len(data_row):
                    cell = data_row[header_map['qty']]
                    if cell and re.match(r'^\d+$', str(cell).strip()):
                        result["qty"] = str(cell).strip()
                
                # Rate / Price
                if 'rate' in header_map and header_map['rate'] < len(data_row):
                    cell = data_row[header_map['rate']]
                    if cell and ('rs.' in str(cell).lower() or '₹' in str(cell)):
                        result["rate"] = clean_text(str(cell))
                
                # MRP
                if 'mrp' in header_map and header_map['mrp'] < len(data_row):
                    cell = data_row[header_map['mrp']]
                    if cell and re.match(r'^\d+\.?\d*$', str(cell).strip()):
                        result["mrp"] = str(cell).strip()
                
                # Amount
                if 'amount' in header_map and header_map['amount'] < len(data_row):
                    cell = data_row[header_map['amount']]
                    if cell and ('rs.' in str(cell).lower() or '₹' in str(cell)):
                        result["amount"] = clean_text(str(cell))
                
                # IGST
                if 'igst' in header_map and header_map['igst'] < len(data_row):
                    cell = data_row[header_map['igst']]
                    if cell:
                        result["igst"] = clean_text(str(cell))
                
                # HSN
                if 'hsn' in header_map and header_map['hsn'] < len(data_row):
                    cell = data_row[header_map['hsn']]
                    if cell:
                        hsn_match = re.search(r'HSN Code:?\s*(\d+)', str(cell))
                        if hsn_match:
                            result["hsn"] = hsn_match.group(1)
    
    # Also check all rows for HSN
    for table in tables:
        for row in table:
            if not row:
                continue
            row_str = ' '.join([str(c) for c in row if c])
            if 'hsn code' in row_str.lower():
                hsn_match = re.search(r'HSN Code:?\s*(\d+)', row_str)
                if hsn_match:
                    result["hsn"] = hsn_match.group(1)
    
    # Fallback from text
    if not result["category"]:
        cat_match = re.search(r'(Rim locks|Locks|Hardware)', text, re.IGNORECASE)
        if cat_match:
            result["category"] = cat_match.group(1)
    
    if not result["mrp"]:
        mrp_match = re.search(r'MRP\s*[:\s]*(\d+\.?\d*)', text, re.IGNORECASE)
        if mrp_match:
            result["mrp"] = mrp_match.group(1)
    
    if not result["sku"]:
        sku_match = re.search(r'\b(\d{4})\b', text)
        if sku_match and int(sku_match.group(1)) > 1000:
            result["sku"] = sku_match.group(1)
    
    if not result["product"]:
        item_match = re.search(r'Item & Description\s*[^\n]*\n([^\n]+)', text, re.IGNORECASE)
        if item_match:
            result["product"] = clean_text(item_match.group(1))
    
    return result

def process_po_pdf(pdf_path):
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
        if 'PURCHASE ORDER' not in full_text.upper() and 'Purchase Order' not in full_text:
            return None
        
        order_no = extract_order_no(full_text)
        po_number = extract_po_number(full_text)
        po_date = extract_po_date(full_text)
        place_of_supply = extract_place_of_supply(full_text)
        
        # Extract addresses from tables
        addresses = extract_addresses_from_tables(all_tables, "PO")
        vendor_parsed = addresses.get("vendor", {})
        deliver_parsed = addresses.get("deliver", {})
        
        item_details = extract_item_details(full_text, all_tables)
        
        return {
            "type": "PO", "source_file": pdf_path.name, "order_no": order_no,
            "po_number": po_number, "po_date": po_date, "place_of_supply": place_of_supply,
            "vendor_name": vendor_parsed.get("name", ""), "vendor_address": vendor_parsed.get("address", ""),
            "vendor_city": vendor_parsed.get("city", ""), "vendor_state": vendor_parsed.get("state", ""),
            "vendor_pincode": vendor_parsed.get("pincode", ""), "vendor_phone": vendor_parsed.get("phone", ""),
            "vendor_gst": vendor_parsed.get("gst", ""), "customer_name": deliver_parsed.get("name", ""),
            "customer_address": deliver_parsed.get("address", ""), "customer_city": deliver_parsed.get("city", ""),
            "customer_state": deliver_parsed.get("state", ""), "customer_pincode": deliver_parsed.get("pincode", ""),
            "customer_phone": deliver_parsed.get("phone", ""), "category": item_details["category"],
            "product": item_details["product"], "sku": item_details["sku"],
            "qty": item_details["qty"], "mrp": item_details["mrp"],
            "po_price": item_details["rate"], "sale_price": item_details["rate"],
            "hsn": item_details["hsn"],
        }
    except Exception as e:
        print(f"Error processing PO {pdf_path}: {e}")
        import traceback
        traceback.print_exc()
        return None

def process_invoice_pdf(pdf_path):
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
        
        item_details = extract_item_details(full_text, all_tables)
        
        return {
            "type": "Invoice", "source_file": pdf_path.name, "order_no": order_no,
            "invoice_number": invoice_number, "invoice_date": invoice_date,
            "place_of_supply": place_of_supply,
            "customer_name": bill_parsed.get("name", ""), "customer_address": bill_parsed.get("address", ""),
            "customer_city": bill_parsed.get("city", ""), "customer_state": bill_parsed.get("state", ""),
            "customer_pincode": bill_parsed.get("pincode", ""), "customer_phone": bill_parsed.get("phone", ""),
            "customer_gst": bill_parsed.get("gst", ""),
            "deliver_name": deliver_parsed.get("name", ""), "deliver_address": deliver_parsed.get("address", ""),
            "deliver_city": deliver_parsed.get("city", ""), "deliver_state": deliver_parsed.get("state", ""),
            "deliver_pincode": deliver_parsed.get("pincode", ""),
            "category": item_details["category"], "product": item_details["product"],
            "sku": item_details["sku"], "qty": item_details["qty"],
            "mrp": item_details["mrp"], "rate": item_details["rate"],
            "hsn": item_details["hsn"],
        }
    except Exception as e:
        print(f"Error processing Invoice {pdf_path}: {e}")
        import traceback
        traceback.print_exc()
        return None

def match_po_invoice(po_list, invoice_list):
    invoice_by_order = {}
    for inv in invoice_list:
        if inv.get("order_no"):
            invoice_by_order[inv["order_no"]] = inv
    matched = []
    for po in po_list:
        order_no = po.get("order_no")
        if order_no and order_no in invoice_by_order:
            matched.append({"po": po, "invoice": invoice_by_order[order_no]})
    return matched

def create_excel_row(po, inv):
    billing_state = po.get("vendor_state", "") or inv.get("customer_state", "")
    shipping_state = po.get("customer_state", "") or inv.get("deliver_state", "")
    shipping_city = po.get("customer_city", "") or inv.get("deliver_city", "")
    customer_name = po.get("customer_name", "") or inv.get("customer_name", "")
    gst_number = po.get("vendor_gst", "") or inv.get("customer_gst", "")
    contact_no = po.get("vendor_phone", "") or inv.get("customer_phone", "")
    email_id = ""
    billing_address = po.get("vendor_address", "") or inv.get("customer_address", "")
    delivery_address = po.get("customer_address", "") or inv.get("deliver_address", "")
    pincode = po.get("customer_pincode", "") or inv.get("deliver_pincode", "") or po.get("vendor_pincode", "")
    category = po.get("category", "") or inv.get("category", "")
    qty = po.get("qty", "") or inv.get("qty", "")
    mrp = inv.get("mrp", "")
    product = po.get("product", "") or inv.get("product", "")
    sku = po.get("sku", "") or inv.get("sku", "")
    sale_price = po.get("po_price", "") or po.get("sale_price", "")
    po_price = po.get("po_price", "") or po.get("sale_price", "")
    po_number = po.get("po_number", "")
    po_date = po.get("po_date", "")
    invoice_number = inv.get("invoice_number", "")
    invoice_date = inv.get("invoice_date", "")
    order_date = po.get("po_date", "")
    return {
        "Dealer Invoice No.": invoice_number, "Order Date": order_date,
        "Order No.": po.get("order_no", ""), "State (Billing)": billing_state,
        "State (Shipping)": shipping_state, "City (Shipping)": shipping_city,
        "Customer Name": customer_name, "GST Number": gst_number,
        "CONTACT NO.": contact_no, "EMAIL ID": email_id,
        "BILLING ADDRESS": billing_address, "DELIVERY ADDRESS": delivery_address,
        "PINCODE": pincode, "CATEGORY": category, "Qty": qty,
        "MRP": mrp, "PRODUCT": product, "SKU": sku,
        "SALE PRICE": sale_price, "PO Price": po_price,
        "PO Number": po_number, "PO Date": po_date,
        "Customer Invoice Number": invoice_number, "Customer Invoice Date": invoice_date,
    }

# Test with sample files
po_path = Path("PurchaseOrder_GSSPO20643.pdf")
inv_path = Path("Invoice_GS_60600_A60600.pdf")

print("=" * 80)
print("TESTING PO EXTRACTION")
print("=" * 80)
po_data = process_po_pdf(po_path)
if po_data:
    for k, v in po_data.items():
        print(f"  {k}: {v}")
else:
    print("  FAILED to extract PO")

print("\n" + "=" * 80)
print("TESTING INVOICE EXTRACTION")
print("=" * 80)
inv_data = process_invoice_pdf(inv_path)
if inv_data:
    for k, v in inv_data.items():
        print(f"  {k}: {v}")
else:
    print("  FAILED to extract Invoice")

print("\n" + "=" * 80)
print("TESTING MATCHING")
print("=" * 80)
matched = match_po_invoice([po_data] if po_data else [], [inv_data] if inv_data else [])
print(f"Matched pairs: {len(matched)}")

if matched:
    print("\n" + "=" * 80)
    print("CREATING EXCEL ROW")
    print("=" * 80)
    row = create_excel_row(matched[0]["po"], matched[0]["invoice"])
    for k, v in row.items():
        print(f"  {k}: {v}")
    
    df = pd.DataFrame([row], columns=EXCEL_HEADERS)
    output_path = Path("test_output.xlsx")
    df.to_excel(output_path, index=False)
    print(f"\nTest Excel saved to: {output_path}")