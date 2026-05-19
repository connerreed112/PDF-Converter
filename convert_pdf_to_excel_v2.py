"""
PDF to Excel Converter for Active Disposal Service dispatch tickets.
Extracts data from 203 image-based PDF pages using OCR and outputs a structured Excel workbook.
v2 - Improved parsing for cleaner output.
"""

import re
import os
from pathlib import Path
import fitz  # PyMuPDF
import pytesseract
from PIL import Image, ImageFilter
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime

# Configure
BASE_DIR = Path(__file__).resolve().parent

tesseract_cmd = os.getenv("TESSERACT_CMD")
if tesseract_cmd:
    pytesseract.pytesseract.tesseract_cmd = tesseract_cmd

PDF_PATH = Path(os.getenv("PDF_PATH", str(BASE_DIR / "input.pdf")))
OUTPUT_PATH = Path(os.getenv("OUTPUT_PATH", str(BASE_DIR / f"{PDF_PATH.stem} - Structured.xlsx")))


def clean_ocr_junk(text):
    """Remove common OCR artifacts from a string."""
    if not text:
        return ""
    text = re.sub(r'^[©=\-—_\s]+', '', text)
    text = re.sub(r'[\-—_=\s]+$', '', text)
    text = re.sub(r'-{3,}.*', '', text)
    text = re.sub(r'_{3,}.*', '', text)
    text = re.sub(r'n{3,}.*', '', text)
    text = re.sub(r'[^A-Za-z0-9\s\.\-\(\)/\*\#\!\&,\'\"]+$', '', text)
    return text.strip()


def parse_ticket(ocr_text, page_num):
    """Parse a single dispatch ticket OCR text into a structured dict."""
    record = {
        "Page": page_num,
        "Order Number": "",
        "Date": "",
        "Location Code": "",
        "Customer Code": "",
        "Location Name": "",
        "Customer Name": "",
        "Location Address": "",
        "City": "",
        "State": "",
        "Contact Person": "",
        "Telephone": "",
        "Purchase Order #": "",
        "Special Instructions": "",
        "Size": "",
        "Description": "",
        "OLD Container #": "",
        "NEW Container #": "",
        "Request By": "",
        "Review Flag": "",
        "Review Notes": "",
    }

    review_notes = []
    full_text = ocr_text

    # --- ORDER NUMBER ---
    order_match = re.search(r'ORDER\s*NUMBER[:\s;]*(\d{5,})', full_text, re.IGNORECASE)
    if order_match:
        record["Order Number"] = order_match.group(1)
    else:
        review_notes.append("Could not parse Order Number")

    # --- DATE ---
    date_match = re.search(r'Date[:\s]*(\d{1,2}[/\-\.]\d{1,2}[/\-\.]\d{2,4})', full_text, re.IGNORECASE)
    if date_match:
        record["Date"] = date_match.group(1)
    else:
        review_notes.append("Could not parse Date")

    # --- LOCATION CODE and CUSTOMER CODE ---
    # Codes can have spaces (e.g., "ALL 301302", "SHI 750599", "ADS 762912")
    code_line_match = re.search(
        r'Location\s*Code[:\s=©]*([A-Z0-9][A-Z0-9\s]{3,15}?)\s{2,}Customer\s*Code[:\s=©]*([A-Z0-9][A-Z0-9\s\-]*)',
        full_text, re.IGNORECASE
    )
    if code_line_match:
        record["Location Code"] = clean_ocr_junk(code_line_match.group(1))
        record["Customer Code"] = clean_ocr_junk(code_line_match.group(2))
    else:
        # Try patterns that allow spaces in codes
        loc_code_match = re.search(r'Location\s*Code[:\s=©]*([A-Z]{2,}[\s]?\d{3,})', full_text, re.IGNORECASE)
        if not loc_code_match:
            loc_code_match = re.search(r'Location\s*Code[:\s=©]*([A-Z0-9]{4,12})', full_text, re.IGNORECASE)
        if loc_code_match:
            record["Location Code"] = clean_ocr_junk(loc_code_match.group(1))
        else:
            review_notes.append("Could not parse Location Code")

        cust_code_match = re.search(r'Customer\s*Code[:\s=©]*([A-Z]{2,}[\s]?\d{3,})', full_text, re.IGNORECASE)
        if not cust_code_match:
            cust_code_match = re.search(r'Customer\s*Code[:\s=©]*([A-Z0-9]{4,12})', full_text, re.IGNORECASE)
        if cust_code_match:
            record["Customer Code"] = clean_ocr_junk(cust_code_match.group(1))
        else:
            review_notes.append("Could not parse Customer Code")

    # --- LOCATION NAME and CUSTOMER NAME ---
    name_line_match = re.search(
        r'Location\s*Name[:\s©]*(.+?)\s{2,}Customer\s*Name[:\s]*(.+?)(?:\n|$)',
        full_text, re.IGNORECASE
    )
    if name_line_match:
        record["Location Name"] = clean_ocr_junk(name_line_match.group(1))
        record["Customer Name"] = clean_ocr_junk(name_line_match.group(2))
    else:
        name_combined = re.search(
            r'Location\s*Name[:\s©]*(.+?)Customer\s*Name[:\s]*(.+?)(?:\n|$)',
            full_text, re.IGNORECASE
        )
        if name_combined:
            record["Location Name"] = clean_ocr_junk(name_combined.group(1))
            record["Customer Name"] = clean_ocr_junk(name_combined.group(2))
        else:
            review_notes.append("Could not parse Location/Customer Name")

    # --- LOCATION ADDRESS ---
    addr_match = re.search(
        r'Location\s*Address[:\s]*(.+?)(?=Contact\s*Person|Telephone[:\s]*\()',
        full_text, re.IGNORECASE | re.DOTALL
    )
    if addr_match:
        addr_block = addr_match.group(1).strip()
        addr_lines = [line.strip() for line in addr_block.split('\n') if line.strip()]

        city = ""
        state = ""
        address_parts = []

        for line in addr_lines:
            state_match = re.match(r'^([A-Za-z\s\.\-]+?)\s+(NJ|NY|PA|CT|DE|MD|VA)\s*$', line, re.IGNORECASE)
            if state_match:
                city = state_match.group(1).strip()
                state = state_match.group(2).upper()
            else:
                cleaned = clean_ocr_junk(line)
                if cleaned:
                    address_parts.append(cleaned)

        record["Location Address"] = "; ".join(address_parts) if address_parts else ""
        record["City"] = city
        record["State"] = state
    else:
        review_notes.append("Could not parse Location Address")

    # --- CONTACT PERSON ---
    contact_match = re.search(
        r'Contact\s*Person[:\s]*(.+?)(?=\s{2,}Telephone|\s+Telephone[:\s]*\(|\n\s*Telephone)',
        full_text, re.IGNORECASE
    )
    if contact_match:
        val = clean_ocr_junk(contact_match.group(1))
        if val and val not in ['-', '—', 'Telephone']:
            record["Contact Person"] = val

    # --- TELEPHONE ---
    phone_match = re.search(r'Telephone[:\s]*(\(?\d{3}\)?[\s\-]?\d{3}[\s\-]?\d{4})', full_text, re.IGNORECASE)
    if phone_match:
        record["Telephone"] = phone_match.group(1)

    # --- PURCHASE ORDER # ---
    po_match = re.search(r'Purchase\s*Order\s*#[:\s]*([A-Za-z0-9][\w\-]{1,25})', full_text, re.IGNORECASE)
    if po_match:
        val = po_match.group(1).strip()
        if not val.lower().startswith('special') and not val.lower().startswith('instruction'):
            record["Purchase Order #"] = val

    # --- SPECIAL INSTRUCTIONS ---
    instr_match = re.search(
        r'Special\s*[Ii]nstructions?[:\s*#%]*(.+?)(?=\n\s*Size[:\s_]|\nSize[:\s_])',
        full_text, re.IGNORECASE | re.DOTALL
    )
    if instr_match:
        val = re.sub(r'\n+', ' ', instr_match.group(1)).strip()
        val = clean_ocr_junk(val)
        record["Special Instructions"] = val
    else:
        instr_match2 = re.search(r'Special\s*[Ii]nstructions?[:\s*#%]*(.+?)(?:\n\n|\nSize)', full_text, re.IGNORECASE | re.DOTALL)
        if instr_match2:
            val = re.sub(r'\n+', ' ', instr_match2.group(1)).strip()
            record["Special Instructions"] = clean_ocr_junk(val)

    # --- SIZE ---
    size_match = re.search(r'Size[:\s_]*(\d+\.?\d*)', full_text, re.IGNORECASE)
    if size_match:
        record["Size"] = size_match.group(1)
    else:
        yd_match = re.search(r'(\d+)\s*YD', full_text, re.IGNORECASE)
        if yd_match:
            record["Size"] = yd_match.group(1)
            review_notes.append("Size inferred from instructions text")

    # --- DESCRIPTION ---
    desc_match = re.search(r'Description[:\s]*([A-Z][A-Z\s]+?)(?:\s+OLD[:\s]|\s{3,})', full_text, re.IGNORECASE)
    if desc_match:
        record["Description"] = desc_match.group(1).strip()
    else:
        review_notes.append("Could not parse Description")

    # --- OLD / NEW container numbers ---
    old_match = re.search(r'OLD[:\s]*(\d{1,6})', full_text, re.IGNORECASE)
    if old_match:
        record["OLD Container #"] = old_match.group(1)

    new_match = re.search(r'NEW[:\s]*(\d{1,6})', full_text, re.IGNORECASE)
    if new_match:
        record["NEW Container #"] = new_match.group(1)

    # --- REQUEST BY ---
    req_match = re.search(r'REQUEST\s*BY[:\s]*([A-Za-z][A-Za-z0-9\s\.\-]*?)(?:\n|Signature|\s{3,})', full_text, re.IGNORECASE)
    if req_match:
        val = clean_ocr_junk(req_match.group(1))
        if val and len(val) > 1:
            record["Request By"] = val

    # --- Set review flags ---
    if review_notes:
        record["Review Flag"] = "Review"
        record["Review Notes"] = "; ".join(review_notes)

    return record


def parse_date_safe(date_str):
    """Try to parse a date string into datetime for proper sorting."""
    if not date_str:
        return None
    for fmt in ("%m/%d/%Y", "%m/%d/%y", "%m-%d-%Y", "%m-%d-%y", "%m.%d.%Y"):
        try:
            return datetime.strptime(date_str, fmt)
        except ValueError:
            continue
    return None


def main():
    if not PDF_PATH.exists():
        raise FileNotFoundError(f"PDF not found at {PDF_PATH}. Set PDF_PATH to the source file you want to convert.")

    print(f"Opening PDF: {PDF_PATH}")
    doc = fitz.open(str(PDF_PATH))
    total_pages = len(doc)
    print(f"Total pages: {total_pages}")

    all_records = []

    for i in range(total_pages):
        if (i + 1) % 10 == 0 or i == 0:
            print(f"Processing page {i + 1}/{total_pages}...")

        page = doc[i]
        mat = fitz.Matrix(3, 3)
        pix = page.get_pixmap(matrix=mat)
        img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
        img = img.filter(ImageFilter.SHARPEN)

        ocr_text = pytesseract.image_to_string(img)
        record = parse_ticket(ocr_text, i + 1)
        all_records.append(record)

    doc.close()

    print(f"\nExtracted {len(all_records)} records. Building Excel...")

    # --- CREATE EXCEL WORKBOOK ---
    wb = Workbook()
    ws = wb.active
    ws.title = "Dispatch Tickets"

    headers = [
        "Page", "Order Number", "Date", "Location Code", "Customer Code",
        "Location Name", "Customer Name", "Location Address", "City", "State",
        "Contact Person", "Telephone", "Purchase Order #", "Special Instructions",
        "Size", "Description", "OLD Container #", "NEW Container #",
        "Request By", "Review Flag", "Review Notes"
    ]

    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    review_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    light_yellow = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    thin_border = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"), bottom=Side(style="thin"),
    )

    for col_idx, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = thin_border

    for row_idx, record in enumerate(all_records, 2):
        for col_idx, header in enumerate(headers, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=record.get(header, ""))
            cell.border = thin_border
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            if record.get("Review Flag") == "Review":
                if header == "Review Flag":
                    cell.fill = review_fill
                    cell.font = Font(bold=True)
                elif header == "Review Notes":
                    cell.fill = light_yellow

    col_widths = {
        "Page": 6, "Order Number": 14, "Date": 12, "Location Code": 16,
        "Customer Code": 16, "Location Name": 28, "Customer Name": 28,
        "Location Address": 35, "City": 16, "State": 6,
        "Contact Person": 22, "Telephone": 16, "Purchase Order #": 16,
        "Special Instructions": 45, "Size": 8, "Description": 22,
        "OLD Container #": 14, "NEW Container #": 14, "Request By": 18,
        "Review Flag": 10, "Review Notes": 40
    }
    for col_idx, header in enumerate(headers, 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = col_widths.get(header, 15)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(all_records) + 1}"

    # --- SUMMARY SHEET ---
    ws_summary = wb.create_sheet("Summary")
    ws_summary.cell(row=1, column=1, value="Open Dispatch Tickets Summary").font = Font(bold=True, size=14)
    ws_summary.cell(row=2, column=1, value=f"Source: {PDF_PATH.name}").font = Font(italic=True, size=10)

    total = len(all_records)
    review_count = sum(1 for r in all_records if r.get("Review Flag") == "Review")
    clean_count = total - review_count

    dates = [parse_date_safe(r["Date"]) for r in all_records if r["Date"]]
    dates = [d for d in dates if d is not None]
    min_date = min(dates).strftime("%m/%d/%Y") if dates else "N/A"
    max_date = max(dates).strftime("%m/%d/%Y") if dates else "N/A"

    descriptions = {}
    for r in all_records:
        desc = r.get("Description", "").upper().strip()
        if desc:
            descriptions[desc] = descriptions.get(desc, 0) + 1

    summary_data = [
        ("Total Dispatch Tickets", total),
        ("Clean Records (no issues)", clean_count),
        ("Records Flagged for Review", review_count),
        ("", ""),
        ("Unique Customer Names", len(set(r["Customer Name"] for r in all_records if r["Customer Name"]))),
        ("Unique Location Names", len(set(r["Location Name"] for r in all_records if r["Location Name"]))),
        ("Date Range (Earliest)", min_date),
        ("Date Range (Latest)", max_date),
        ("", ""),
        ("Ticket Types (Description field):", ""),
    ]
    for desc, count in sorted(descriptions.items(), key=lambda x: -x[1]):
        summary_data.append((f"  {desc}", count))

    for r_idx, (label, value) in enumerate(summary_data, 4):
        cell_a = ws_summary.cell(row=r_idx, column=1, value=label)
        if not label.startswith("  "):
            cell_a.font = Font(bold=True)
        ws_summary.cell(row=r_idx, column=2, value=value)

    ws_summary.column_dimensions["A"].width = 35
    ws_summary.column_dimensions["B"].width = 25

    wb.save(str(OUTPUT_PATH))
    print(f"\nExcel file saved to: {OUTPUT_PATH}")
    print(f"  - {total} tickets extracted")
    print(f"  - {clean_count} clean records")
    print(f"  - {review_count} flagged for review")
    print(f"  - Date range: {min_date} to {max_date}")


if __name__ == "__main__":
    main()
