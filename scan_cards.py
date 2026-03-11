#!/usr/bin/env python3
"""
Business Card Scanner - Local PDF to Excel
Scans business cards from PDF files and exports structured data to Excel.
Works on CPU only (no GPU required). Uses Tesseract OCR.

Usage:
    python scan_cards.py input.pdf [output.xlsx]

Requirements:
    System: tesseract-ocr, tesseract-ocr-ara
    Python: pytesseract, Pillow, pymupdf, openpyxl, numpy
"""

import sys
import re
import fitz  # PyMuPDF
import pytesseract
import numpy as np
from PIL import Image, ImageFilter, ImageEnhance, ImageOps
from pyzbar.pyzbar import decode as decode_qr
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from pathlib import Path


# ---------------------------------------------------------------------------
# Image preprocessing
# ---------------------------------------------------------------------------

def preprocess_image(img):
    """Preprocess a business card image for optimal OCR."""
    gray = img.convert('L')
    arr = np.array(gray)
    # Auto-invert truly dark background cards (threshold 128)
    if arr.mean() < 128:
        gray = ImageOps.invert(gray)
    enhancer = ImageEnhance.Contrast(gray)
    gray = enhancer.enhance(1.5)
    gray = gray.filter(ImageFilter.SHARPEN)
    return gray


# ---------------------------------------------------------------------------
# QR Code decoding
# ---------------------------------------------------------------------------

def read_qr_codes(img):
    """Decode QR codes from image. Returns dict of extracted fields."""
    qr_fields = {}
    try:
        results = decode_qr(img)
        # Also try grayscale / inverted for dark cards
        if not results:
            results = decode_qr(img.convert('L'))
        if not results:
            results = decode_qr(ImageOps.invert(img.convert('L')))
    except Exception:
        return qr_fields

    for qr in results:
        data = qr.data.decode('utf-8', errors='replace').strip()
        if not data:
            continue

        # vCard parsing
        if 'BEGIN:VCARD' in data.upper():
            qr_fields.update(_parse_vcard(data))
        # URL
        elif data.startswith('http') or data.startswith('www'):
            url = data.lower().rstrip('/')
            if url.startswith('http://'):
                url = url[7:]
            elif url.startswith('https://'):
                url = url[8:]
            qr_fields.setdefault('Website', url)
        # Email
        elif '@' in data and '.' in data:
            qr_fields.setdefault('Email', data.lower())

    return qr_fields


def _parse_vcard(vcard_text):
    """Parse vCard text into field dict."""
    fields = {}
    for line in vcard_text.split('\n'):
        line = line.strip()
        upper = line.upper()
        if upper.startswith('FN:') or upper.startswith('FN;'):
            fields['Name'] = line.split(':', 1)[1].strip()
        elif upper.startswith('N:') or upper.startswith('N;'):
            parts = line.split(':', 1)[1].split(';')
            if len(parts) >= 2:
                name = f"{parts[1].strip()} {parts[0].strip()}".strip()
                if name:
                    fields.setdefault('Name', name)
        elif upper.startswith('TEL'):
            phone = line.split(':', 1)[1].strip() if ':' in line else ''
            if phone:
                existing = fields.get('Phone', '')
                fields['Phone'] = f"{existing} ; {phone}".strip(' ;') if existing else phone
        elif upper.startswith('EMAIL'):
            email = line.split(':', 1)[1].strip().lower() if ':' in line else ''
            if email:
                existing = fields.get('Email', '')
                fields['Email'] = f"{existing} ; {email}".strip(' ;') if existing else email
        elif upper.startswith('ORG'):
            fields['Company'] = line.split(':', 1)[1].strip().rstrip(';')
        elif upper.startswith('TITLE'):
            fields['Title'] = line.split(':', 1)[1].strip()
        elif upper.startswith('ADR'):
            parts = line.split(':', 1)[1].split(';') if ':' in line else []
            addr = ', '.join(p.strip() for p in parts if p.strip())
            if addr:
                fields['Address'] = addr
        elif upper.startswith('URL'):
            url = line.split(':', 1)[1].strip() if ':' in line else ''
            if url:
                fields['Website'] = url.lower()
    return fields


# ---------------------------------------------------------------------------
# OCR (multi-pass)
# ---------------------------------------------------------------------------

def ocr_multipass(img):
    """Run Tesseract with multiple strategies, extract fields from each,
    and merge the best value per field."""
    # Pass 1: standard preprocessing + eng+ara + psm 4 (primary)
    processed = preprocess_image(img)
    text1 = pytesseract.image_to_string(processed, lang='eng+ara', config='--psm 4')
    fields1 = extract_fields(text1)

    # Pass 2: light preprocessing + eng only + psm 6 (catches different layouts)
    gray = img.convert('L')
    gray = ImageEnhance.Contrast(gray).enhance(1.5)
    gray = gray.filter(ImageFilter.SHARPEN)
    text2 = pytesseract.image_to_string(gray, lang='eng', config='--psm 6')
    fields2 = extract_fields(text2)

    # Merge: for each field, pick the better value
    merged = {}
    for key in ['Name', 'Title', 'Company', 'Email', 'Phone', 'Address', 'Website']:
        v1 = fields1.get(key, '').strip()
        v2 = fields2.get(key, '').strip()
        if not v1:
            merged[key] = v2
        elif not v2:
            merged[key] = v1
        elif key in ('Email', 'Phone'):
            # Merge unique values from both passes
            all_vals = [x.strip() for x in (v1 + ' ; ' + v2).split(';')]
            seen = []
            for v in all_vals:
                v = v.strip()
                if v and v not in seen:
                    seen.append(v)
            merged[key] = ' ; '.join(seen)
        else:
            # Always prefer pass 1 (more reliable) for text fields
            merged[key] = v1

    return merged


# ---------------------------------------------------------------------------
# Field extraction helpers
# ---------------------------------------------------------------------------

EMAIL_RE = re.compile(
    r'[A-Za-z0-9._%+\-]+\s*[@Q]\s*[A-Za-z0-9.\-]+\.[A-Za-z]{2,}',
    re.IGNORECASE,
)

PHONE_RE = re.compile(
    r'(?:[\+]?\d[\d\s\-().]{6,}\d)',
)

WEBSITE_RE = re.compile(
    r'(?:(?:https?://)?(?:www\.)[A-Za-z0-9.\-]+\.[A-Za-z]{2,}(?:/\S*)?'
    r'|[A-Za-z0-9\-]+\.(?:com|net|org|gov|edu|ae|kw|tj|tech|io|co)\b(?:\.\w{2})?)',
    re.IGNORECASE,
)

FAX_RE = re.compile(r'[Ff]ax\s*[:;]?\s*([\+\d\s\-().]+)', re.IGNORECASE)

# Common job title keywords
TITLE_KEYWORDS = [
    'CEO', 'CTO', 'CFO', 'COO', 'CMO', 'CIO',
    'President', 'Vice President', 'VP',
    'Director', 'Manager', 'Head',
    'Engineer', 'Expert', 'Specialist', 'Consultant',
    'Advisor', 'Adviser', 'Minister', 'Deputy',
    'General Manager', 'Senior', 'Junior', 'Lead', 'Chief',
    'Officer', 'Chairman', 'Founder', 'Partner',
    'Supervisor', 'Coordinator', 'Administrator',
    'Analyst', 'Architect', 'Developer',
    'Customer Engagement',
]

# Address indicator words
ADDRESS_KEYWORDS = [
    'St.', 'St,', 'Str.', 'Street', 'Avenue', 'Ave', 'Blvd', 'Road', 'Rd',
    'P.O.Box', 'PO Box', 'P.O. Box', 'Box:',
    'Floor', 'Suite', 'Tower', 'Building',
    'Cairo', 'Egypt', 'Dubai', 'UAE', 'France', 'Sharjah', 'Kuwait',
    'Tajikistan', 'Dushanbe', 'Jonage', 'Maadi', 'Jumeirah',
    'United Arab Emirates',
]

# Organization keywords
ORG_KEYWORDS = [
    'LLC', 'Ltd', 'Inc', 'Corp', 'Company', 'International',
    'Ministry', 'Republic', 'State of', 'Government',
    'Services', 'Group', 'Institute',
    'University', 'Department',
    'MASDAR', 'INFINITY',
]


def fix_ocr_email(raw_email):
    """Fix common OCR errors in email addresses."""
    email = raw_email.strip()
    email = re.sub(r'\s+', '', email)  # remove spaces
    email = email.replace('Q', '@', 1) if '@' not in email and 'Q' in email else email
    # Fix common OCR letter substitutions
    email = re.sub(r'oower', 'ower', email)     # 'p' misread as 'oo'
    email = re.sub(r'(?<!\.)ower\b', 'power', email) if 'power' not in email and 'ower' in email else email
    email = re.sub(r'(?<=\w)l(?=\w)', 'l', email)  # just in case
    # Fix double dots or missing dots
    email = re.sub(r'\.{2,}', '.', email)
    return email.lower()


def clean_name(raw_name):
    """Clean OCR artifacts from a name string."""
    name = raw_name.strip()
    # Remove common OCR artifacts at end: (her/she) misread, trailing symbols
    name = re.sub(r'\s*[(\[][^)]*[)\]]\s*$', '', name)
    name = re.sub(r'\s+[a-z]{5,}\)?\s*$', '', name)  # trailing lowercase junk
    # Fix common OCR character substitutions in names
    name = re.sub(r'!$', 'i', name)  # "Nag!" → "Nagi"
    name = re.sub(r'!\s', 'i ', name)
    name = re.sub(r'\b0(\w)', r'O\1', name)  # leading zero → O
    name = re.sub(r'\b1(?=[A-Z])', 'I', name)  # leading 1 before cap → I
    # "NagI" → "Nagi" (trailing uppercase I after lowercase)
    name = re.sub(r'([a-z])I\b', r'\1i', name)
    # Remove trailing/leading artifacts
    name = re.sub(r'[|©®#\d]+', '', name).strip(' .-_*,')
    return name


def fix_ocr_phone(raw_phone):
    """Clean up phone number from OCR artifacts."""
    phone = raw_phone.strip()
    # Remove obvious non-phone chars but keep +, digits, spaces, dashes, parens
    phone = re.sub(r'[^+\d\s\-()./]', '', phone)
    phone = phone.strip(' .-')
    return phone


def is_arabic(text):
    """Check if text contains Arabic characters."""
    return bool(re.search(r'[\u0600-\u06FF]', text))


def extract_fields(raw_text):
    """Parse OCR text into structured business card fields."""
    lines = [l.strip() for l in raw_text.split('\n') if l.strip()]

    # --- Extract emails ---
    emails = []
    email_lines = set()
    for i, line in enumerate(lines):
        for m in EMAIL_RE.finditer(line):
            email = fix_ocr_email(m.group())
            if email not in emails:
                emails.append(email)
                email_lines.add(i)

    # --- Extract fax ---
    fax = ''
    fax_lines = set()
    for i, line in enumerate(lines):
        m = FAX_RE.search(line)
        if m:
            fax = fix_ocr_phone(m.group(1))
            fax_lines.add(i)

    # --- Extract phones ---
    phones = []
    phone_lines = set()
    TEL_PREFIX_RE = re.compile(r'(?:Phone|Mobile|Mob|Tel|Cell)\s*[.:]\s*', re.IGNORECASE)
    for i, line in enumerate(lines):
        if i in email_lines:
            continue
        # For lines with both Tel and Fax, extract the Tel portion
        cleaned = line
        if i in fax_lines:
            # Remove the fax portion and extract the phone part
            cleaned = FAX_RE.sub('', cleaned)
        cleaned = TEL_PREFIX_RE.sub('', cleaned)
        for m in PHONE_RE.finditer(cleaned):
            phone = fix_ocr_phone(m.group())
            digits_only = re.sub(r'\D', '', phone)
            if len(digits_only) >= 7:
                # Skip if this is the fax number
                fax_digits = re.sub(r'\D', '', fax)
                if fax_digits and digits_only == fax_digits:
                    continue
                if phone not in phones:
                    phones.append(phone)
                    phone_lines.add(i)

    # --- Extract websites ---
    websites = []
    website_lines = set()
    for i, line in enumerate(lines):
        for m in WEBSITE_RE.finditer(line):
            site = m.group().strip().lower()
            # Skip only if this exact match is embedded in an email on THIS line
            match_start = m.start()
            is_part_of_email = False
            for em in EMAIL_RE.finditer(line):
                if em.start() <= match_start <= em.end():
                    is_part_of_email = True
                    break
            if is_part_of_email:
                continue
            # Fix "wwwsite.com" → "www.site.com"
            if site.startswith('www') and not site.startswith('www.'):
                site = 'www.' + site[3:]
            if site not in websites:
                websites.append(site)
                website_lines.add(i)

    # --- Extract addresses ---
    address_parts = []
    address_lines = set()
    for i, line in enumerate(lines):
        if i in email_lines or i in phone_lines or i in website_lines or i in fax_lines:
            continue
        # Check if line contains address keywords
        clean_line = re.sub(r'^(?:Address|Addr)\s*[:;]\s*', '', line, flags=re.IGNORECASE).strip()
        if any(kw.lower() in clean_line.lower() for kw in ADDRESS_KEYWORDS):
            # Make sure it's not just a company name line
            if not any(clean_line.strip().upper() == kw.upper() for kw in ['ENGINEERING', 'ENERGY']):
                # Clean address artifacts
                clean_line = re.sub(r'^[©®@#|9,]+\s*', '', clean_line).strip()
                address_parts.append(clean_line)
                address_lines.add(i)
        # Also catch lines that look like postal codes
        elif re.search(r'\b\d{5,6}\b', clean_line) and not re.search(r'[@]', clean_line):
            if len(clean_line) > 5:
                address_parts.append(clean_line)
                address_lines.add(i)

    used_lines = email_lines | phone_lines | website_lines | address_lines | fax_lines

    # --- Remaining lines → name, title, company ---
    # Also recover text from phone/email lines that have title or company info
    recovered_text = []
    for i in phone_lines | fax_lines:
        line = lines[i]
        # Strip phone numbers and labels from the line to see if text remains
        stripped = TEL_PREFIX_RE.sub('', line)
        stripped = FAX_RE.sub('', stripped)
        stripped = PHONE_RE.sub('', stripped)
        stripped = re.sub(r'[,;:Q©@|]+', ' ', stripped).strip()
        stripped = re.sub(r'\s{2,}', ' ', stripped).strip()
        # If meaningful text remains (3+ alpha chars), recover it
        alpha = re.sub(r'[^A-Za-z\s]', '', stripped).strip()
        if len(alpha) >= 3 and any(kw.lower() in alpha.lower() for kw in TITLE_KEYWORDS):
            recovered_text.append(alpha)

    remaining = []
    for i, line in enumerate(lines):
        if i in used_lines:
            continue
        # Clean out OCR artifacts (single chars, pipe chars, symbols)
        cleaned = re.sub(r'^[|©®&\-\s]+$', '', line).strip()
        cleaned = re.sub(r'^[|©®#]+\s*', '', cleaned).strip()
        if not cleaned or len(cleaned) < 2:
            continue
        # Skip lines with phone/email prefixes that were already consumed
        if re.match(r'^(Phone|Mobile|Mob|Tel|E-?mail|Fax|Cell)\s*[:;]', cleaned, re.IGNORECASE):
            continue
        remaining.append(cleaned)

    # Separate remaining into: name, title, company
    name = ''
    title = ''
    company = ''

    name_candidates = []
    title_candidates = []
    company_candidates = []

    for text in remaining + recovered_text:
        text_clean = text.strip(' |.-_*')
        if not text_clean:
            continue

        # Skip pure Arabic lines
        if is_arabic(text_clean) and not re.search(r'[A-Za-z]', text_clean):
            continue

        # Check if it looks like a title
        is_title = False
        for kw in TITLE_KEYWORDS:
            if kw.lower() in text_clean.lower():
                is_title = True
                break

        # Check if it looks like an organization
        is_org = False
        org_match_pos = -1
        for kw in ORG_KEYWORDS:
            pos = text_clean.lower().find(kw.lower())
            if pos >= 0:
                is_org = True
                if org_match_pos < 0 or pos < org_match_pos:
                    org_match_pos = pos

        # Handle lines with BOTH a person name and company (e.g. "Omar Nagi INFINITY POWER")
        if is_org and org_match_pos > 5:
            before_org = text_clean[:org_match_pos].strip()
            after_org = text_clean[org_match_pos:].strip()
            before_words = re.sub(r'[^A-Za-z\s]', '', before_org).split()
            # Only split if before part looks like a person name (2+ words, not org-like)
            before_has_org = any(kw.lower() in before_org.lower() for kw in ORG_KEYWORDS)
            if (2 <= len(before_words) <= 4
                    and not before_has_org
                    and all(w[0].isupper() for w in before_words if w)):
                name_candidates.append(before_org)
                company_candidates.append(after_org)
                continue

        if is_title and is_org:
            # Both title and org keywords found — try to split or prefer title
            title_candidates.append(text_clean)
        elif is_title:
            title_candidates.append(text_clean)
        elif is_org:
            company_candidates.append(text_clean)
        else:
            name_candidates.append(text_clean)

    # Assign name: first candidate that looks like a person name (2-5 capitalized words)
    for nc in name_candidates:
        cleaned = clean_name(nc)
        cleaned = re.sub(r'[^A-Za-z\s\-\',.]', '', cleaned).strip()
        words = cleaned.split()
        if 1 <= len(words) <= 5 and all(
            w[0].isupper() or w.lower() in ('de', 'von', 'van', 'al', 'el', 'of')
            for w in words if w
        ):
            name = cleaned
            break

    if not name and name_candidates:
        name = clean_name(name_candidates[0])

    # If still no name, check title candidates (sometimes name+title on same line)
    if not name and title_candidates:
        for tc in title_candidates:
            parts = re.split(r'\s*[-–—]\s*', tc, 1)
            if len(parts) == 2:
                name = parts[0].strip()
                title = parts[1].strip()
                title_candidates.remove(tc)
                break

    # Fallback: infer name from email if not detected
    # e.g. "omar.nagi@company.com" → "Omar Nagi"
    if not name and emails:
        for email in emails:
            local_part = email.split('@')[0]
            # Try splitting by dots, underscores, dashes
            parts = re.split(r'[._\-]', local_part)
            if len(parts) >= 2:
                candidate = ' '.join(p.capitalize() for p in parts if len(p) > 1)
                if 2 <= len(candidate.split()) <= 3:
                    name = candidate
                    break
            # Handle concatenated names (e.g. "omarnagi" → "Omar Nagi")
            elif len(parts) == 1 and local_part.isalpha() and 5 <= len(local_part) <= 20:
                # Try the most balanced 2-part split (closest to midpoint)
                mid = len(local_part) // 2
                best_split = None
                best_diff = len(local_part)
                for sp in range(3, len(local_part) - 2):
                    first, second = local_part[:sp], local_part[sp:]
                    if len(first) >= 3 and len(second) >= 3:
                        diff = abs(len(first) - len(second))
                        if diff < best_diff:
                            best_diff = diff
                            best_split = f"{first.capitalize()} {second.capitalize()}"
                if best_split:
                    name = best_split
                    break

    # Merge consecutive name candidates (handles multi-line names like "Safarzoda Manuchehr\nBakhodur")
    if name and name_candidates:
        name_idx = next((i for i, nc in enumerate(name_candidates) if clean_name(nc).startswith(name.split()[0])), -1)
        if name_idx >= 0 and name_idx + 1 < len(name_candidates):
            next_candidate = clean_name(name_candidates[name_idx + 1])
            next_words = re.sub(r'[^A-Za-z\s]', '', next_candidate).split()
            if 1 <= len(next_words) <= 2 and all(w[0].isupper() for w in next_words if w):
                name = name + ' ' + next_candidate

    title = ' | '.join(title_candidates) if title_candidates else title
    company = ' | '.join(company_candidates) if company_candidates else company

    # Clean company: strip non-org junk before the first org keyword
    # e.g. "Omar 81١ INFINITY POWER" → "INFINITY POWER"
    if company:
        cleaned_parts = []
        for part in company.split(' | '):
            first_org_pos = -1
            for kw in ORG_KEYWORDS:
                pos = part.lower().find(kw.lower())
                if pos >= 0 and (first_org_pos < 0 or pos < first_org_pos):
                    first_org_pos = pos
            if first_org_pos > 0:
                prefix = part[:first_org_pos].strip()
                prefix_alpha = re.sub(r'[^A-Za-z\s]', '', prefix).strip()
                # If prefix has no org keywords and is short junk, strip it
                has_org = any(k.lower() in prefix.lower() for k in ORG_KEYWORDS)
                if not has_org and len(prefix_alpha.split()) <= 2:
                    part = part[first_org_pos:].strip()
            cleaned_parts.append(part)
        company = ' | '.join(cleaned_parts)

    return {
        'Name': clean_name(name),
        'Title': title,
        'Company': company,
        'Email': ' ; '.join(emails),
        'Phone': ' ; '.join(phones),
        'Address': ', '.join(address_parts),
        'Website': ' ; '.join(websites),
    }


# ---------------------------------------------------------------------------
# PDF processing
# ---------------------------------------------------------------------------

def process_pdf(pdf_path, dpi=300, on_progress=None, save_images_dir=None):
    """Process all pages of a PDF, returning list of extracted card data.

    Args:
        pdf_path: Path to the PDF file.
        dpi: Render resolution.
        on_progress: Optional callback(page_num, total, name) for progress updates.
        save_images_dir: Optional directory path to save page images as JPEGs.
    """
    doc = fitz.open(pdf_path)
    total = len(doc)
    results = []

    for page_num in range(total):
        page = doc[page_num]
        pix = page.get_pixmap(dpi=dpi)

        img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)

        # Save page image if directory provided
        if save_images_dir:
            img_path = Path(save_images_dir) / f"page_{page_num + 1}.jpg"
            img.save(str(img_path), "JPEG", quality=85)

        print(f"  Processing page {page_num + 1}/{total}...", end=' ')

        # QR code scan (structured data, high accuracy)
        qr_data = read_qr_codes(img)

        # OCR scan (multi-pass with per-field merging)
        ocr_fields = ocr_multipass(img)

        # Merge: QR data wins, OCR fills gaps
        fields = {}
        for col in ['Name', 'Title', 'Company', 'Email', 'Phone', 'Address', 'Website']:
            qr_val = qr_data.get(col, '').strip()
            ocr_val = ocr_fields.get(col, '').strip()
            if qr_val and ocr_val:
                # For list fields (email, phone), merge unique values
                if col in ('Email', 'Phone'):
                    all_vals = [v.strip() for v in (qr_val + ' ; ' + ocr_val).split(';')]
                    seen = []
                    for v in all_vals:
                        v = v.strip()
                        if v and v not in seen:
                            seen.append(v)
                    fields[col] = ' ; '.join(seen)
                else:
                    fields[col] = qr_val  # QR takes priority
            else:
                fields[col] = qr_val or ocr_val

        fields['Page'] = page_num + 1
        results.append(fields)

        name = fields['Name'] or '(name not detected)'
        qr_tag = ' [QR]' if qr_data else ''
        print(f"OK - {name}{qr_tag}")

        if on_progress:
            on_progress(page_num + 1, total, name)

    doc.close()
    return results


# ---------------------------------------------------------------------------
# Excel export
# ---------------------------------------------------------------------------

COLUMNS = ['Page', 'Name', 'Title', 'Company',
           'Email', 'Phone', 'Address', 'Website']


def export_to_excel(results, output_path):
    """Export extracted business card data to a formatted Excel file."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Business Cards"

    # Header style
    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin'),
    )

    # Write headers
    for col_idx, col_name in enumerate(COLUMNS, 1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = thin_border

    # Write data
    cell_align = Alignment(vertical="top", wrap_text=True)
    for row_idx, card in enumerate(results, 2):
        for col_idx, col_name in enumerate(COLUMNS, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=card.get(col_name, ''))
            cell.alignment = cell_align
            cell.border = thin_border

    # Auto-adjust column widths
    col_widths = {
        'Page': 6, 'Name': 28, 'Title': 32, 'Company': 35,
        'Email': 35, 'Phone': 28, 'Address': 42, 'Website': 28,
    }
    for col_idx, col_name in enumerate(COLUMNS, 1):
        ws.column_dimensions[chr(64 + col_idx) if col_idx <= 26
                             else 'A' + chr(64 + col_idx - 26)].width = col_widths.get(col_name, 20)

    # Freeze header row
    ws.freeze_panes = "A2"

    wb.save(output_path)
    return output_path


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    if len(sys.argv) < 2:
        print("Usage: python scan_cards.py <input.pdf> [output.xlsx]")
        print("\nScans business cards from a PDF and exports to Excel.")
        sys.exit(1)

    pdf_path = Path(sys.argv[1])
    if not pdf_path.exists():
        print(f"Error: File not found: {pdf_path}")
        sys.exit(1)

    output_path = Path(sys.argv[2]) if len(sys.argv) > 2 else pdf_path.with_suffix('.xlsx')

    print(f"Business Card Scanner")
    print(f"{'=' * 50}")
    print(f"Input:  {pdf_path}")
    print(f"Output: {output_path}")
    print()

    print("Scanning pages...")
    results = process_pdf(str(pdf_path))

    print()
    print(f"Exporting {len(results)} cards to Excel...")
    export_to_excel(results, str(output_path))

    print(f"\nDone! Output saved to: {output_path}")

    # Print summary
    print(f"\n{'=' * 50}")
    print("Summary:")
    for card in results:
        name = card['Name'] or '(unknown)'
        email = card['Email'] or '-'
        phone = card['Phone'] or '-'
        print(f"  Page {card['Page']}: {name} | {email} | {phone}")


if __name__ == '__main__':
    main()
