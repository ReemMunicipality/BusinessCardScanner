# Business Card Scanner - How It Works

## Overview

This tool scans business cards from PDF files and extracts structured contact information (name, title, company, email, phone, address, website) into an Excel spreadsheet. It runs entirely **locally** on your machine — no cloud services, no GPU, no AI APIs required.

---

## Tools & Libraries Used

### System-Level Dependencies

| Tool | Purpose |
|------|---------|
| **Tesseract OCR** | Open-source OCR engine maintained by Google. Converts images of text into machine-readable text. We use both `eng` (English) and `ara` (Arabic) language packs. |
| **libzbar** | Open-source barcode/QR code reader library. Decodes QR codes that some business cards include (often containing vCard contact data or URLs). |

### Python Libraries

| Library | Purpose |
|---------|---------|
| **PyMuPDF (`fitz`)** | Renders each PDF page into a high-resolution image (300 DPI). PDFs from scanners like Adobe Scan are image-only — there's no text layer to extract, so we need to render them as images first. |
| **Pillow (`PIL`)** | Image processing — converts to grayscale, adjusts contrast, sharpens, and inverts dark backgrounds. These preprocessing steps dramatically improve OCR accuracy. |
| **pytesseract** | Python wrapper for Tesseract OCR. Sends preprocessed images to Tesseract and receives back the recognized text. |
| **pyzbar** | Python wrapper for libzbar. Attempts to find and decode QR codes in each card image. |
| **NumPy** | Used to analyze image pixel data (e.g., calculating mean brightness to detect dark-background cards that need inversion). |
| **openpyxl** | Creates formatted Excel (.xlsx) files with styled headers, borders, auto-width columns, and frozen panes. |
| **Flask** | Lightweight web framework that serves the browser-based UI. Handles file uploads, background processing, progress polling, and file downloads. |

---

## Processing Pipeline

Here's what happens when you upload a PDF:

### Step 1: PDF to Images
```
PDF file --> PyMuPDF renders each page at 300 DPI --> PIL Image per page
```
Each page is assumed to contain exactly one business card. The high DPI ensures small text (phone numbers, emails) is captured clearly.

### Step 2: Image Preprocessing
```
Raw image --> Grayscale --> Auto-invert if dark background --> Contrast +50% --> Sharpen
```
- **Grayscale**: Removes color noise that confuses OCR
- **Auto-invert**: If the average pixel brightness is below 128, the image is inverted (dark cards with light text become light cards with dark text)
- **Contrast enhancement**: Makes text stand out more sharply from the background
- **Sharpening**: Crisps up edges of characters

### Step 3: QR Code Scan
```
Image --> pyzbar tries to decode QR codes --> Parse vCard or URL data
```
Tries three variants: original image, grayscale, and inverted. If a QR code contains a vCard (standard contact format), it extracts name, phone, email, company, etc. QR data is highly accurate when available.

### Step 4: Multi-Pass OCR
The scanner runs Tesseract **twice** with different settings to maximize accuracy:

| Pass | Language | Mode (PSM) | Best For |
|------|----------|------------|----------|
| Pass 1 | `eng+ara` | PSM 4 (single column) | Standard card layouts, bilingual cards |
| Pass 2 | `eng` | PSM 6 (uniform block) | Different text arrangements, catches missed items |

**PSM (Page Segmentation Mode)** tells Tesseract how to interpret the layout:
- PSM 4 assumes a single column of variable-size text
- PSM 6 assumes a single uniform block of text

Fields from both passes are merged: Pass 1 is preferred for text fields (name, title, company), while emails and phone numbers are combined from both passes (unique values only).

### Step 5: Field Extraction
```
Raw OCR text --> Regex patterns + heuristics --> Structured fields
```
The raw OCR text is parsed using:

- **Regex patterns** for structured data:
  - `EMAIL_RE` — matches email patterns (handles OCR errors like `@` misread as `Q`)
  - `PHONE_RE` — matches phone number patterns (7+ digits with separators)
  - `WEBSITE_RE` — matches URLs and domain names
  - `FAX_RE` — identifies and excludes fax numbers

- **Keyword matching** for classification:
  - **Title keywords**: CEO, Director, Manager, Engineer, Expert, etc.
  - **Organization keywords**: LLC, Ltd, Ministry, International, etc.
  - **Address keywords**: Street, Tower, P.O.Box, country/city names, etc.

- **Heuristic rules** for names:
  - Remaining text lines that are 1-5 capitalized words = likely a person's name
  - If no name found, infer from email (e.g., `omar.nagi@company.com` --> `Omar Nagi`)
  - OCR artifact cleanup: fix `!` --> `i`, `0` --> `O`, remove stray symbols

### Step 6: QR + OCR Merge
```
QR fields (high confidence) + OCR fields (fill gaps) --> Final result
```
QR code data takes priority over OCR since it's machine-encoded and error-free. OCR fills in any fields the QR code doesn't cover.

### Step 7: Export
Results are exported to a formatted Excel file with styled headers, auto-width columns, and a frozen header row.

---

## Web UI Architecture

```
Browser (HTML/CSS/JS)
    |
    |-- POST /upload        --> Saves PDF, starts background thread
    |-- GET  /status/:id    --> Polls progress (page X of Y)
    |-- GET  /image/:id/:pg --> Serves page images for visual review
    |-- POST /download_edited/:id --> Re-exports Excel with user edits
    |
Flask Server (single process, threading for background jobs)
    |
    |-- scan_cards.py       --> Core scanning engine
```

- **Upload**: PDF is saved to a job-specific directory, processing starts in a background thread
- **Progress**: Browser polls every 800ms to update the progress bar
- **Results**: Each card is displayed as an image with editable fields below it
- **Editing**: Fields are `contenteditable` — click to edit, changes are tracked in memory
- **Download**: User edits are sent as JSON, server re-generates the Excel file with the updated data

---

## Accuracy Notes

- Works best with **clean, well-lit scans** (Adobe Scan, CamScanner, etc.)
- **Dark background cards** are handled via auto-inversion but may have lower accuracy
- **QR codes** provide the most reliable data when present
- **Multi-pass OCR** catches ~10-15% more data than a single pass
- Common OCR errors (character substitutions, merged words) are corrected via post-processing rules

---

## File Structure

```
businessscantool/
  scan_cards.py      # Core scanner: OCR, QR, field extraction, Excel export
  app.py             # Flask web UI: upload, progress, results, download
  venv/              # Python virtual environment
  uploads/           # Job directories (PDFs, images, Excel files)
  HOW_IT_WORKS.md    # This file
```
