# 📊 PDF to Excel Studio

A Streamlit web app that converts **any PDF** into a clean, formatted Excel workbook.
It detects what each page contains and extracts it the right way:

| Page type | Examples | Output sheet |
|---|---|---|
| **Table** | fee lists, mark sheets, ledgers | `Tables` – multi-page tables merged, repeated headers removed |
| **Form** (`Label : Value`) | transfer certificates, admission forms | `Form_Data` – one row per record, one column per label |
| **Text** | notices, letters | `Raw_Text` – every line, nothing lost |

## Features
- Auto-detects page type (or force Table / Form / Text mode)
- Batch upload – download all results as a ZIP or one combined workbook
- Search and column filter in the preview, CSV export of any view
- Keeps leading zeros in IDs (`0101`), converts amounts like `1,510` to numbers
- Handles mixed Hindi (Krutidev) + English labels

## Run locally
```bash
pip install -r requirements.txt
streamlit run app.py
```

## Command-line use (no UI)
```bash
python pdf_to_excel_universal.py file.pdf
python pdf_to_excel_universal.py folder_with_pdfs
python pdf_to_excel_universal.py file.pdf --mode table
```

## Tech stack
Python · pdfplumber · pandas · openpyxl · Streamlit

## Limitations
Scanned PDFs (images) have no text layer and need OCR, which is not included yet.
