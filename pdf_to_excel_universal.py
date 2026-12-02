"""
UNIVERSAL PDF -> EXCEL CONVERTER
================================
Give it any PDF; the script detects what kind of content each page has:

  1) TABLE page   -> the page contains a ruled table (fee list, marks list, ledger)
                     => "Tables" sheet, column-wise data
  2) FORM page    -> "Label : Value" style data (TC, admission form, certificate)
                     => "Form_Data" sheet, one row per record, one column per label
  3) TEXT page    -> plain running text (letter, notice)
                     => "Raw_Text" sheet, line by line

The "Raw_Text" sheet is always created so that no data is ever lost.

Install (once):
    pip install pdfplumber pandas openpyxl

Usage:
    python pdf_to_excel_universal.py  file.pdf
    python pdf_to_excel_universal.py  file.pdf  output.xlsx
    python pdf_to_excel_universal.py  folder_with_pdfs             (one Excel per PDF)
    python pdf_to_excel_universal.py  file.pdf  --mode table       (force a type: auto/table/form/text)

Note: Scanned PDFs (photos/scans) contain no text layer - they need OCR.
      Such pages are reported in "Raw_Text" as "[NO TEXT - scanned page? OCR required]".
"""

import os
import re
import sys
import argparse
import pdfplumber
import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment


# ------------------------------------------------------------------
# Small helper functions
# ------------------------------------------------------------------
def clean(value):
    """Turn None into '', and collapse new lines / extra spaces."""
    if value is None:
        return ""
    return " ".join(str(value).split())


def to_number_if_possible(value):
    """'1250' / '1,250.50' -> number. Values with a leading zero (e.g. '0123') stay as text."""
    v = value.replace(",", "") if isinstance(value, str) else value
    if isinstance(v, str) and re.fullmatch(r"-?\d+(\.\d+)?", v) and len(v) <= 15:
        if v.startswith("0") and len(v) > 1 and not v.startswith("0."):
            return value            # leading zero -> it's an ID/code, keep as text
        return float(v) if "." in v else int(v)
    return value


# ------------------------------------------------------------------
# 1) TABLE pages
# ------------------------------------------------------------------
def get_tables(page):
    """Return all tables on a page (each table = list of rows)."""
    good = []
    for table in page.extract_tables():
        rows = [[clean(c) for c in row] for row in table]
        rows = [r for r in rows if any(r)]                 # drop fully empty rows
        if len(rows) >= 2 and max(len(r) for r in rows) >= 2:
            good.append(rows)
    return good


def tables_to_dataframe(all_tables):
    """
    Combine all tables into one DataFrame.
    If the same header repeats on the next page, skip it (multi-page table).
    """
    frames = []
    header = None
    for page_no, rows in all_tables:
        first = rows[0]
        if header is not None and len(first) == len(header) and first == header:
            body = rows[1:]                                # repeated header -> drop it
        elif header is not None and len(first) == len(header) and not looks_like_header(first):
            body = rows                                    # continuation of previous table
        else:
            header = make_unique(first)                    # a new table
            body = rows[1:]
        if body:
            df = pd.DataFrame(body, columns=header)
            df.insert(0, "page_no", page_no)
            frames.append(df)
    if not frames:
        return pd.DataFrame()
    return pd.concat(frames, ignore_index=True)


def looks_like_header(row):
    """Headers rarely contain pure numbers; a row with numbers is treated as data."""
    numbers = sum(1 for c in row if re.fullmatch(r"[\d,./-]+", c or ""))
    return numbers == 0


def make_unique(names):
    """Fix blank / duplicate column names: '', 'Amount', 'Amount' -> col_1, Amount, Amount_2"""
    result, seen = [], {}
    for i, n in enumerate(names, start=1):
        n = n or f"col_{i}"
        if n in seen:
            seen[n] += 1
            n = f"{n}_{seen[n]}"
        else:
            seen[n] = 1
        result.append(n)
    return result


# ------------------------------------------------------------------
# 2) FORM pages  ("Label : Value")
# ------------------------------------------------------------------
KV_PATTERN = re.compile(r"^(?P<key>[^:]{2,160}?)\s*:\s*(?P<value>.*)$")

# "XYZ No. 123" fields hidden in the middle of a line (S.R. No. 130, Admission No 130, Roll No. 12)
INLINE_NO = re.compile(r"\b([A-Z][A-Za-z\.]*(?:\s+[A-Za-z\.]+){0,3}?\s+No\.?)\s*[:\-]?\s*(\d[\w\-/]*)")


def clean_key(key):
    """
    Clean up a label:
      '1- fo|kFkhZ dk uke/ Name of the Pupil'           ->  'Name of the Pupil'
      'Whether the pupil belongs to SC/ST/OBC Category' ->  (unchanged, not cut)
      '4. Nationality'                                  ->  'Nationality'
    For mixed Hindi (Krutidev font) + English labels, split on '/' and keep everything
    from the first piece that starts with an English capital letter.
    """
    key = re.sub(r"^\s*\d+\s*[\.\-\)]\s*", "", key)          # remove leading numbering
    parts = key.split("/")
    for i, part in enumerate(parts):
        p = re.sub(r"^\s*\d+\s*[\.\-\)]\s*", "", part).strip()
        if re.match(r"[A-Z]", p):                              # A-Z only (English capital)
            key = "/".join([p] + parts[i + 1:])
            break
    return clean(key)


def is_valid_key(key):
    return (re.search(r"[A-Za-z]{2,}", key) and not re.search(r"\d", key)
            and not key.lower().startswith(("http", "www")))


def is_caps_continuation(line):
    """A line like 'ENGLISH CORE, MATHEMATICS, PHYSICAL' - a wrapped piece of some value."""
    s = line.strip()
    return ":" not in s and "," in s and re.fullmatch(r"[A-Z0-9 ,.&()\-]+", s) is not None


def get_key_values(text):
    """Extract (label, value) pairs from text."""
    pairs = []
    lines = [l.strip() for l in text.splitlines()]
    pending_prefix = ""                       # part of a value that appeared before its label
    for idx, line in enumerate(lines):
        # (a) wrapped value (comma-separated CAPS line) - attach to next or previous field
        if is_caps_continuation(line):
            next_line = lines[idx + 1] if idx + 1 < len(lines) else ""
            if KV_PATTERN.match(next_line):
                pending_prefix = line
            elif pairs:
                k, v = pairs[-1]
                pairs[-1] = (k, clean(v + " " + line))
            continue

        left, sep, value = line.partition(":")

        # (b) "XYZ No. 123" fields in the middle of the line
        for m in INLINE_NO.finditer(left):
            pairs.append((clean(m.group(1)), m.group(2)))
        left = INLINE_NO.sub(" ", left)

        # (c) normal "Label : Value"
        if sep and KV_PATTERN.match(line):
            key = clean_key(left)
            if is_valid_key(key):
                pairs.append((key, clean(pending_prefix + " " + value)))
        pending_prefix = ""
    return pairs


def pairs_to_records(pairs, page_no):
    """
    Split pairs into records. When a label repeats, a new record has started.
    (This also handles 2-3 forms printed on a single page.)
    """
    records, current = [], {}
    for key, value in pairs:
        if key in current:
            records.append(current)
            current = {}
        current[key] = value
    if current:
        records.append(current)
    for r in records:
        r["page_no"] = page_no
    return records


# ------------------------------------------------------------------
# Detect the page type
# ------------------------------------------------------------------
def detect_page_type(page, text, forced_mode):
    if forced_mode != "auto":
        return forced_mode
    if not text.strip():
        return "empty"
    if get_tables(page):
        return "table"
    if len(get_key_values(text)) >= 3:
        return "form"
    return "text"


# ------------------------------------------------------------------
# Make the Excel look good (bold header, column widths, frozen header row)
# ------------------------------------------------------------------
def format_sheet(ws):
    header_fill = PatternFill("solid", start_color="DDEBF7")
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = header_fill
        cell.alignment = Alignment(wrap_text=True, vertical="top")
    for col in ws.columns:
        width = max(len(str(c.value)) if c.value is not None else 0 for c in col)
        ws.column_dimensions[col[0].column_letter].width = min(max(width + 2, 8), 60)
    ws.freeze_panes = "A2"


# ------------------------------------------------------------------
# Main work: one PDF -> one Excel
# ------------------------------------------------------------------
def extract_sheets(pdf_path, mode="auto"):
    """Read a PDF and return {sheet_name: DataFrame}. The Streamlit app uses this too.
    pdf_path can be a file path or a file-like object (e.g. BytesIO)."""
    all_tables, form_records, raw_lines, summary = [], [], [], []

    with pdfplumber.open(pdf_path) as pdf:
        for page_no, page in enumerate(pdf.pages, start=1):
            text = page.extract_text() or ""
            ptype = detect_page_type(page, text, mode)
            summary.append({"page_no": page_no, "detected_type": ptype})

            if ptype == "table":
                for t in get_tables(page):
                    all_tables.append((page_no, t))
            elif ptype == "form":
                form_records.extend(pairs_to_records(get_key_values(text), page_no))

            # Always keep the raw text
            if text.strip():
                for line_no, line in enumerate(text.splitlines(), start=1):
                    raw_lines.append({"page_no": page_no, "line_no": line_no, "text": line})
            else:
                raw_lines.append({"page_no": page_no, "line_no": 1,
                                  "text": "[NO TEXT - scanned page? OCR required]"})

    sheets = {}
    tables_df = tables_to_dataframe(all_tables)
    if not tables_df.empty:
        sheets["Tables"] = tables_df.map(to_number_if_possible)

    if form_records:
        form_df = pd.DataFrame(form_records).fillna("")
        # Keep columns in PDF order (as in the first record), page_no first
        cols = ["page_no"] + [c for c in form_df.columns if c != "page_no"]
        sheets["Form_Data"] = form_df[cols]

    sheets["Raw_Text"] = pd.DataFrame(raw_lines)
    sheets["Summary"] = pd.DataFrame(summary)
    return sheets


def write_excel(sheets, excel_path_or_buffer):
    """Write sheets to a formatted Excel file (accepts a file path or a BytesIO)."""
    with pd.ExcelWriter(excel_path_or_buffer, engine="openpyxl") as writer:
        for name, df in sheets.items():
            df.to_excel(writer, sheet_name=name[:31], index=False)
            format_sheet(writer.sheets[name[:31]])


def convert_pdf(pdf_path, excel_path, mode="auto"):
    sheets = extract_sheets(pdf_path, mode)
    write_excel(sheets, excel_path)

    # Console report
    counts = sheets["Summary"]["detected_type"].value_counts().to_dict()
    print(f"\n{os.path.basename(pdf_path)}  ->  {excel_path}")
    print(f"   Page types: {counts}")
    for name, df in sheets.items():
        print(f"   Sheet '{name}': {len(df)} rows, {len(df.columns)} columns")


def main():
    parser = argparse.ArgumentParser(description="Convert any PDF to Excel")
    parser.add_argument("input", help="A PDF file or a folder containing PDFs")
    parser.add_argument("output", nargs="?", help="Output .xlsx (optional)")
    parser.add_argument("--mode", default="auto", choices=["auto", "table", "form", "text"],
                        help="Force a page type (default: auto)")
    args = parser.parse_args()

    if os.path.isdir(args.input):
        pdfs = [os.path.join(args.input, f) for f in sorted(os.listdir(args.input))
                if f.lower().endswith(".pdf")]
        if not pdfs:
            print("No PDF files found in this folder.")
            sys.exit(1)
        for p in pdfs:
            convert_pdf(p, p[:-4] + ".xlsx", args.mode)
    else:
        out = args.output or os.path.splitext(args.input)[0] + ".xlsx"
        convert_pdf(args.input, out, args.mode)


if __name__ == "__main__":
    main()
