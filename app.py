"""
PDF -> EXCEL  |  Streamlit App
==============================
Keep this file in the SAME folder as pdf_to_excel_universal.py.

Install (once):
    pip install "streamlit>=1.50" pdfplumber pandas openpyxl

Folder layout:
    app.py
    pdf_to_excel_universal.py
    .streamlit/config.toml      (blue theme + 500 MB upload limit)

Run:
    streamlit run app.py
The app opens automatically in your browser (http://localhost:8501).
"""

import io
import time
import zipfile

import pandas as pd
import streamlit as st

from pdf_to_excel_universal import extract_sheets, write_excel


# ==================================================================
# Page config + styling
# ==================================================================
st.set_page_config(page_title="PDF to Excel Studio", page_icon="📊", layout="wide")

TYPE_STYLE = {          # colour + label for each detected page type
    "table": ("#2563eb", "Table"),
    "form":  ("#16a34a", "Form"),
    "text":  ("#9333ea", "Text"),
    "empty": ("#dc2626", "Scanned / empty"),
}

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');
html, body, [class*="css"], .stMarkdown, .stButton button { font-family: 'Inter', sans-serif; }
#MainMenu, footer { visibility: hidden; }
.block-container { padding-top: 1.6rem; padding-bottom: 3rem; max-width: 1400px; }

/* Hero banner */
.hero {
  background: linear-gradient(120deg, #0f172a 0%, #1e3a8a 55%, #2563eb 100%);
  border-radius: 20px; padding: 30px 36px; color: #fff; margin-bottom: 22px;
  box-shadow: 0 12px 32px rgba(30,58,138,.25);
}
.hero h1 { margin: 0; font-size: 2.1rem; font-weight: 800; letter-spacing: -.02em; color: #fff; }
.hero p  { margin: 8px 0 0; opacity: .85; font-size: 1.02rem; }
.hero .chips { margin-top: 16px; display: flex; gap: 8px; flex-wrap: wrap; }
.hero .chip  { background: rgba(255,255,255,.14); border: 1px solid rgba(255,255,255,.25);
               padding: 4px 12px; border-radius: 999px; font-size: .82rem; }

/* Feature cards (empty state) */
.feature { border: 1px solid rgba(128,128,128,.22); border-radius: 16px; padding: 22px;
           height: 100%; background: rgba(128,128,128,.04); }
.feature .icon { font-size: 1.8rem; }
.feature h4 { margin: 8px 0 6px; font-size: 1.05rem; }
.feature p  { margin: 0; opacity: .75; font-size: .92rem; line-height: 1.5; }
.step { display: flex; gap: 12px; align-items: flex-start; margin-bottom: 10px; }
.step .num { background: #2563eb; color: #fff; border-radius: 50%; min-width: 26px; height: 26px;
             display: flex; align-items: center; justify-content: center; font-weight: 700; font-size: .85rem; }

/* KPI cards */
.kpi { border: 1px solid rgba(128,128,128,.22); border-radius: 14px; padding: 14px 18px;
       background: rgba(128,128,128,.04); }
.kpi .label { font-size: .78rem; text-transform: uppercase; letter-spacing: .06em; opacity: .65; }
.kpi .value { font-size: 1.7rem; font-weight: 800; margin-top: 2px; }

/* Page-type pills + page strip */
.pill { display: inline-block; padding: 3px 11px; border-radius: 999px; font-size: .78rem;
        font-weight: 600; color: #fff; margin-right: 6px; }
.strip { display: flex; gap: 3px; flex-wrap: wrap; margin: 6px 0 4px; }
.strip .pg { width: 26px; height: 26px; border-radius: 6px; color: #fff; font-size: .7rem;
             display: flex; align-items: center; justify-content: center; font-weight: 600; }
.file-title { font-size: 1.15rem; font-weight: 700; }
.muted { opacity: .65; font-size: .88rem; }

/* Uploader + buttons */
[data-testid="stFileUploaderDropzone"] { border: 2px dashed #2563eb55; border-radius: 16px;
                                         background: #2563eb08; padding: 28px; }
.stDownloadButton button, .stButton button { border-radius: 10px; font-weight: 600; }
</style>
""", unsafe_allow_html=True)


# ==================================================================
# Cached processing
# ==================================================================
@st.cache_data(show_spinner=False)
def extract(file_bytes, mode):
    """PDF bytes -> {sheet_name: DataFrame}. Cached so re-runs are instant."""
    start = time.time()
    sheets = extract_sheets(io.BytesIO(file_bytes), mode)
    return sheets, time.time() - start


def to_excel_bytes(sheets):
    buffer = io.BytesIO()
    write_excel(sheets, buffer)
    return buffer.getvalue()


def kpi(col, label, value):
    col.markdown(f'<div class="kpi"><div class="label">{label}</div>'
                 f'<div class="value">{value}</div></div>', unsafe_allow_html=True)


def pills_html(counts):
    return "".join(
        f'<span class="pill" style="background:{TYPE_STYLE[t][0]}">{TYPE_STYLE[t][1]} · {n}</span>'
        for t, n in counts.items() if n
    )


def page_strip_html(summary):
    cells = "".join(
        f'<div class="pg" title="Page {r.page_no}: {TYPE_STYLE[r.detected_type][1]}" '
        f'style="background:{TYPE_STYLE[r.detected_type][0]}">{r.page_no}</div>'
        for r in summary.itertuples()
    )
    return f'<div class="strip">{cells}</div>'


def human_size(n):
    return f"{n/1024:.0f} KB" if n < 1024 * 1024 else f"{n/1024/1024:.1f} MB"


# ==================================================================
# Sidebar
# ==================================================================
with st.sidebar:
    st.markdown("## 📊 PDF to Excel Studio")
    st.caption("Turn tables, forms and certificates into clean spreadsheets.")
    st.divider()

    st.markdown("**Detection mode**")
    mode_label = st.segmented_control(
        "Detection mode", ["Auto", "Table", "Form", "Text"],
        default="Auto", label_visibility="collapsed",
    ) or "Auto"
    mode = mode_label.lower()
    st.caption({
        "auto":  "Detects the type of every page automatically.",
        "table": "Treat every page as a ruled table.",
        "form":  "Treat every page as 'Label : Value' records (TC, forms).",
        "text":  "Only extract raw text, line by line.",
    }[mode])

    st.divider()
    st.markdown("**Output options**")
    include_raw = st.toggle("Include Raw_Text sheet", value=True,
                            help="Full page text, line by line - useful for checking.")
    include_summary = st.toggle("Include Summary sheet", value=True,
                                help="Which type was detected for each page.")
    preview_rows = st.slider("Preview rows", 10, 500, 100, step=10)

    st.divider()
    with st.expander("ℹ️ What do the sheets mean?"):
        st.markdown(
            "- **Tables** – data from ruled tables, merged across pages\n"
            "- **Form_Data** – one row per record, one column per label\n"
            "- **Raw_Text** – every line of text, nothing lost\n"
            "- **Summary** – detected type of each page"
        )
    with st.expander("⚠️ Limitations"):
        st.markdown(
            "- **Scanned PDFs** have no text layer and need OCR.\n"
            "- Tables **without grid lines** may be read as text – try *Table* mode.\n"
            "- Password-protected PDFs must be unlocked first."
        )


# ==================================================================
# Hero
# ==================================================================
st.markdown("""
<div class="hero">
  <h1>📊 PDF → Excel Studio</h1>
  <p>Upload any PDF – fee reports, mark sheets, transfer certificates, ledgers – and get a clean, formatted Excel in seconds.</p>
  <div class="chips">
    <span class="chip">🔍 Auto-detects page type</span>
    <span class="chip">📑 Multi-page tables merged</span>
    <span class="chip">📦 Batch upload + ZIP</span>
    <span class="chip">🧩 Combined workbook</span>
  </div>
</div>
""", unsafe_allow_html=True)

files = st.file_uploader("Drop your PDF files here", type=["pdf"],
                         accept_multiple_files=True, label_visibility="collapsed")


# ==================================================================
# Empty state
# ==================================================================
if not files:
    c1, c2, c3 = st.columns(3)
    for col, icon, title, text in [
        (c1, "📋", "Tables", "Fee lists, mark sheets, ledgers. Tables spanning several pages are "
                            "merged into one sheet and repeated headers are removed."),
        (c2, "📝", "Forms & certificates", "Transfer certificates, admission forms. Every "
                            "'Label : Value' becomes a column – one row per student."),
        (c3, "📄", "Plain text", "Notices and letters are captured line by line, so nothing "
                            "in the PDF is ever lost."),
    ]:
        col.markdown(f'<div class="feature"><div class="icon">{icon}</div>'
                     f'<h4>{title}</h4><p>{text}</p></div>', unsafe_allow_html=True)

    st.write("")
    st.markdown("#### How it works")
    st.markdown("""
<div class="step"><div class="num">1</div><div>Drop one or more PDFs in the box above.</div></div>
<div class="step"><div class="num">2</div><div>Review the detected data in the preview – search and filter columns.</div></div>
<div class="step"><div class="num">3</div><div>Download each Excel, all of them as a ZIP, or one combined workbook.</div></div>
""", unsafe_allow_html=True)
    st.stop()


# ==================================================================
# Process all files
# ==================================================================
results, errors = [], []
progress = st.progress(0.0, text="Starting...")
for i, f in enumerate(files, start=1):
    progress.progress((i - 1) / len(files), text=f"Processing {f.name} ({i}/{len(files)})")
    try:
        sheets, seconds = extract(f.getvalue(), mode)
        results.append({"name": f.name, "size": f.size, "sheets": sheets, "seconds": seconds})
    except Exception as e:
        errors.append((f.name, str(e)))
progress.empty()

for name, err in errors:
    st.error(f"❌ **{name}** could not be converted: {err}")
if not results:
    st.stop()


def output_sheets(sheets):
    """Apply the sidebar output options."""
    out = dict(sheets)
    if not include_raw:
        out.pop("Raw_Text", None)
    if not include_summary:
        out.pop("Summary", None)
    if not out:                                   # never write an empty workbook
        out["Summary"] = sheets["Summary"]
    return out


# ==================================================================
# Overview + bulk downloads
# ==================================================================
total_pages = sum(len(r["sheets"]["Summary"]) for r in results)
total_records = sum(len(r["sheets"].get("Form_Data", [])) + len(r["sheets"].get("Tables", []))
                    for r in results)
total_time = sum(r["seconds"] for r in results)

k1, k2, k3, k4 = st.columns(4)
kpi(k1, "Files", len(results))
kpi(k2, "Pages", total_pages)
kpi(k3, "Rows extracted", f"{total_records:,}")
kpi(k4, "Time taken", f"{total_time:.1f}s")
st.write("")

if len(results) > 1:
    with st.container(border=True):
        st.markdown("##### 📦 Download everything")
        b1, b2 = st.columns(2)

        # ZIP of individual workbooks
        zip_buf = io.BytesIO()
        with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as z:
            for r in results:
                z.writestr(r["name"].rsplit(".", 1)[0] + ".xlsx", to_excel_bytes(output_sheets(r["sheets"])))
        b1.download_button(f"⬇️ All {len(results)} Excel files (ZIP)", zip_buf.getvalue(),
                           "pdf_to_excel_output.zip", "application/zip",
                           type="primary", width="stretch")

        # One combined workbook: same sheets stacked, with a source_file column
        combined = {}
        for r in results:
            for name, df in output_sheets(r["sheets"]).items():
                df = df.copy()
                df.insert(0, "source_file", r["name"])
                combined.setdefault(name, []).append(df)
        combined = {n: pd.concat(dfs, ignore_index=True) for n, dfs in combined.items()}
        b2.download_button("🧩 One combined workbook (all files stacked)", to_excel_bytes(combined),
                           "combined_output.xlsx",
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           width="stretch")
        st.caption("Combined workbook stacks the same sheet from every file (e.g. all TCs in one "
                   "Form_Data sheet) and adds a `source_file` column.")


# ==================================================================
# One card per file
# ==================================================================
for idx, r in enumerate(results):
    sheets = r["sheets"]
    summary = sheets["Summary"]
    counts = summary["detected_type"].value_counts().reindex(TYPE_STYLE.keys(), fill_value=0)
    excel_name = r["name"].rsplit(".", 1)[0] + ".xlsx"

    with st.container(border=True):
        head, action = st.columns([3, 1], vertical_alignment="center")
        head.markdown(
            f'<div class="file-title">📄 {r["name"]}</div>'
            f'<div class="muted">{human_size(r["size"])} · {len(summary)} pages · '
            f'processed in {r["seconds"]:.1f}s</div>'
            f'<div style="margin-top:8px">{pills_html(counts.to_dict())}</div>',
            unsafe_allow_html=True,
        )
        action.download_button(
            "⬇️ Download Excel", to_excel_bytes(output_sheets(sheets)), excel_name,
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary", width="stretch", key=f"xl_{idx}",
        )

        st.markdown(page_strip_html(summary), unsafe_allow_html=True)
        st.caption("Page map – hover a square to see what was detected on that page.")

        if counts["empty"]:
            st.warning(f"{counts['empty']} page(s) have no text – probably scanned. OCR is needed for those.")

        # Data sheets first, helper sheets last
        order = [n for n in ["Form_Data", "Tables", "Raw_Text", "Summary"] if n in sheets]
        tabs = st.tabs([f"{n} · {len(sheets[n]):,}" for n in order])
        for tab, name in zip(tabs, order):
            df = sheets[name]
            with tab:
                f1, f2 = st.columns([2, 3])
                query = f1.text_input("Search", placeholder="🔎 Search in any column...",
                                      key=f"q_{idx}_{name}", label_visibility="collapsed")
                all_cols = list(df.columns)
                chosen = f2.multiselect("Columns", all_cols, default=[],
                                        key=f"c_{idx}_{name}", label_visibility="collapsed",
                                        placeholder=f"All {len(all_cols)} columns shown - pick to narrow down")

                view = df[chosen] if chosen else df
                if query:
                    mask = view.astype(str).apply(
                        lambda s: s.str.contains(query, case=False, regex=False)).any(axis=1)
                    view = view[mask]

                st.dataframe(view.head(preview_rows), width="stretch", hide_index=True,
                             height=min(420, 38 + 35 * min(len(view), preview_rows)))

                m1, m2 = st.columns([3, 1], vertical_alignment="center")
                m1.caption(f"Showing {min(len(view), preview_rows):,} of {len(view):,} rows "
                           f"({len(df):,} total) · {len(view.columns)} columns")
                m2.download_button("CSV of this view", view.to_csv(index=False).encode("utf-8-sig"),
                                   f"{excel_name[:-5]}_{name}.csv", "text/csv",
                                   key=f"csv_{idx}_{name}", width="stretch")

st.markdown('<p class="muted" style="text-align:center;margin-top:28px">'
            'Built with Python · pdfplumber · pandas · Streamlit</p>', unsafe_allow_html=True)
