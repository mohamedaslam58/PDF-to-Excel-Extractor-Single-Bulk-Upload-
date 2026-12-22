import io
import re
import zipfile
import pandas as pd
import pdfplumber
import streamlit as st

st.set_page_config(page_title="ADNOC PDF to Excel Extractor", layout="wide")
st.title("PDF to Excel Extractor (Single & Bulk Upload)")

# Optional: Upload Asset Register to use Offshore Tag Code lookup
ref_excel = st.sidebar.file_uploader(
    "Upload Asset Register (optional, for Tag Code descriptions)",
    type=["xlsx"],
)

tag_lookup = {}
if ref_excel is not None:
    try:
        df_codes = pd.read_excel(ref_excel, sheet_name="Offshore Tag Code")
        tag_lookup = (
            df_codes.dropna(subset=["Tag Code", "Description"])
            .drop_duplicates(subset=["Tag Code"])
            .set_index("Tag Code")["Description"]
            .to_dict()
        )
        st.sidebar.success(f"Loaded {len(tag_lookup)} tag code descriptions.")
    except Exception as e:
        st.sidebar.warning(f"Could not load 'Offshore Tag Code' sheet: {e}")

# Single or Bulk PDF Upload
uploaded_files = st.file_uploader(
    "Upload PDF file(s) — single or bulk",
    type=["pdf"],
    accept_multiple_files=True,
)

DSF_REF_RE = re.compile(r"\b(DSF-\d{3,5})\b")
DRAWING_NO_RE = re.compile(r"\b(AD-\d{4}-[A-Z]-\d{5,6}-SHT-\d{3})\b")
WTRAN_RE = re.compile(r"\b(ADNOC\s*HQ-WTRAN-\d+)\b", re.IGNORECASE)
DATE_RE = re.compile(r"\b(\d{1,2}\s+[A-Za-z]{3,9}\s+\d{4})\b")
REV_RE = re.compile(r"Revision\s*[:|]?\s*(\d+|[A-Z]\d?)\b", re.IGNORECASE)
TAG_RE = re.compile(r"\b(?:\d{2,4}|\d{2}\.\d)-([A-Z]{1,4})-\d{3,6}[A-Z]?\b")


def extract_from_pdf(file_obj, filename: str):
    full_text = ""
    page1_text = ""
    with pdfplumber.open(file_obj) as pdf:
        for idx, page in enumerate(pdf.pages):
            txt = page.extract_text() or ""
            if idx == 0:
                page1_text = txt
            full_text += "\n" + txt

    ref_no = DSF_REF_RE.search(page1_text) or DSF_REF_RE.search(full_text)
    dwg_no = DRAWING_NO_RE.search(page1_text) or DRAWING_NO_RE.search(full_text)
    wtran = WTRAN_RE.search(full_text)
    date_match = DATE_RE.search(page1_text)
    rev_match = REV_RE.search(page1_text)

    title = ""
    title_match = re.search(
        r"(Al Omairah Island\s*-\s*[^\n(]+)", page1_text, re.IGNORECASE
    )
    if title_match:
        title = title_match.group(1).strip()

    doc_row = {
        "File Name": filename,
        "Reference No (DSF)": ref_no.group(1) if ref_no else "",
        "Drawing / Doc No": dwg_no.group(1) if dwg_no else "",
        "Transmittal Ref": wtran.group(1) if wtran else "",
        "Revision": rev_match.group(1) if rev_match else "",
        "Date": date_match.group(1) if date_match else "",
        "Description / Title": title,
    }

    tag_rows = []
    seen_tags = set()
    ref_for_tags = doc_row["Drawing / Doc No"] or doc_row["Reference No (DSF)"]

    for m in TAG_RE.finditer(full_text):
        full_tag = m.group(0)
        tag_code = m.group(1)
        if full_tag not in seen_tags:
            seen_tags.add(full_tag)
            desc = tag_lookup.get(tag_code, "Lookup not found")
            tag_rows.append(
                {
                    "File Name": filename,
                    "Reference No": ref_for_tags,
                    "Tag No.": full_tag,
                    "Tag Code": tag_code,
                    "Description": desc,
                    "Length Check (<=40)": "OK" if len(desc) <= 40 else "Exceeds 40 chars",
                }
            )

    return doc_row, tag_rows


def build_excel_bytes(doc_row: dict, tags: list[dict]) -> bytes:
    df_doc = pd.DataFrame([doc_row])
    df_tags = (
        pd.DataFrame(tags)
        if tags
        else pd.DataFrame(
            columns=[
                "File Name",
                "Reference No",
                "Tag No.",
                "Tag Code",
                "Description",
                "Length Check (<=40)",
            ]
        )
    )
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df_doc.to_excel(writer, index=False, sheet_name="Document_Summary")
        df_tags.to_excel(writer, index=False, sheet_name="Extracted_Tags")
    return buf.getvalue()


if uploaded_files:
    progress = st.progress(0)

    if len(uploaded_files) == 1:
        f = uploaded_files[0]
        doc_row, tags = extract_from_pdf(f, f.name)
        xlsx_bytes = build_excel_bytes(doc_row, tags)
        base_name = f.name.rsplit(".", 1)[0]

        st.subheader("Document Summary")
        st.dataframe(pd.DataFrame([doc_row]), use_container_width=True)

        st.download_button(
            label=f"Download {base_name}_Extracted.xlsx",
            data=xlsx_bytes,
            file_name=f"{base_name}_Extracted.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
        progress.progress(1.0)
    else:
        zip_buf = io.BytesIO()
        summaries = []

        with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
            for i, f in enumerate(uploaded_files):
                doc_row, tags = extract_from_pdf(f, f.name)
                summaries.append(doc_row)
                xlsx_bytes = build_excel_bytes(doc_row, tags)
                base_name = f.name.rsplit(".", 1)[0]
                zf.writestr(f"{base_name}_Extracted.xlsx", xlsx_bytes)
                progress.progress((i + 1) / len(uploaded_files))

        st.subheader(f"Processed {len(uploaded_files)} PDFs")
        st.dataframe(pd.DataFrame(summaries), use_container_width=True)

        st.download_button(
            label=f"Download All ({len(uploaded_files)} Excel Files as ZIP)",
            data=zip_buf.getvalue(),
            file_name="Extracted_PDF_Reports.zip",
            mime="application/zip",
        )