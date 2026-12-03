import re
from datetime import datetime
from io import BytesIO

import pandas as pd
import streamlit as st
import fitz  # PyMuPDF
from docx import Document
from openpyxl import load_workbook
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle

st.set_page_config(
    page_title="DPR SmartAudit AI",
    page_icon="🛣️",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ---------- Styling ----------
st.markdown("""
<style>
    .stApp { background: #f5f7fb; }
    [data-testid="stSidebar"] { background: #14213d; }
    [data-testid="stSidebar"] * { color: white !important; }
    .hero {
        padding: 1.4rem 1.6rem; border-radius: 16px;
        background: linear-gradient(120deg, #14213d, #1d4e89);
        color: white; margin-bottom: 1rem;
    }
    .hero h1 { color: white; margin: 0; }
    .hero p { color: #e6eef8; margin: .35rem 0 0 0; }
    .metric-card {
        background: white; padding: 1rem; border-radius: 12px;
        border: 1px solid #e3e9f1;
    }
    .small-note { color: #667085; font-size: .85rem; }
</style>
""", unsafe_allow_html=True)

st.markdown("""
<div class="hero">
  <h1>🛣️ DPR SmartAudit AI</h1>
  <p>AI-assisted Detailed Project Report review and document consistency checking</p>
</div>
""", unsafe_allow_html=True)

with st.sidebar:
    st.title("DPR SmartAudit AI")
    page = st.radio(
        "Navigation",
        ["Overview", "Document Analysis", "Findings & Review", "Export Report"],
        label_visibility="collapsed",
    )
    st.divider()
    st.caption("Prototype • Human review required")
    st.caption("Do not upload confidential or restricted project files to an unapproved hosting service.")

# ---------- Session state ----------
if "documents" not in st.session_state:
    st.session_state.documents = []
if "findings" not in st.session_state:
    st.session_state.findings = []
if "review_status" not in st.session_state:
    st.session_state.review_status = {}

# ---------- Extraction helpers ----------
def extract_pdf(file_bytes, filename):
    records = []
    pdf = fitz.open(stream=file_bytes, filetype="pdf")
    for page_no, page in enumerate(pdf, start=1):
        text = page.get_text("text")
        if text.strip():
            records.append({
                "document": filename,
                "location": f"Page {page_no}",
                "text": text,
            })
        else:
            records.append({
                "document": filename,
                "location": f"Page {page_no}",
                "text": "[No selectable text found. This page may be scanned; OCR is not enabled in this starter version.]",
            })
    return records

def extract_docx(file_bytes, filename):
    doc = Document(BytesIO(file_bytes))
    records = []
    for i, para in enumerate(doc.paragraphs, start=1):
        if para.text.strip():
            records.append({
                "document": filename,
                "location": f"Paragraph {i}",
                "text": para.text,
            })
    for table_no, table in enumerate(doc.tables, start=1):
        for row_no, row in enumerate(table.rows, start=1):
            row_text = " | ".join(cell.text.strip() for cell in row.cells)
            if row_text.strip(" |"):
                records.append({
                    "document": filename,
                    "location": f"Table {table_no}, Row {row_no}",
                    "text": row_text,
                })
    return records

def extract_xlsx(file_bytes, filename):
    wb = load_workbook(BytesIO(file_bytes), data_only=True, read_only=True)
    records = []
    for ws in wb.worksheets:
        for row_no, row in enumerate(ws.iter_rows(values_only=True), start=1):
            values = [str(v).strip() for v in row if v is not None and str(v).strip()]
            if values:
                records.append({
                    "document": filename,
                    "location": f"Sheet {ws.title}, Row {row_no}",
                    "text": " | ".join(values),
                })
    return records

def extract_file(uploaded_file):
    raw = uploaded_file.getvalue()
    name = uploaded_file.name
    suffix = name.lower().rsplit(".", 1)[-1]
    if suffix == "pdf":
        return extract_pdf(raw, name)
    if suffix == "docx":
        return extract_docx(raw, name)
    if suffix == "xlsx":
        return extract_xlsx(raw, name)
    if suffix == "txt":
        text = raw.decode("utf-8", errors="replace")
        return [{"document": name, "location": "Text file", "text": text}]
    raise ValueError("Unsupported file type. Upload PDF, DOCX, XLSX or TXT.")

# This is a transparent starter rule, not an engineering standard.
FIELD_PATTERNS = {
    "Road length": r"(?:road\s+length|length\s+of\s+(?:the\s+)?road|total\s+length)\s*[:\-]?\s*([0-9][0-9,]*(?:\.[0-9]+)?\s*(?:km|kilometres?|kilometers?|m))",
    "Project cost": r"(?:project\s+cost|total\s+cost|estimated\s+cost)\s*[:\-]?\s*(?:rs\.?|₹)?\s*([0-9][0-9,]*(?:\.[0-9]+)?\s*(?:crore|cr|lakh|lakhs|million|billion|₹|rs\.?)?)",
    "Completion date": r"(?:completion\s+date|date\s+of\s+completion|scheduled\s+completion)\s*[:\-]?\s*([0-9]{1,2}[\/\-][0-9]{1,2}[\/\-][0-9]{2,4}|[0-9]{4}[\/\-][0-9]{1,2}[\/\-][0-9]{1,2})",
    "Start date": r"(?:start\s+date|commencement\s+date|date\s+of\s+commencement)\s*[:\-]?\s*([0-9]{1,2}[\/\-][0-9]{1,2}[\/\-][0-9]{2,4}|[0-9]{4}[\/\-][0-9]{1,2}[\/\-][0-9]{1,2})",
}

def find_candidate_values(records):
    found = []
    for record in records:
        text = record["text"]
        for field, pattern in FIELD_PATTERNS.items():
            for match in re.finditer(pattern, text, flags=re.IGNORECASE):
                found.append({
                    "field": field,
                    "value": re.sub(r"\s+", " ", match.group(1)).strip(),
                    "document": record["document"],
                    "location": record["location"],
                    "evidence": text[max(0, match.start()-90):min(len(text), match.end()+90)].replace("\n", " "),
                })
    return found

def compare_values(candidates):
    findings = []
    by_field = {}
    for item in candidates:
        by_field.setdefault(item["field"], []).append(item)
    for field, items in by_field.items():
        # Compare normalized literal values. Differences are flags for human review.
        distinct = {}
        for item in items:
            key = re.sub(r"\s+", "", item["value"].lower()).replace(",", "")
            distinct.setdefault(key, []).append(item)
        if len(distinct) > 1:
            findings.append({
                "type": "Potential cross-document mismatch",
                "field": field,
                "summary": f"Different extracted values were found for {field}.",
                "items": items,
                "severity": "Review required",
            })
    return findings

def build_pdf_report(findings, docs):
    buffer = BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=A4, rightMargin=36, leftMargin=36, topMargin=36, bottomMargin=36)
    styles = getSampleStyleSheet()
    story = [
        Paragraph("DPR SmartAudit AI — Draft Review Report", styles["Title"]),
        Spacer(1, 8),
        Paragraph(f"Generated: {datetime.now().strftime('%d %B %Y, %H:%M')}", styles["Normal"]),
        Paragraph(f"Documents analysed: {len(docs)}", styles["Normal"]),
        Spacer(1, 14),
    ]
    if not findings:
        story.append(Paragraph("No cross-document mismatches were detected by the currently enabled starter checks. This does not establish that the DPR is error-free.", styles["BodyText"]))
    for idx, finding in enumerate(findings, start=1):
        story.append(Paragraph(f"{idx}. {finding['type']} — {finding['field']}", styles["Heading2"]))
        story.append(Paragraph(finding["summary"], styles["BodyText"]))
        data = [["Extracted value", "Document", "Location"]]
        for item in finding["items"]:
            data.append([item["value"], item["document"], item["location"]])
        table = Table(data, colWidths=[120, 220, 110])
        table.setStyle(TableStyle([
            ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#14213d")),
            ("TEXTCOLOR", (0,0), (-1,0), colors.white),
            ("GRID", (0,0), (-1,-1), .4, colors.HexColor("#cbd5e1")),
            ("VALIGN", (0,0), (-1,-1), "TOP"),
            ("FONTSIZE", (0,0), (-1,-1), 8),
            ("ROWBACKGROUNDS", (0,1), (-1,-1), [colors.white, colors.HexColor("#f1f5f9")]),
        ]))
        story.extend([table, Spacer(1, 10)])
    story.append(Spacer(1, 8))
    story.append(Paragraph("Important: This is an automated draft for reviewer assistance. Findings may be false positives or extraction errors. A qualified reviewer must verify every observation against the original documents and applicable project requirements.", styles["Italic"]))
    doc.build(story)
    buffer.seek(0)
    return buffer.getvalue()

# ---------- Pages ----------
if page == "Overview":
    st.subheader("Project overview")
    st.write("Upload a set of project documents to extract selected fields and identify potential cross-document differences.")
    c1, c2, c3 = st.columns(3)
    c1.metric("Documents loaded", len(st.session_state.documents))
    c2.metric("Candidate values", sum(len(d["candidates"]) for d in st.session_state.documents))
    c3.metric("Potential findings", len(st.session_state.findings))
    st.info("This first version uses transparent pattern-based extraction and comparison. OCR and advanced AI-assisted interpretation will be added in later development steps.")
    st.markdown("**Supported file types:** PDF, DOCX, XLSX and TXT.")
    st.markdown("**Current checks:** road length, project cost, start date and completion date when written in recognizable label-value formats.")
    st.warning("A missing match does not mean the information is absent. The field may be written in another format or may not be extractable.")

elif page == "Document Analysis":
    st.subheader("Upload and analyse DPR documents")
    uploads = st.file_uploader(
        "Select one or more files",
        type=["pdf", "docx", "xlsx", "txt"],
        accept_multiple_files=True,
        help="For this prototype, use non-confidential sample documents.",
    )
    if st.button("Process uploaded documents", type="primary", disabled=not uploads):
        all_docs = []
        errors = []
        progress = st.progress(0)
        for i, uploaded in enumerate(uploads):
            try:
                records = extract_file(uploaded)
                candidates = find_candidate_values(records)
                all_docs.append({
                    "name": uploaded.name,
                    "records": records,
                    "candidates": candidates,
                })
            except Exception as exc:
                errors.append(f"{uploaded.name}: {exc}")
            progress.progress((i + 1) / len(uploads))
        st.session_state.documents = all_docs
        all_candidates = [candidate for d in all_docs for candidate in d["candidates"]]
        st.session_state.findings = compare_values(all_candidates)
        st.session_state.review_status = {}
        if all_docs:
            st.success(f"Processed {len(all_docs)} document(s).")
        for error in errors:
            st.error(error)

    if st.session_state.documents:
        st.markdown("#### Extracted document content")
        for doc_item in st.session_state.documents:
            with st.expander(f"📄 {doc_item['name']} — {len(doc_item['records'])} extracted sections"):
                st.write(f"Candidate fields detected: {len(doc_item['candidates'])}")
                if doc_item["candidates"]:
                    st.dataframe(pd.DataFrame(doc_item["candidates"]), use_container_width=True, hide_index=True)
                for record in doc_item["records"][:30]:
                    st.caption(f"{record['location']}")
                    st.text(record["text"][:1200])
                if len(doc_item["records"]) > 30:
                    st.caption("Preview limited to the first 30 extracted sections.")

elif page == "Findings & Review":
    st.subheader("Potential findings")
    if not st.session_state.documents:
        st.info("Upload and process documents first.")
    elif not st.session_state.findings:
        st.success("No cross-document mismatches were detected by the enabled starter checks.")
        st.caption("This is not proof that the documents are error-free. The current checks cover only a small set of recognizable fields.")
    else:
        st.warning("These are potential mismatches, not confirmed errors. Review the original source documents.")
        for idx, finding in enumerate(st.session_state.findings):
            with st.expander(f"⚠️ {finding['field']}: {finding['summary']}"):
                st.write(f"**Finding type:** {finding['type']}")
                for item in finding["items"]:
                    st.markdown(f"- **{item['value']}** — `{item['document']}`, {item['location']}")
                    st.caption(f"Evidence: {item['evidence']}")
                current = st.session_state.review_status.get(idx, "Pending")
                new_status = st.selectbox(
                    "Reviewer status",
                    ["Pending", "Accepted for follow-up", "Rejected / not an issue", "Needs clarification"],
                    index=["Pending", "Accepted for follow-up", "Rejected / not an issue", "Needs clarification"].index(current),
                    key=f"review_{idx}",
                )
                st.session_state.review_status[idx] = new_status
                note = st.text_area("Reviewer note (optional)", key=f"note_{idx}")
                if note:
                    finding["reviewer_note"] = note

elif page == "Export Report":
    st.subheader("Export draft review report")
    if not st.session_state.documents:
        st.info("Upload and process documents first.")
    else:
        st.write(f"Documents analysed: **{len(st.session_state.documents)}**")
        st.write(f"Potential findings: **{len(st.session_state.findings)}**")
        if st.session_state.findings:
            report_bytes = build_pdf_report(st.session_state.findings, st.session_state.documents)
            st.download_button(
                "⬇️ Download draft review report (PDF)",
                data=report_bytes,
                file_name="DPR_SmartAudit_AI_Draft_Report.pdf",
                mime="application/pdf",
                type="primary",
            )
        else:
            st.info("The current checks did not identify a mismatch to include. You can still use the extraction preview to inspect the documents.")

st.divider()
st.caption("DPR SmartAudit AI • Prototype for hackathon demonstration • All findings require human verification.")
