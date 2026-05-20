"""
Universal File Converter
========================
Supported conversions:
  DOCX  → PDF, TXT, HTML
  PDF   → TXT
  TXT   → PDF, DOCX
  CSV   → XLSX, JSON, PDF
  XLSX  → CSV, JSON, PDF
  JSON  → CSV, TXT
  Image (PNG/JPG/JPEG/BMP/WEBP) → PDF, PNG, JPG

Run:  streamlit run file_converter.py
"""

import io, json, textwrap
import streamlit as st
import pandas as pd
from pathlib import Path

# ── helpers ──────────────────────────────────────────────────────────────────

def docx_to_txt(data: bytes) -> bytes:
    from docx import Document
    doc = Document(io.BytesIO(data))
    lines = [p.text for p in doc.paragraphs]
    return "\n".join(lines).encode("utf-8")

def docx_to_html(data: bytes) -> bytes:
    from docx import Document
    doc = Document(io.BytesIO(data))
    html_parts = ["<html><body>"]
    for p in doc.paragraphs:
        tag = "p"
        if p.style.name.startswith("Heading"):
            level = p.style.name.split()[-1]
            tag = f"h{level}" if level.isdigit() else "h2"
        text = p.text.replace("&","&amp;").replace("<","&lt;").replace(">","&gt;")
        html_parts.append(f"<{tag}>{text}</{tag}>")
    html_parts.append("</body></html>")
    return "\n".join(html_parts).encode("utf-8")

def docx_to_pdf(data: bytes) -> bytes:
    from docx import Document
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.pagesizes import letter
    from reportlab.lib.units import inch

    doc = Document(io.BytesIO(data))
    buf = io.BytesIO()
    pdf = SimpleDocTemplate(buf, pagesize=letter,
                            topMargin=inch, bottomMargin=inch,
                            leftMargin=inch, rightMargin=inch)
    styles = getSampleStyleSheet()
    h_styles = {
        "1": ParagraphStyle("H1", parent=styles["Heading1"], fontSize=16, spaceAfter=8),
        "2": ParagraphStyle("H2", parent=styles["Heading2"], fontSize=13, spaceAfter=6),
        "3": ParagraphStyle("H3", parent=styles["Heading3"], fontSize=11, spaceAfter=4),
    }
    body = ParagraphStyle("Body", parent=styles["Normal"],
                          fontSize=11, leading=15, spaceAfter=8)
    story = []
    for p in doc.paragraphs:
        txt = p.text.strip()
        if not txt:
            story.append(Spacer(1, 6))
            continue
        safe = txt.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
        if p.style.name.startswith("Heading"):
            level = p.style.name.split()[-1]
            s = h_styles.get(level, h_styles["2"])
        else:
            s = body
        story.append(Paragraph(safe, s))
    pdf.build(story)
    return buf.getvalue()

def txt_to_pdf(data: bytes) -> bytes:
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.pagesizes import letter
    from reportlab.lib.units import inch

    text = data.decode("utf-8", errors="replace")
    buf = io.BytesIO()
    pdf = SimpleDocTemplate(buf, pagesize=letter,
                            topMargin=inch, bottomMargin=inch,
                            leftMargin=inch, rightMargin=inch)
    styles = getSampleStyleSheet()
    body = ParagraphStyle("Body", parent=styles["Normal"],
                          fontSize=11, leading=15, spaceAfter=6)
    story = []
    for line in text.splitlines():
        safe = line.replace("&","&amp;").replace("<","&lt;").replace(">","&gt;")
        story.append(Paragraph(safe if safe else "&nbsp;", body))
    pdf.build(story)
    return buf.getvalue()

def txt_to_docx(data: bytes) -> bytes:
    from docx import Document
    text = data.decode("utf-8", errors="replace")
    doc = Document()
    for line in text.splitlines():
        doc.add_paragraph(line)
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()

def pdf_to_txt(data: bytes) -> bytes:
    from pypdf import PdfReader
    reader = PdfReader(io.BytesIO(data))
    pages = []
    for i, page in enumerate(reader.pages, 1):
        pages.append(f"--- Page {i} ---\n{page.extract_text() or ''}")
    return "\n\n".join(pages).encode("utf-8")

def csv_to_xlsx(data: bytes) -> bytes:
    df = pd.read_csv(io.BytesIO(data))
    buf = io.BytesIO()
    df.to_excel(buf, index=False)
    return buf.getvalue()

def csv_to_json(data: bytes) -> bytes:
    df = pd.read_csv(io.BytesIO(data))
    return df.to_json(orient="records", indent=2).encode("utf-8")

def csv_to_pdf(data: bytes) -> bytes:
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph
    from reportlab.lib.pagesizes import letter, landscape
    from reportlab.lib import colors
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.lib.units import inch

    df = pd.read_csv(io.BytesIO(data))
    buf = io.BytesIO()
    pdf = SimpleDocTemplate(buf, pagesize=landscape(letter),
                            topMargin=0.5*inch, bottomMargin=0.5*inch,
                            leftMargin=0.5*inch, rightMargin=0.5*inch)
    styles = getSampleStyleSheet()
    data_list = [df.columns.tolist()] + df.astype(str).values.tolist()
    col_count = len(data_list[0])
    col_w = (10.5 * inch) / col_count
    table = Table(data_list, colWidths=[col_w]*col_count, repeatRows=1)
    table.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#2E4057")),
        ("TEXTCOLOR", (0,0), (-1,0), colors.white),
        ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
        ("FONTSIZE", (0,0), (-1,-1), 8),
        ("ROWBACKGROUNDS", (0,1), (-1,-1), [colors.white, colors.HexColor("#F0F4F8")]),
        ("GRID", (0,0), (-1,-1), 0.4, colors.HexColor("#CCCCCC")),
        ("PADDING", (0,0), (-1,-1), 4),
    ]))
    pdf.build([table])
    return buf.getvalue()

def xlsx_to_csv(data: bytes) -> bytes:
    df = pd.read_excel(io.BytesIO(data))
    return df.to_csv(index=False).encode("utf-8")

def xlsx_to_json(data: bytes) -> bytes:
    df = pd.read_excel(io.BytesIO(data))
    return df.to_json(orient="records", indent=2).encode("utf-8")

def xlsx_to_pdf(data: bytes) -> bytes:
    return csv_to_pdf(xlsx_to_csv(data))

def json_to_csv(data: bytes) -> bytes:
    obj = json.loads(data.decode("utf-8"))
    if isinstance(obj, list):
        df = pd.DataFrame(obj)
    elif isinstance(obj, dict):
        df = pd.DataFrame([obj])
    else:
        raise ValueError("JSON must be an array or object.")
    return df.to_csv(index=False).encode("utf-8")

def json_to_txt(data: bytes) -> bytes:
    obj = json.loads(data.decode("utf-8"))
    return json.dumps(obj, indent=2).encode("utf-8")

def image_to_pdf(data: bytes) -> bytes:
    from PIL import Image
    from reportlab.lib.pagesizes import letter
    from reportlab.platypus import SimpleDocTemplate, Image as RLImage
    from reportlab.lib.units import inch

    img = Image.open(io.BytesIO(data))
    img_buf = io.BytesIO()
    fmt = img.format or "PNG"
    if img.mode in ("RGBA", "P"):
        img = img.convert("RGB")
        fmt = "JPEG"
    img.save(img_buf, format=fmt)
    img_buf.seek(0)

    pw, ph = letter
    iw, ih = img.size
    ratio = min((pw - inch) / iw, (ph - inch) / ih)
    dw, dh = iw * ratio, ih * ratio

    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=letter,
                            topMargin=0.5*inch, bottomMargin=0.5*inch,
                            leftMargin=0.5*inch, rightMargin=0.5*inch)
    doc.build([RLImage(img_buf, width=dw, height=dh)])
    return buf.getvalue()

def image_to_image(data: bytes, target_fmt: str) -> bytes:
    from PIL import Image
    img = Image.open(io.BytesIO(data))
    if target_fmt.upper() in ("JPG", "JPEG") and img.mode in ("RGBA", "P"):
        img = img.convert("RGB")
    buf = io.BytesIO()
    img.save(buf, format="JPEG" if target_fmt.upper() == "JPG" else target_fmt.upper())
    return buf.getvalue()


# ── conversion map ────────────────────────────────────────────────────────────

CONVERTERS = {
    ("docx", "pdf"):  (docx_to_pdf,  "application/pdf",       ".pdf"),
    ("docx", "txt"):  (docx_to_txt,  "text/plain",            ".txt"),
    ("docx", "html"): (docx_to_html, "text/html",             ".html"),
    ("pdf",  "txt"):  (pdf_to_txt,   "text/plain",            ".txt"),
    ("txt",  "pdf"):  (txt_to_pdf,   "application/pdf",       ".pdf"),
    ("txt",  "docx"): (txt_to_docx,  "application/vnd.openxmlformats-officedocument.wordprocessingml.document", ".docx"),
    ("csv",  "xlsx"): (csv_to_xlsx,  "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", ".xlsx"),
    ("csv",  "json"): (csv_to_json,  "application/json",      ".json"),
    ("csv",  "pdf"):  (csv_to_pdf,   "application/pdf",       ".pdf"),
    ("xlsx", "csv"):  (xlsx_to_csv,  "text/csv",              ".csv"),
    ("xlsx", "json"): (xlsx_to_json, "application/json",      ".json"),
    ("xlsx", "pdf"):  (xlsx_to_pdf,  "application/pdf",       ".pdf"),
    ("json", "csv"):  (json_to_csv,  "text/csv",              ".csv"),
    ("json", "txt"):  (json_to_txt,  "text/plain",            ".txt"),
    ("png",  "pdf"):  (image_to_pdf, "application/pdf",       ".pdf"),
    ("jpg",  "pdf"):  (image_to_pdf, "application/pdf",       ".pdf"),
    ("jpeg", "pdf"):  (image_to_pdf, "application/pdf",       ".pdf"),
    ("bmp",  "pdf"):  (image_to_pdf, "application/pdf",       ".pdf"),
    ("webp", "pdf"):  (image_to_pdf, "application/pdf",       ".pdf"),
    ("png",  "jpg"):  (lambda d: image_to_image(d,"jpg"), "image/jpeg", ".jpg"),
    ("jpg",  "png"):  (lambda d: image_to_image(d,"png"), "image/png",  ".png"),
    ("jpeg", "png"):  (lambda d: image_to_image(d,"png"), "image/png",  ".png"),
    ("bmp",  "png"):  (lambda d: image_to_image(d,"png"), "image/png",  ".png"),
    ("webp", "png"):  (lambda d: image_to_image(d,"png"), "image/png",  ".png"),
}

TARGET_OPTIONS = {
    "docx":  ["pdf", "txt", "html"],
    "pdf":   ["txt"],
    "txt":   ["pdf", "docx"],
    "csv":   ["xlsx", "json", "pdf"],
    "xlsx":  ["csv", "json", "pdf"],
    "json":  ["csv", "txt"],
    "png":   ["pdf", "jpg"],
    "jpg":   ["pdf", "png"],
    "jpeg":  ["pdf", "png"],
    "bmp":   ["pdf", "png"],
    "webp":  ["pdf", "png"],
}

# ── UI ────────────────────────────────────────────────────────────────────────

st.set_page_config(page_title="Universal File Converter", page_icon="🔄", layout="centered")

st.markdown("""
<style>
    .main { max-width: 720px; margin: auto; }
    .stButton > button {
        background: #2E4057; color: white;
        border-radius: 8px; padding: 0.5rem 2rem;
        font-size: 1rem; border: none;
    }
    .stButton > button:hover { background: #1a2d40; }
    .format-badge {
        display:inline-block; padding:2px 10px;
        background:#E8F4FD; color:#2E4057;
        border-radius:12px; font-size:0.8rem;
        font-weight:600; margin:2px;
    }
</style>
""", unsafe_allow_html=True)

st.title("🔄 Universal File Converter")
st.caption("Upload any file → choose output format → download instantly")

# Supported formats overview
with st.expander("📋 Supported Conversions", expanded=False):
    for src, targets in TARGET_OPTIONS.items():
        badges = " ".join(f'<span class="format-badge">{t.upper()}</span>' for t in targets)
        st.markdown(f"**{src.upper()}** → {badges}", unsafe_allow_html=True)

st.divider()

uploaded = st.file_uploader(
    "Upload your file",
    type=list(TARGET_OPTIONS.keys()),
    help="Supported: DOCX, PDF, TXT, CSV, XLSX, JSON, PNG, JPG, JPEG, BMP, WEBP"
)

if uploaded:
    src_ext = Path(uploaded.name).suffix.lstrip(".").lower()
    if src_ext == "jpeg":
        src_ext = "jpeg"

    st.success(f"✅ Uploaded: **{uploaded.name}**  ({uploaded.size:,} bytes)")

    options = TARGET_OPTIONS.get(src_ext, [])
    if not options:
        st.error(f"Sorry, `.{src_ext}` files are not supported yet.")
    else:
        target = st.selectbox(
            "Convert to:",
            options,
            format_func=lambda x: x.upper()
        )

        if st.button("⚡ Convert Now"):
            key = (src_ext, target)
            if key not in CONVERTERS:
                st.error("This conversion is not available.")
            else:
                fn, mime, ext = CONVERTERS[key]
                with st.spinner(f"Converting {src_ext.upper()} → {target.upper()} ..."):
                    try:
                        result = fn(uploaded.read())
                        stem = Path(uploaded.name).stem
                        out_name = stem + ext
                        st.success(f"✅ Done! File ready: **{out_name}**")
                        st.download_button(
                            label=f"⬇️ Download {out_name}",
                            data=result,
                            file_name=out_name,
                            mime=mime,
                            use_container_width=True
                        )
                    except Exception as e:
                        st.error(f"❌ Conversion failed: {e}")
else:
    st.info("👆 Upload a file above to get started.")

st.divider()
st.caption("Built with Streamlit · Supports DOCX · PDF · TXT · CSV · XLSX · JSON · Images")