
# app.py — Streamlit "Emoji Cleaner" for DOCX scripts
# ---------------------------------------------------
# Upload a .docx script → get a cleaned .docx (no emojis)

import re
from io import BytesIO
from typing import List
import streamlit as st
from docx import Document

st.set_page_config(page_title="DOCX Emoji Cleaner", page_icon="🧹", layout="centered")

# ---------- Emoji pattern ----------
EMOJI_RE = re.compile(
    "["
    "\U0001F600-\U0001F64F"  # emoticons
    "\U0001F300-\U0001F5FF"  # symbols & pictographs
    "\U0001F680-\U0001F6FF"  # transport & map
    "\U0001F1E0-\U0001F1FF"  # flags
    "\U00002700-\U000027BF"  # dingbats
    "\U0001F900-\U0001F9FF"  # supplemental symbols & pictographs
    "\U0001FA70-\U0001FAFF"  # symbols & pictographs extended-A
    "\U00002600-\U000026FF"  # misc symbols
    "\u200D"                 # zero width joiner
    "\uFE0E-\uFE0F"          # variation selectors
    "]+"
)

def strip_emojis(s: str) -> str:
    return EMOJI_RE.sub("", s or "")

def _collect_all_text_blocks(doc: Document) -> List[str]:
    """Grab text blocks (paragraphs, table cells, headers/footers) for counting."""
    blocks = []
    for p in doc.paragraphs:
        blocks.append(p.text)
    for t in doc.tables:
        for row in t.rows:
            for cell in row.cells:
                blocks.append(cell.text)
    # headers/footers (best-effort; python-docx doesn't cover text boxes/shapes)
    for sec in doc.sections:
        for p in sec.header.paragraphs:
            blocks.append(p.text)
        for p in sec.footer.paragraphs:
            blocks.append(p.text)
    return blocks

def _clean_in_place(doc: Document) -> None:
    """Remove emojis in-place in paragraphs, tables, headers/footers."""
    for p in doc.paragraphs:
        for r in p.runs:
            r.text = strip_emojis(r.text)
    for t in doc.tables:
        for row in t.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    for r in p.runs:
                        r.text = strip_emojis(r.text)
    for sec in doc.sections:
        for p in sec.header.paragraphs:
            for r in p.runs:
                r.text = strip_emojis(r.text)
        for p in sec.footer.paragraphs:
            for r in p.runs:
                r.text = strip_emojis(r.text)

def _docx_to_text(doc: Document) -> str:
    """Export a readable plain-text version (paragraphs + tables)."""
    lines = []
    for p in doc.paragraphs:
        lines.append(p.text)
    for t in doc.tables:
        for row in t.rows:
            lines.append("\t".join(cell.text for cell in row.cells))
    return "\n".join(lines).strip()

# ---------- UI ----------
st.title("🧹 DOCX Emoji Cleaner")
st.markdown("Upload a **.docx** script and download a cleaned version **with emojis removed**.")

uploaded = st.file_uploader("Upload your script (.docx)", type=["docx"])

# with st.expander("Advanced options", expanded=False):
#     show_preview = st.checkbox("Show a small before/after text preview", value=True)

if uploaded is not None:
    # Load document from uploaded file
    try:
        doc = Document(uploaded)
    except Exception as e:
        st.error(f"Could not read this DOCX file. Error: {e}")
        st.stop()

    # Count emojis before cleaning
    before_blocks = _collect_all_text_blocks(doc)
    before_emoji_count = sum(len(EMOJI_RE.findall(txt)) for txt in before_blocks)

    # Clean in-place
    _clean_in_place(doc)

    # Prepare cleaned DOCX in memory
    out_docx = BytesIO()
    doc.save(out_docx)
    out_docx.seek(0)

    # # Also prepare a .txt version
    # cleaned_text = _docx_to_text(doc)
    # out_txt = cleaned_text.encode("utf-8")

    st.success("Cleaning complete!")
    st.write(f"**Emojis removed:** {before_emoji_count}")

    # Optional preview (first 600 chars of text)
    # if show_preview:
    #     # render a short preview
    #     before_preview = "\n".join(before_blocks)[:600]
    #     after_preview = cleaned_text[:600]
    #     col1, col2 = st.columns(2)
    #     with col1:
    #         st.caption("Before (first 600 chars)")
    #         st.code(before_preview or "(empty)")
    #     with col2:
    #         st.caption("After (first 600 chars)")
    #         st.code(after_preview or "(empty)")

    # Download buttons
    st.download_button(
        label="⬇️ Download cleaned DOCX",
        data=out_docx,
        file_name="cleaned_no_emojis.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )
    # st.download_button(
    #     label="⬇️ Download cleaned TXT",
    #     data=out_txt,
    #     file_name="cleaned_no_emojis.txt",
    #     mime="text/plain"
    # )

else:
    st.info("Drag & drop a .docx script above to begin")
