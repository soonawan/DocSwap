"""
DocSwap AI — Backend
Injects humanized text into a template DOCX, preserving all images,
equations, tables, captions, and structural formatting.
"""

from fastapi import FastAPI, UploadFile, File, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
import uvicorn
import io
import os
import copy
import tempfile
import shutil
from docx import Document
from docx.oxml.ns import qn
from lxml import etree

app = FastAPI(title="DocSwap AI")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

# ─── XML helpers ─────────────────────────────────────────────────────────────

SENSITIVE_TAGS = {
    qn("w:drawing"),    # Inline images / SmartArt
    qn("w:pict"),       # Legacy images / VML
    qn("m:oMathPara"),  # OMML equation blocks
    qn("m:oMath"),      # Inline OMML equations
    qn("w:object"),     # OLE objects (Equation 3.0, etc.)
    qn("w:sdt"),        # Content controls
}

CAPTION_KEYWORDS = ("figure", "fig.", "table", "equation", "eq.", "chart",
                    "appendix", "annex", "scheme", "diagram")

SHORT_PARA_THRESHOLD = 8   # words — skip captions / one-liner headings


def paragraph_is_sensitive(para) -> bool:
    """Return True if this paragraph contains any non-text embedded objects."""
    xml = para._element
    for tag in SENSITIVE_TAGS:
        if xml.find(".//" + tag) is not None:
            return True
    return False


def paragraph_is_caption(para) -> bool:
    text_lower = para.text.strip().lower()
    if any(text_lower.startswith(kw) for kw in CAPTION_KEYWORDS):
        return True
    return False


def paragraph_is_short(para) -> bool:
    words = para.text.strip().split()
    return len(words) < SHORT_PARA_THRESHOLD


def paragraph_style_is_heading(para) -> bool:
    style_name = (para.style.name or "").lower()
    return style_name.startswith("heading")


def clear_runs_keep_formatting(para):
    """
    Delete all <w:r> children of the paragraph element, leaving
    paragraph properties (<w:pPr>) and sensitive objects intact.
    Returns the rPr (run properties) of the first run, or None.
    """
    p_elem = para._element
    first_rpr = None
    runs_to_remove = []

    for child in p_elem:
        if child.tag == qn("w:r"):
            # Capture formatting from first run
            if first_rpr is None:
                rpr_elem = child.find(qn("w:rPr"))
                if rpr_elem is not None:
                    first_rpr = copy.deepcopy(rpr_elem)
            runs_to_remove.append(child)
        # Also remove hyperlinks that are pure text (no nested drawing/object)
        elif child.tag == qn("w:hyperlink"):
            has_sensitive = any(
                child.find(".//" + tag) is not None for tag in SENSITIVE_TAGS
            )
            if not has_sensitive:
                runs_to_remove.append(child)

    for r in runs_to_remove:
        p_elem.remove(r)

    return first_rpr


def inject_text(para, text: str, rpr_elem=None):
    """Add a single <w:r> with the given text, optionally reusing rPr."""
    p_elem = para._element

    new_r = etree.SubElement(p_elem, qn("w:r"))
    if rpr_elem is not None:
        new_r.insert(0, copy.deepcopy(rpr_elem))

    new_t = etree.SubElement(new_r, qn("w:t"))
    new_t.text = text
    # Preserve leading/trailing whitespace
    if text != text.strip():
        new_t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")


def extract_text_paragraphs(doc: Document) -> list[str]:
    """
    Extract non-empty, non-sensitive paragraphs from the humanized doc.
    Also dips into text boxes / frames if present.
    """
    texts = []
    for para in doc.paragraphs:
        if paragraph_is_sensitive(para):
            continue
        t = para.text.strip()
        if t:
            texts.append(t)
    return texts


# ─── Core engine ─────────────────────────────────────────────────────────────

def process_documents(
    template_bytes: bytes,
    human_bytes: bytes,
    skip_captions: bool = True,
    skip_short: bool = True,
    skip_headings: bool = False,
) -> bytes:
    template_doc = Document(io.BytesIO(template_bytes))
    human_doc    = Document(io.BytesIO(human_bytes))

    human_queue = extract_text_paragraphs(human_doc)
    h_idx = 0
    stats = {"replaced": 0, "skipped_sensitive": 0, "skipped_caption": 0,
             "skipped_short": 0, "skipped_heading": 0, "exhausted": 0}

    def next_human_text():
        nonlocal h_idx
        if h_idx >= len(human_queue):
            return None
        t = human_queue[h_idx]
        h_idx += 1
        return t

    def process_para(para):
        nonlocal h_idx

        # --- Guard: sensitive paragraph (has image / equation)
        if paragraph_is_sensitive(para):
            stats["skipped_sensitive"] += 1
            return

        raw = para.text.strip()
        if not raw:
            return  # empty — skip silently

        # --- Guard: captions
        if skip_captions and paragraph_is_caption(para):
            stats["skipped_caption"] += 1
            return

        # --- Guard: very short paragraphs
        if skip_short and paragraph_is_short(para):
            stats["skipped_short"] += 1
            return

        # --- Guard: headings
        if skip_headings and paragraph_style_is_heading(para):
            stats["skipped_heading"] += 1
            return

        # Consume next humanized paragraph
        replacement = next_human_text()
        if replacement is None:
            stats["exhausted"] += 1
            return

        # Perform the swap
        rpr = clear_runs_keep_formatting(para)
        inject_text(para, replacement, rpr)
        stats["replaced"] += 1

    # Process all top-level paragraphs
    for para in template_doc.paragraphs:
        process_para(para)

    # Process paragraphs inside tables (nested tables supported)
    def walk_tables(tables):
        for table in tables:
            for row in table.rows:
                for cell in row.cells:
                    for para in cell.paragraphs:
                        process_para(para)
                    walk_tables(cell.tables)

    walk_tables(template_doc.tables)

    # Process text boxes / frames (shapes with txbxContent)
    body = template_doc.element.body
    for txbx in body.iter(qn("w:txbxContent")):
        for p_elem in txbx.iter(qn("w:p")):
            # wrap as a paragraph-like proxy
            from docx.text.paragraph import Paragraph
            para_proxy = Paragraph(p_elem, template_doc)
            process_para(para_proxy)

    out = io.BytesIO()
    template_doc.save(out)
    out.seek(0)
    return out.read()


# ─── Routes ──────────────────────────────────────────────────────────────────

@app.post("/process")
async def process(
    template: UploadFile = File(...),
    humanized: UploadFile = File(...),
    skip_captions: bool = True,
    skip_short: bool = True,
    skip_headings: bool = False,
):
    if not template.filename.endswith(".docx"):
        raise HTTPException(400, "Template must be a .docx file")
    if not humanized.filename.endswith(".docx"):
        raise HTTPException(400, "Humanized file must be a .docx file")

    template_bytes  = await template.read()
    humanized_bytes = await humanized.read()

    try:
        result_bytes = process_documents(
            template_bytes,
            humanized_bytes,
            skip_captions=skip_captions,
            skip_short=skip_short,
            skip_headings=skip_headings,
        )
    except Exception as e:
        raise HTTPException(500, f"Processing error: {str(e)}")

    # Write to temp file for streaming
    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".docx")
    tmp.write(result_bytes)
    tmp.close()

    return FileResponse(
        tmp.name,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        filename="DocSwap_Output.docx",
        background=None,
    )


@app.get("/health")
async def health():
    return {"status": "ok"}


if __name__ == "__main__":
    uvicorn.run(app, host="0.0.0.0", port=8765)
