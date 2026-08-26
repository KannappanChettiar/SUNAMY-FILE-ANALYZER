from fastapi import FastAPI, UploadFile, Response
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel
from markitdown import MarkItDown
from docx import Document
from docx.shared import Inches
from fpdf import FPDF
import tempfile, shutil, os, io, re, base64

app = FastAPI()
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)
md = MarkItDown()


@app.get("/")
def health():
    return {"status": "ok"}


# Explicit fallback in case the CORS middleware doesn't intercept the preflight.
@app.options("/convert")
def convert_options():
    return Response(
        status_code=200,
        headers={
            "Access-Control-Allow-Origin": "*",
            "Access-Control-Allow-Methods": "POST, OPTIONS",
            "Access-Control-Allow-Headers": "*",
        },
    )


@app.post("/convert")
async def convert(file: UploadFile):
    with tempfile.NamedTemporaryFile(delete=False, suffix=file.filename) as tmp:
        shutil.copyfileobj(file.file, tmp)
        tmp_path = tmp.name
    result = md.convert(tmp_path)
    os.remove(tmp_path)
    return {"markdown": result.markdown}


class ExportRequest(BaseModel):
    markdown: str
    filename: str = "document"


_IMG_RE = re.compile(r"^!\[([^\]]*)\]\(data:image/(\w+);base64,([A-Za-z0-9+/=]+)\)$")
_HEADING_RE = re.compile(r"^(#{1,6})\s+(.*)$")
_BULLET_RE = re.compile(r"^[-*+]\s+(.*)$")
_NUMBERED_RE = re.compile(r"^\d+\.\s+(.*)$")


def _parse_markdown_blocks(markdown_text: str):
    """Split markdown into simple blocks: heading / bullet / numbered / image / paragraph / blank."""
    blocks = []
    for line in markdown_text.splitlines():
        stripped = line.strip()
        if not stripped:
            blocks.append({"type": "blank"})
            continue
        m = _IMG_RE.match(stripped)
        if m:
            blocks.append({"type": "image", "alt": m.group(1), "data": base64.b64decode(m.group(3))})
            continue
        m = _HEADING_RE.match(stripped)
        if m:
            blocks.append({"type": "heading", "level": len(m.group(1)), "text": m.group(2)})
            continue
        m = _BULLET_RE.match(stripped)
        if m:
            blocks.append({"type": "bullet", "text": m.group(1)})
            continue
        m = _NUMBERED_RE.match(stripped)
        if m:
            blocks.append({"type": "numbered", "text": m.group(1)})
            continue
        blocks.append({"type": "paragraph", "text": stripped})
    return blocks


def _add_inline_runs(paragraph, text: str):
    """Add bold/italic runs to a docx paragraph based on **bold**/*italic* markdown."""
    pattern = re.compile(r"(\*\*.+?\*\*|__.+?__|\*.+?\*|_.+?_)")
    for part in pattern.split(text):
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            paragraph.add_run(part[2:-2]).bold = True
        elif part.startswith("__") and part.endswith("__"):
            paragraph.add_run(part[2:-2]).bold = True
        elif part.startswith("*") and part.endswith("*"):
            paragraph.add_run(part[1:-1]).italic = True
        elif part.startswith("_") and part.endswith("_"):
            paragraph.add_run(part[1:-1]).italic = True
        else:
            paragraph.add_run(part)


def _build_docx(markdown_text: str) -> bytes:
    doc = Document()
    for block in _parse_markdown_blocks(markdown_text):
        t = block["type"]
        if t == "blank":
            continue
        elif t == "heading":
            doc.add_heading(block["text"], level=min(block["level"], 9))
        elif t == "bullet":
            _add_inline_runs(doc.add_paragraph(style="List Bullet"), block["text"])
        elif t == "numbered":
            _add_inline_runs(doc.add_paragraph(style="List Number"), block["text"])
        elif t == "image":
            try:
                doc.add_picture(io.BytesIO(block["data"]), width=Inches(4))
            except Exception:
                doc.add_paragraph(f"[image: {block['alt']}]")
        else:
            _add_inline_runs(doc.add_paragraph(), block["text"])
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.read()


def _inline_to_html(text: str) -> str:
    text = text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    text = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", text)
    text = re.sub(r"__(.+?)__", r"<b>\1</b>", text)
    text = re.sub(r"(?<!\*)\*([^*]+?)\*(?!\*)", r"<i>\1</i>", text)
    text = re.sub(r"(?<!_)_([^_]+?)_(?!_)", r"<i>\1</i>", text)
    return text


def _build_pdf(markdown_text: str) -> bytes:
    pdf = FPDF()
    pdf.add_page()
    pdf.set_font("Helvetica", size=11)
    for block in _parse_markdown_blocks(markdown_text):
        t = block["type"]
        if t == "blank":
            pdf.ln(4)
            continue
        if t == "image":
            try:
                pdf.image(io.BytesIO(block["data"]), w=120)
                pdf.set_x(pdf.l_margin)
                pdf.ln(4)
            except Exception:
                pdf.multi_cell(0, 6, f"[image: {block['alt']}]")
                pdf.set_x(pdf.l_margin)
            continue

        safe_text = block["text"].encode("latin-1", "replace").decode("latin-1")
        html_line = _inline_to_html(safe_text)
        if t == "heading":
            level = min(block["level"], 6)
            html_line = f"<h{level}>{html_line}</h{level}>"
        elif t == "bullet":
            html_line = f"<ul><li>{html_line}</li></ul>"
        elif t == "numbered":
            html_line = f"<ol><li>{html_line}</li></ol>"
        else:
            html_line = f"<p>{html_line}</p>"

        try:
            pdf.write_html(html_line)
        except Exception:
            pdf.multi_cell(0, 6, safe_text)
        pdf.set_x(pdf.l_margin)  # reset x, otherwise width shrinks on each subsequent line
    return bytes(pdf.output())


# Explicit fallback in case the CORS middleware doesn't intercept the preflight.
@app.options("/export/{fmt}")
def export_options(fmt: str):
    return Response(
        status_code=200,
        headers={
            "Access-Control-Allow-Origin": "*",
            "Access-Control-Allow-Methods": "POST, OPTIONS",
            "Access-Control-Allow-Headers": "*",
        },
    )


@app.post("/export/{fmt}")
def export(fmt: str, req: ExportRequest):
    if fmt == "docx":
        content = _build_docx(req.markdown)
        media_type = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        ext = "docx"
    elif fmt == "pdf":
        content = _build_pdf(req.markdown)
        media_type = "application/pdf"
        ext = "pdf"
    else:
        return Response(content='{"error": "format must be docx or pdf"}', status_code=400, media_type="application/json")

    return Response(
        content=content,
        media_type=media_type,
        headers={
            "Content-Disposition": f'attachment; filename="{req.filename}.{ext}"',
            "Access-Control-Allow-Origin": "*",
        },
    )
