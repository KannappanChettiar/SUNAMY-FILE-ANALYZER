from fastapi import FastAPI, UploadFile, Response
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel
from typing import Optional
from markitdown import MarkItDown
from docx import Document
from docx.shared import Inches, Pt, RGBColor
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
    # Document-level defaults. Any of these can be overridden per-section by
    # embedding {{style font=... size=... color=... bold italic}}text{{/style}} in the markdown.
    font_family: Optional[str] = None
    font_size: Optional[float] = None
    heading_color: Optional[str] = None
    text_color: Optional[str] = None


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


_STYLE_TAG_RE = re.compile(r"\{\{style([^}]*)\}\}(.*?)\{\{/style\}\}")
_BOLD_ITALIC_RE = re.compile(r"(\*\*.+?\*\*|__.+?__|\*.+?\*|_.+?_)")


def _parse_style_attrs(attrs_str: str) -> dict:
    """Parse `font=Arial size=16 color=#ff0000 bold italic` into a dict."""
    attrs = {}
    for m in re.finditer(r'(\w+)=("[^"]*"|\S+)', attrs_str):
        attrs[m.group(1).lower()] = m.group(2).strip('"')
    for flag in ("bold", "italic"):
        if re.search(rf"(?<![\w=]){flag}(?!=)", attrs_str):
            attrs[flag] = "true"
    return attrs


def _split_bold_italic(text: str):
    segments = []
    for part in _BOLD_ITALIC_RE.split(text):
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            segments.append({"text": part[2:-2], "bold": True, "italic": False})
        elif part.startswith("__") and part.endswith("__"):
            segments.append({"text": part[2:-2], "bold": True, "italic": False})
        elif part.startswith("*") and part.endswith("*"):
            segments.append({"text": part[1:-1], "bold": False, "italic": True})
        elif part.startswith("_") and part.endswith("_"):
            segments.append({"text": part[1:-1], "bold": False, "italic": True})
        else:
            segments.append({"text": part, "bold": False, "italic": False})
    return segments


def _parse_inline_segments(text: str):
    """Split a line into styled segments honoring {{style font=.. size=.. color=..}}..{{/style}} plus **bold**/*italic*."""
    segments = []
    pos = 0
    for m in _STYLE_TAG_RE.finditer(text):
        if m.start() > pos:
            segments.extend(_split_bold_italic(text[pos:m.start()]))
        attrs = _parse_style_attrs(m.group(1))
        for seg in _split_bold_italic(m.group(2)):
            seg["font"] = attrs.get("font")
            seg["size"] = attrs.get("size")
            seg["color"] = attrs.get("color")
            if attrs.get("bold"):
                seg["bold"] = True
            if attrs.get("italic"):
                seg["italic"] = True
            segments.append(seg)
        pos = m.end()
    if pos < len(text):
        segments.extend(_split_bold_italic(text[pos:]))
    for seg in segments:
        seg.setdefault("font", None)
        seg.setdefault("size", None)
        seg.setdefault("color", None)
    return segments


def _apply_docx_run_style(run, seg, default_font=None, default_size=None, default_color=None):
    font_name = seg["font"] or default_font
    size = seg["size"] or default_size
    color = seg["color"] or default_color
    if seg["bold"]:
        run.bold = True
    if seg["italic"]:
        run.italic = True
    if font_name:
        run.font.name = font_name
    if size:
        try:
            run.font.size = Pt(float(size))
        except ValueError:
            pass
    if color:
        try:
            run.font.color.rgb = RGBColor.from_string(str(color).lstrip("#").upper())
        except Exception:
            pass


def _add_styled_runs(paragraph, text: str, default_font=None, default_size=None, default_color=None):
    """Add runs to a docx paragraph, applying inline {{style}} overrides and doc-level defaults."""
    for seg in _parse_inline_segments(text):
        if not seg["text"]:
            continue
        run = paragraph.add_run(seg["text"])
        _apply_docx_run_style(run, seg, default_font, default_size, default_color)


def _build_docx(
    markdown_text: str,
    font_family: Optional[str] = None,
    font_size: Optional[float] = None,
    heading_color: Optional[str] = None,
    text_color: Optional[str] = None,
) -> bytes:
    doc = Document()
    if font_family or font_size:
        normal = doc.styles["Normal"]
        if font_family:
            normal.font.name = font_family
        if font_size:
            try:
                normal.font.size = Pt(float(font_size))
            except ValueError:
                pass

    for block in _parse_markdown_blocks(markdown_text):
        t = block["type"]
        if t == "blank":
            continue
        elif t == "heading":
            heading = doc.add_heading("", level=min(block["level"], 9))
            _add_styled_runs(heading, block["text"], default_font=font_family, default_color=heading_color)
        elif t == "bullet":
            p = doc.add_paragraph(style="List Bullet")
            _add_styled_runs(p, block["text"], default_font=font_family, default_size=font_size, default_color=text_color)
        elif t == "numbered":
            p = doc.add_paragraph(style="List Number")
            _add_styled_runs(p, block["text"], default_font=font_family, default_size=font_size, default_color=text_color)
        elif t == "image":
            try:
                doc.add_picture(io.BytesIO(block["data"]), width=Inches(4))
            except Exception:
                doc.add_paragraph(f"[image: {block['alt']}]")
        else:
            p = doc.add_paragraph()
            _add_styled_runs(p, block["text"], default_font=font_family, default_size=font_size, default_color=text_color)
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.read()


def _segment_to_html(seg: dict) -> str:
    inner = seg["text"].replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    if seg["bold"]:
        inner = f"<b>{inner}</b>"
    if seg["italic"]:
        inner = f"<i>{inner}</i>"
    font_attrs = []
    if seg["font"]:
        font_attrs.append(f'face="{seg["font"]}"')
    if seg["size"]:
        font_attrs.append(f'size="{seg["size"]}"')
    if seg["color"]:
        font_attrs.append(f'color="{seg["color"]}"')
    if font_attrs:
        inner = f'<font {" ".join(font_attrs)}>{inner}</font>'
    return inner


def _line_to_html(text: str, default_font=None, default_size=None, default_color=None) -> str:
    parts = []
    for seg in _parse_inline_segments(text):
        seg = dict(seg)
        seg["font"] = seg["font"] or default_font
        seg["size"] = seg["size"] or default_size
        seg["color"] = seg["color"] or default_color
        parts.append(_segment_to_html(seg))
    return "".join(parts)


def _strip_unsupported_chars(text: str) -> str:
    """Drop emoji/symbols the core PDF fonts can't render, instead of turning them into literal '?'."""
    return re.sub(r"[^\x00-\xFF]", "", text).strip()


def _build_pdf(
    markdown_text: str,
    font_family: Optional[str] = None,
    font_size: Optional[float] = None,
    heading_color: Optional[str] = None,
    text_color: Optional[str] = None,
) -> bytes:
    base_font = font_family or "Helvetica"
    base_size = int(font_size) if font_size else 11

    pdf = FPDF()
    pdf.set_margins(20, 18, 20)
    pdf.set_auto_page_break(auto=True, margin=18)
    pdf.add_page()
    try:
        pdf.set_font(base_font, size=base_size)
    except Exception:
        base_font = "Helvetica"
        pdf.set_font(base_font, size=base_size)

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

        safe_text = _strip_unsupported_chars(block["text"])
        if not safe_text:
            continue
        if t == "heading":
            level = min(block["level"], 6)
            # fpdf2's default <h1>-<h6> styling is dark red; force black unless caller overrides it.
            html_line = _line_to_html(safe_text, default_font=font_family, default_color=heading_color or "#000000")
            html_line = f'<h{level} align="L">{html_line}</h{level}>'
        elif t == "bullet":
            html_line = _line_to_html(safe_text, default_font=font_family, default_size=str(base_size), default_color=text_color)
            html_line = f'<ul><li align="L">{html_line}</li></ul>'
        elif t == "numbered":
            html_line = _line_to_html(safe_text, default_font=font_family, default_size=str(base_size), default_color=text_color)
            html_line = f'<ol><li align="L">{html_line}</li></ol>'
        else:
            html_line = _line_to_html(safe_text, default_font=font_family, default_size=str(base_size), default_color=text_color)
            html_line = f'<p align="J">{html_line}</p>'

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
    style_kwargs = dict(
        font_family=req.font_family,
        font_size=req.font_size,
        heading_color=req.heading_color,
        text_color=req.text_color,
    )
    if fmt == "docx":
        content = _build_docx(req.markdown, **style_kwargs)
        media_type = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        ext = "docx"
    elif fmt == "pdf":
        content = _build_pdf(req.markdown, **style_kwargs)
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
