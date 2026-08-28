from fastapi import FastAPI, UploadFile, Response
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel
from typing import Optional, Dict
from markitdown import MarkItDown
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from fpdf import FPDF
import tempfile, shutil, os, io, re, base64, subprocess, uuid
import requests

app = FastAPI()
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

# Google shows an EU cookie-consent page instead of the real YouTube page when
# no consent cookie is present (common on EU-region cloud hosts) -- this cookie
# tells Google consent was already given, so we get the actual video page/transcript.
_yt_session = requests.Session()
_yt_session.headers.update({
    "Accept-Language": "en-US,en;q=0.9",
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    ),
})
_yt_session.cookies.set("CONSENT", "YES+1", domain=".youtube.com")
_yt_session.cookies.set("CONSENT", "YES+1", domain=".google.com")

md = MarkItDown(requests_session=_yt_session)


_STEP_HEADING_RE = re.compile(r"^Step\s+\d+\b")
_MULTISPACE_RE = re.compile(r" {2,}|\t")


def _looks_like_heading(stripped: str) -> bool:
    if _STEP_HEADING_RE.match(stripped):
        return True
    words = stripped.split()
    if not (1 <= len(words) <= 10):
        return False
    # Title-case-ish: most words start with a capital letter (allow short
    # connector words like "the"/"a"/"of" to be lowercase, as real headings do).
    capitalized = sum(1 for w in words if w[:1].isupper())
    return capitalized / len(words) >= 0.6


def _recover_structure(markdown_text: str) -> str:
    """Best-effort recovery of headings/tables that the source converter (mammoth)
    couldn't detect because the Word document used direct/manual formatting
    (bold+bigger font) instead of named Heading styles -- mammoth (and therefore
    MarkItDown) only maps *named* paragraph styles to markdown headings, so
    manually-bolded "headings" and pipe-less tables get flattened to plain text."""
    lines = markdown_text.splitlines()
    out = []
    n = len(lines)
    i = 0
    while i < n:
        line = lines[i]
        stripped = line.strip()

        # Heading heuristic: a short, isolated, title-case-ish line (blank line
        # before and after, no ending punctuation, no existing markdown markup)
        # is very likely a heading whose style info was lost during conversion.
        prev_blank = i == 0 or not lines[i - 1].strip()
        next_blank = i + 1 >= n or not lines[i + 1].strip()
        if (
            stripped
            and prev_blank
            and next_blank
            and len(stripped) <= 70
            and not stripped.startswith(("#", "-", "*", "|", ">", "```"))
            and not stripped[-1] in ".,:;"
            and _looks_like_heading(stripped)
        ):
            out.append(f"## {stripped}")
            i += 1
            continue

        # Table heuristic: 2+ consecutive non-blank lines with no "|" but a
        # consistent number of columns split on runs of 2+ spaces (common when
        # a Word table's cells get flattened to space-separated plain text).
        if stripped and "|" not in stripped and _MULTISPACE_RE.search(stripped):
            probe = i
            candidate_rows = []
            while probe < n and lines[probe].strip() and "|" not in lines[probe]:
                cells = [c.strip() for c in _MULTISPACE_RE.split(lines[probe].strip()) if c.strip()]
                if len(cells) < 2:
                    break
                candidate_rows.append(cells)
                probe += 1
            col_count = len(candidate_rows[0]) if candidate_rows else 0
            if len(candidate_rows) >= 2 and all(len(r) == col_count for r in candidate_rows):
                out.append("| " + " | ".join(candidate_rows[0]) + " |")
                out.append("|" + "---|" * col_count)
                for row in candidate_rows[1:]:
                    out.append("| " + " | ".join(row) + " |")
                i = probe
                continue

        out.append(line)
        i += 1
    return "\n".join(out)


@app.get("/")
def health():
    return {"status": "ok"}

def _docx_to_markdown(path: str) -> str:
    """Convert a .docx straight from its XML structure (python-docx) instead of
    via MarkItDown/mammoth's HTML round-trip -- mammoth's plain-text table
    flattening loses cell boundaries when cells are single words (no reliable
    delimiter left to split on), whereas python-docx gives exact cell text."""
    doc = Document(path)
    body = doc.element.body
    lines = []
    for child in body.iterchildren():
        tag = child.tag.rsplit("}", 1)[-1]
        if tag == "p":
            para = next((p for p in doc.paragraphs if p._p is child), None)
            if para is None:
                continue
            text = para.text.strip()
            if not text:
                lines.append("")
                continue
            style = (para.style.name or "").lower() if para.style else ""
            heading_match = re.match(r"heading\s*(\d)", style)
            if heading_match:
                level = min(int(heading_match.group(1)), 6)
                lines.append(f"{'#' * level} {text}")
            elif style == "title":
                lines.append(f"# {text}")
            else:
                is_bold = bool(para.runs) and all(
                    r.bold or not r.text.strip() for r in para.runs
                )
                lines.append(f"**{text}**" if is_bold else text)
            lines.append("")
        elif tag == "tbl":
            table = next((t for t in doc.tables if t._tbl is child), None)
            if table is None or not table.rows:
                continue
            # Multi-paragraph cells contain literal "\n"s and may contain "|" --
            # both would corrupt the single-line pipe-table row syntax below.
            def _clean_cell(raw: str) -> str:
                return raw.strip().replace("\n", " ").replace("|", "\\|")

            rows = [[_clean_cell(cell.text) for cell in row.cells] for row in table.rows]
            columns = max(len(r) for r in rows)
            rows = [(r + [""] * columns)[:columns] for r in rows]
            lines.append("| " + " | ".join(rows[0]) + " |")
            lines.append("|" + "---|" * columns)
            for row in rows[1:]:
                lines.append("| " + " | ".join(row) + " |")
            lines.append("")
    return "\n".join(lines)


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
    if (file.filename or "").lower().endswith(".docx"):
        markdown_text = _docx_to_markdown(tmp_path)
    else:
        result = md.convert(tmp_path)
        markdown_text = _recover_structure(result.markdown)
    os.remove(tmp_path)
    return {"markdown": markdown_text}


class ConvertUrlRequest(BaseModel):
    url: str


_YOUTUBE_ID_RE = re.compile(
    r"(?:youtube\.com/(?:watch\?v=|shorts/|embed/)|youtu\.be/)([\w-]{11})"
)


def _extract_youtube_id(url: str) -> Optional[str]:
    match = _YOUTUBE_ID_RE.search(url)
    return match.group(1) if match else None


def _convert_youtube(video_id: str) -> str:
    """Build markdown from oEmbed metadata + transcript, bypassing page-scraping
    (YouTube serves cloud/datacenter IPs a stripped-down page with no metadata)."""
    parts = ["# YouTube"]

    try:
        oembed = _yt_session.get(
            "https://www.youtube.com/oembed",
            params={"url": f"https://www.youtube.com/watch?v={video_id}", "format": "json"},
            timeout=10,
        )
        if oembed.ok:
            info = oembed.json()
            title = info.get("title")
            author = info.get("author_name")
            if title:
                parts.append(f"\n## {title}\n")
            if author:
                parts.append(f"- **Channel:** {author}\n")
    except Exception:
        pass

    try:
        from youtube_transcript_api import YouTubeTranscriptApi

        api = YouTubeTranscriptApi()
        transcript = api.fetch(video_id)
        text = " ".join(snippet.text for snippet in transcript.snippets)
        parts.append(f"\n### Transcript\n{text}\n")
    except Exception as exc:
        parts.append(f"\n### Transcript\n(unavailable: {exc})\n")

    return "\n".join(parts)


# Explicit fallback in case the CORS middleware doesn't intercept the preflight.
@app.options("/convert-url")
def convert_url_options():
    return Response(
        status_code=200,
        headers={
            "Access-Control-Allow-Origin": "*",
            "Access-Control-Allow-Methods": "POST, OPTIONS",
            "Access-Control-Allow-Headers": "*",
        },
    )


@app.post("/convert-url")
def convert_url(req: ConvertUrlRequest):
    """Convert a web page or YouTube URL to markdown."""
    video_id = _extract_youtube_id(req.url)
    if video_id:
        return {"markdown": _convert_youtube(video_id)}
    try:
        result = md.convert(req.url)
    except Exception as exc:
        return Response(
            content=f'{{"error": {str(exc)!r}}}',
            status_code=400,
            media_type="application/json",
            headers={"Access-Control-Allow-Origin": "*"},
        )
    return {"markdown": _recover_structure(result.markdown)}


# Explicit fallback in case the CORS middleware doesn't intercept the preflight.
@app.options("/convert-to-pdf")
def convert_to_pdf_options():
    return Response(
        status_code=200,
        headers={
            "Access-Control-Allow-Origin": "*",
            "Access-Control-Allow-Methods": "POST, OPTIONS",
            "Access-Control-Allow-Headers": "*",
        },
    )


@app.post("/convert-to-pdf")
async def convert_to_pdf(file: UploadFile):
    """Byte-faithful conversion (original layout/fonts/spacing) via LibreOffice headless,
    as opposed to /convert + /export/pdf which round-trips through markdown and loses fidelity."""
    work_dir = os.path.join(tempfile.gettempdir(), f"lo_{uuid.uuid4().hex}")
    os.makedirs(work_dir, exist_ok=True)
    original_name = file.filename or "document"
    src_path = os.path.join(work_dir, original_name)
    try:
        with open(src_path, "wb") as f:
            shutil.copyfileobj(file.file, f)

        proc = subprocess.run(
            ["soffice", "--headless", "--norestore", "--convert-to", "pdf", "--outdir", work_dir, src_path],
            capture_output=True,
            timeout=120,
        )
        pdf_name = os.path.splitext(original_name)[0] + ".pdf"
        pdf_path = os.path.join(work_dir, pdf_name)
        if proc.returncode != 0 or not os.path.exists(pdf_path):
            error_detail = proc.stderr.decode("utf-8", "replace") or proc.stdout.decode("utf-8", "replace")
            return Response(
                content=f'{{"error": "conversion failed", "detail": {error_detail!r}}}',
                status_code=500,
                media_type="application/json",
                headers={"Access-Control-Allow-Origin": "*"},
            )

        with open(pdf_path, "rb") as f:
            pdf_bytes = f.read()

        return Response(
            content=pdf_bytes,
            media_type="application/pdf",
            headers={
                "Content-Disposition": f'attachment; filename="{pdf_name}"',
                "Access-Control-Allow-Origin": "*",
            },
        )
    finally:
        shutil.rmtree(work_dir, ignore_errors=True)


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
_BULLET_RE = re.compile(r"^(\s*)[-*+]\s+(.*)$")
_NUMBERED_RE = re.compile(r"^(\s*)\d+[.)]\s+(.*)$")
_QUOTE_RE = re.compile(r"^>\s?(.*)$")
_RULE_RE = re.compile(r"^(-{3,}|\*{3,}|_{3,})$")
_FENCE_RE = re.compile(r"^```\s*(\w+)?\s*$")
_TABLE_SEP_RE = re.compile(r"^\s*\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)*\|?\s*$")


def _split_table_row(line: str):
    line = line.strip()
    if line.startswith("|"):
        line = line[1:]
    if line.endswith("|") and not line.endswith("\\|"):
        line = line[:-1]
    # Split on unescaped "|" so cells containing "\|" (a literal pipe) aren't
    # shredded into extra empty columns.
    cells = re.split(r"(?<!\\)\|", line)
    return [c.strip().replace("\\|", "|") for c in cells]


def _looks_like_table_row(line: str) -> bool:
    stripped = line.strip()
    return stripped.count("|") >= 1 and not _RULE_RE.match(stripped)


def _parse_markdown_blocks(markdown_text: str):
    """Split markdown into blocks: heading / bullet / numbered / quote / rule / code / table / image / paragraph / blank."""
    lines = markdown_text.splitlines()
    blocks = []
    i = 0
    n = len(lines)
    while i < n:
        raw = lines[i]
        stripped = raw.strip()

        if not stripped:
            blocks.append({"type": "blank"})
            i += 1
            continue

        fence_m = _FENCE_RE.match(stripped)
        if fence_m:
            language = fence_m.group(1)
            code_lines = []
            i += 1
            while i < n and not lines[i].strip().startswith("```"):
                code_lines.append(lines[i])
                i += 1
            i += 1  # skip closing fence
            blocks.append({"type": "code", "text": "\n".join(code_lines), "language": language})
            continue

        if "|" in stripped and i + 1 < n and _TABLE_SEP_RE.match(lines[i + 1].strip()):
            header = _split_table_row(stripped)
            i += 2
            rows = []
            while i < n and lines[i].strip() and "|" in lines[i]:
                rows.append(_split_table_row(lines[i]))
                i += 1
            blocks.append({"type": "table", "header": header, "rows": rows})
            continue

        # Headerless table: no "---" separator row, but 2+ consecutive
        # pipe-delimited lines with a consistent column count (common in
        # tables emitted from CSV/Excel sources without GFM alignment rows).
        if (
            "|" in stripped
            and stripped.count("|") >= 1
            and i + 1 < n
            and _looks_like_table_row(lines[i + 1])
        ):
            probe = i
            candidate_rows = []
            while probe < n and lines[probe].strip() and _looks_like_table_row(lines[probe]):
                candidate_rows.append(_split_table_row(lines[probe]))
                probe += 1
            col_count = len(candidate_rows[0])
            if len(candidate_rows) >= 2 and col_count > 1 and all(
                len(r) == col_count for r in candidate_rows
            ):
                blocks.append(
                    {"type": "table", "header": candidate_rows[0], "rows": candidate_rows[1:]}
                )
                i = probe
                continue

        m = _IMG_RE.match(stripped)
        if m:
            blocks.append({"type": "image", "alt": m.group(1), "data": base64.b64decode(m.group(3))})
            i += 1
            continue

        m = _HEADING_RE.match(stripped)
        if m:
            blocks.append({"type": "heading", "level": len(m.group(1)), "text": m.group(2)})
            i += 1
            continue

        if _RULE_RE.match(stripped):
            blocks.append({"type": "rule"})
            i += 1
            continue

        m = _QUOTE_RE.match(stripped)
        if m:
            blocks.append({"type": "quote", "text": m.group(1)})
            i += 1
            continue

        m = _BULLET_RE.match(raw)
        if m:
            blocks.append({"type": "bullet", "text": m.group(2), "depth": min(5, len(m.group(1)) // 2)})
            i += 1
            continue

        m = _NUMBERED_RE.match(raw)
        if m:
            blocks.append({"type": "numbered", "text": m.group(2), "depth": min(5, len(m.group(1)) // 2)})
            i += 1
            continue

        blocks.append({"type": "paragraph", "text": stripped})
        i += 1
    return blocks


_STYLE_TAG_RE = re.compile(r"\{\{style([^}]*)\}\}(.*?)\{\{/style\}\}")
_BOLD_ITALIC_RE = re.compile(r"(\*\*.+?\*\*|__.+?__|\*.+?\*|_.+?_)")
_LINK_RE = re.compile(r"\[([^\]]+)\]\(([^)]+)\)")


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


def _split_links(text: str):
    """Split out [text](href) links, still applying bold/italic within each chunk."""
    segments = []
    pos = 0
    for m in _LINK_RE.finditer(text):
        if m.start() > pos:
            segments.extend(_split_bold_italic(text[pos:m.start()]))
        for seg in _split_bold_italic(m.group(1)):
            seg["href"] = m.group(2)
            segments.append(seg)
        pos = m.end()
    if pos < len(text):
        segments.extend(_split_bold_italic(text[pos:]))
    for seg in segments:
        seg.setdefault("href", None)
    return segments


def _parse_inline_segments(text: str):
    """Split a line into styled segments honoring {{style font=.. size=.. color=..}}..{{/style}}, [links](url), **bold**/*italic*."""
    segments = []
    pos = 0
    for m in _STYLE_TAG_RE.finditer(text):
        if m.start() > pos:
            segments.extend(_split_links(text[pos:m.start()]))
        attrs = _parse_style_attrs(m.group(1))
        for seg in _split_links(m.group(2)):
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
        segments.extend(_split_links(text[pos:]))
    for seg in segments:
        seg.setdefault("font", None)
        seg.setdefault("size", None)
        seg.setdefault("color", None)
        seg.setdefault("href", None)
    return segments


def _apply_docx_run_style(run, seg, default_font=None, default_size=None, default_color=None):
    font_name = seg["font"] or default_font
    size = seg["size"] or default_size
    color = seg["color"] or ("0563C1" if seg.get("href") else default_color)
    if seg["bold"]:
        run.bold = True
    if seg["italic"]:
        run.italic = True
    if seg.get("href"):
        run.underline = True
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


def _add_hyperlink(paragraph, text: str, href: str):
    """Insert a real clickable hyperlink run into a docx paragraph (python-docx has no built-in helper for this)."""
    part = paragraph.part
    r_id = part.relate_to(href, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    rpr.append(color)
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    rpr.append(underline)
    new_run.append(rpr)
    text_el = OxmlElement("w:t")
    text_el.text = text
    new_run.append(text_el)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def _add_styled_runs(paragraph, text: str, default_font=None, default_size=None, default_color=None):
    """Add runs to a docx paragraph, applying inline {{style}} overrides, links, and doc-level defaults."""
    for seg in _parse_inline_segments(text):
        if not seg["text"]:
            continue
        if seg.get("href"):
            _add_hyperlink(paragraph, seg["text"], seg["href"])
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
            p.paragraph_format.left_indent = Inches(0.25 * block.get("depth", 0))
            _add_styled_runs(p, block["text"], default_font=font_family, default_size=font_size, default_color=text_color)
        elif t == "numbered":
            p = doc.add_paragraph(style="List Number")
            p.paragraph_format.left_indent = Inches(0.25 * block.get("depth", 0))
            _add_styled_runs(p, block["text"], default_font=font_family, default_size=font_size, default_color=text_color)
        elif t == "quote":
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.4)
            _add_styled_runs(p, block["text"], default_font=font_family, default_size=font_size, default_color=text_color or "595959")
            for run in p.runs:
                run.italic = True
        elif t == "rule":
            doc.add_paragraph("\u2500" * 40)
        elif t == "code":
            for line in block["text"].split("\n"):
                p = doc.add_paragraph()
                run = p.add_run(line or " ")
                run.font.name = "Courier New"
                run.font.size = Pt(10)
        elif t == "table":
            columns = max(len(block["header"]), max((len(r) for r in block["rows"]), default=0), 1)
            table = doc.add_table(rows=1, cols=columns)
            table.style = "Light Grid Accent 1"
            for idx, cell_text in enumerate(block["header"]):
                if idx < columns:
                    cell_p = table.rows[0].cells[idx].paragraphs[0]
                    _add_styled_runs(cell_p, cell_text, default_font=font_family)
                    for run in cell_p.runs:
                        run.bold = True
            for row in block["rows"]:
                cells = table.add_row().cells
                for idx, cell_text in enumerate(row):
                    if idx < columns:
                        _add_styled_runs(cells[idx].paragraphs[0], cell_text, default_font=font_family)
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
    color = seg["color"] or ("#2563eb" if seg.get("href") else None)
    if color:
        font_attrs.append(f'color="{color}"')
    if font_attrs:
        inner = f'<font {" ".join(font_attrs)}>{inner}</font>'
    if seg.get("href"):
        inner = f'<a href="{seg["href"]}">{inner}</a>'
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
    """Transliterate common typographic punctuation to ASCII, then drop any
    remaining emoji/symbols the core PDF fonts can't render (instead of '?')."""
    replacements = {
        "\u2014": "-", "\u2013": "-",  # em dash, en dash
        "\u2192": "->", "\u2190": "<-", "\u2194": "<->",  # arrows
        "\u2018": "'", "\u2019": "'",  # curly single quotes
        "\u201c": '"', "\u201d": '"',  # curly double quotes
        "\u2026": "...",  # ellipsis
        "\u2022": "-",  # bullet
        "\u00a0": " ",  # non-breaking space
    }
    for src, dst in replacements.items():
        text = text.replace(src, dst)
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
    PARAGRAPH_LINE_HEIGHT = 1.4  # spacing between wrapped lines within a paragraph, not between blocks

    pdf = FPDF()
    pdf.set_margins(20, 18, 20)
    pdf.set_auto_page_break(auto=True, margin=18)
    pdf.add_page()
    try:
        pdf.set_font(base_font, size=base_size)
    except Exception:
        base_font = "Helvetica"
        pdf.set_font(base_font, size=base_size)

    # Track running counters per indent depth so numbered lists count 1, 2, 3...
    # instead of resetting to "1." on every line.
    numbered_counters: Dict[int, int] = {}

    for block in _parse_markdown_blocks(markdown_text):
        t = block["type"]
        if t != "numbered":
            numbered_counters.clear()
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

        if t == "rule":
            y = pdf.get_y()
            pdf.line(pdf.l_margin, y, pdf.w - pdf.r_margin, y)
            pdf.ln(6)
            continue

        if t == "code":
            pdf.set_font("Courier", size=9.5)
            for line in _strip_unsupported_chars(block["text"]).split("\n"):
                pdf.multi_cell(0, 5, line or " ")
                pdf.set_x(pdf.l_margin)
            pdf.set_font(base_font, size=base_size)
            pdf.ln(3)
            continue

        if t == "table":
            columns = max(len(block["header"]), max((len(r) for r in block["rows"]), default=0), 1)
            padded_rows = [
                (row + [""] * columns)[:columns] for row in block["rows"]
            ]
            header = (block["header"] + [""] * columns)[:columns]
            try:
                # fpdf2's table() wraps long cell content onto multiple lines
                # and auto-grows row height, instead of pdf.cell()'s fixed
                # height that let overflowing text bleed into the next column.
                with pdf.table(
                    col_widths=None,
                    text_align="LEFT",
                    line_height=6,
                ) as fpdf_table:
                    header_row = fpdf_table.row()
                    for cell in header:
                        header_row.cell(_strip_unsupported_chars(cell))
                    for row in padded_rows:
                        table_row = fpdf_table.row()
                        for cell in row:
                            table_row.cell(_strip_unsupported_chars(cell))
            except Exception:
                # Fallback: manual wrapped rendering if pdf.table() is unavailable.
                col_width = (pdf.w - pdf.l_margin - pdf.r_margin) / columns
                pdf.set_font(base_font, "B", 10)
                for cell in header:
                    pdf.multi_cell(col_width, 6, _strip_unsupported_chars(cell), border=1, new_x="RIGHT", new_y="TOP", max_line_height=6)
                pdf.ln(6)
                pdf.set_x(pdf.l_margin)
                pdf.set_font(base_font, size=10)
                for row in padded_rows:
                    pdf.set_x(pdf.l_margin)
                    for cell in row:
                        pdf.multi_cell(col_width, 6, _strip_unsupported_chars(cell), border=1, new_x="RIGHT", new_y="TOP", max_line_height=6)
                    pdf.ln(6)
                    pdf.set_x(pdf.l_margin)
            pdf.set_font(base_font, size=base_size)
            pdf.ln(3)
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
            depth = block.get("depth", 0)
            # Manual marker + indent (instead of <ul><li>) avoids fpdf2's list-item
            # margins stacking with our own indent and drifting out of alignment.
            indent = "&nbsp;&nbsp;&nbsp;&nbsp;" * depth
            html_line = f'<p align="L" style="line-height: {PARAGRAPH_LINE_HEIGHT};">{indent}-&nbsp;{html_line}</p>'
        elif t == "numbered":
            html_line = _line_to_html(safe_text, default_font=font_family, default_size=str(base_size), default_color=text_color)
            depth = block.get("depth", 0)
            numbered_counters[depth] = numbered_counters.get(depth, 0) + 1
            for deeper in [d for d in numbered_counters if d > depth]:
                del numbered_counters[deeper]
            indent = "&nbsp;&nbsp;&nbsp;&nbsp;" * depth
            html_line = f'<p align="L" style="line-height: {PARAGRAPH_LINE_HEIGHT};">{indent}{numbered_counters[depth]}.&nbsp;{html_line}</p>'
        elif t == "quote":
            html_line = _line_to_html(safe_text, default_font=font_family, default_size=str(base_size), default_color=text_color or "#595959")
            html_line = f'<p align="L" style="line-height: {PARAGRAPH_LINE_HEIGHT};">&nbsp;&nbsp;| {html_line}</p>'
        else:
            html_line = _line_to_html(safe_text, default_font=font_family, default_size=str(base_size), default_color=text_color)
            html_line = f'<p align="L" style="line-height: {PARAGRAPH_LINE_HEIGHT};">{html_line}</p>'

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
