from fastapi import FastAPI, UploadFile, Response
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel
from markitdown import MarkItDown
from docx import Document
from fpdf import FPDF
import tempfile, shutil, os, io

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
    lines = req.markdown.splitlines()

    if fmt == "docx":
        doc = Document()
        for line in lines:
            doc.add_paragraph(line)
        buf = io.BytesIO()
        doc.save(buf)
        buf.seek(0)
        media_type = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        ext = "docx"
        content = buf.read()
    elif fmt == "pdf":
        pdf = FPDF()
        pdf.add_page()
        pdf.set_font("Helvetica", size=11)
        for line in lines:
            safe_line = line.encode("latin-1", "replace").decode("latin-1")
            if not safe_line.strip():
                pdf.ln(6)  # blank line -> just move down, don't call multi_cell on empty string
            else:
                pdf.multi_cell(0, 6, safe_line)
                pdf.set_x(pdf.l_margin)  # reset x, otherwise width shrinks on each subsequent line
        media_type = "application/pdf"
        ext = "pdf"
        content = bytes(pdf.output())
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
