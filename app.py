from fastapi import FastAPI, UploadFile, Response
from fastapi.middleware.cors import CORSMiddleware
from markitdown import MarkItDown
import tempfile, shutil, os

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
