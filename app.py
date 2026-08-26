from fastapi import FastAPI, UploadFile
from markitdown import MarkItDown
import tempfile, shutil, os

app = FastAPI()
md = MarkItDown()


@app.get("/")
def health():
    return {"status": "ok"}


@app.post("/convert")
async def convert(file: UploadFile):
    with tempfile.NamedTemporaryFile(delete=False, suffix=file.filename) as tmp:
        shutil.copyfileobj(file.file, tmp)
        tmp_path = tmp.name
    result = md.convert(tmp_path)
    os.remove(tmp_path)
    return {"markdown": result.markdown}
