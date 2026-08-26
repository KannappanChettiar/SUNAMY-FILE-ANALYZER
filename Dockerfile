FROM python:3.11-slim
WORKDIR /app
RUN pip install 'markitdown[all]' fastapi uvicorn python-multipart python-docx fpdf2
COPY app.py .
CMD uvicorn app:app --host 0.0.0.0 --port $PORT
