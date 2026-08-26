FROM python:3.11-slim
WORKDIR /app
RUN apt-get update \
    && apt-get install -y --no-install-recommends libreoffice \
    && rm -rf /var/lib/apt/lists/*
RUN pip install 'markitdown[all]' fastapi uvicorn python-multipart python-docx fpdf2
COPY app.py .
CMD uvicorn app:app --host 0.0.0.0 --port $PORT
