# Docker image for Railway, Render, Fly.io, HF Spaces, and VPS deployments
FROM python:3.11-slim

ENV PYTHONUNBUFFERED=1 \
    HOME=/tmp

# LibreOffice, OCR engines, broad Unicode coverage, and an Amiri Arabic font.
# Debian Trixie packages the Amiri font as fonts-hosny-amiri.
RUN apt-get update && apt-get install -y --no-install-recommends \
        libreoffice \
        tesseract-ocr \
        tesseract-ocr-all \
        fonts-noto \
        fonts-noto-cjk \
        fonts-noto-core \
        fonts-noto-ui-core \
        fonts-hosny-amiri \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /app

COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY bot.py .

# Set BOT_TOKEN as a private Railway service variable.
CMD ["python", "bot.py"]
