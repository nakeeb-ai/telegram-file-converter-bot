# صورة جاهزة للنشر في أي مكان يدعم Docker (Railway, Render, Fly.io, HF Spaces, VPS)
FROM python:3.11-slim

ENV PYTHONUNBUFFERED=1 \
    HOME=/tmp

# LibreOffice + كل لغات Tesseract + خطوط Noto لكل لغات العالم
RUN apt-get update && apt-get install -y --no-install-recommends \
        libreoffice \
        tesseract-ocr \
        tesseract-ocr-all \
        fonts-noto \
        fonts-noto-cjk \
        fonts-noto-core \
        fonts-noto-naskh-arabic \
        fonts-noto-ui-core \
        fonts-amiri \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /app

COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY bot.py .

# التوكن يُمرَّر كمتغير بيئة: BOT_TOKEN
CMD ["python", "bot.py"]
