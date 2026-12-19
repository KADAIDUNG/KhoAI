FROM python:3.12-slim

WORKDIR /app

# Cài rclone để kéo dữ liệu tự động từ Google Drive KhoAI (1_bCTYGesPqtE10zDbNAgW3E00-V-HS-s)
RUN apt-get update && apt-get install -y --no-install-recommends curl unzip ca-certificates \
    && curl -fsSL https://downloads.rclone.org/rclone-current-linux-amd64.zip -o /tmp/rclone.zip \
    && unzip -q /tmp/rclone.zip -d /tmp/rclone_ext \
    && mv /tmp/rclone_ext/*/rclone /usr/local/bin/rclone \
    && chmod +x /usr/local/bin/rclone \
    && rm -rf /tmp/rclone.zip /tmp/rclone_ext /var/lib/apt/lists/*

COPY requirements-cloud.txt .
RUN pip install --no-cache-dir -r requirements-cloud.txt

COPY app ./app
COPY static ./static
COPY data/google_sheets.json ./data/google_sheets.json
COPY data/ai_memory.json ./data/ai_memory.json
COPY data/drive_mirror.json ./data/drive_mirror.json

ENV PORT=8000
EXPOSE 8000

CMD ["sh", "-c", "uvicorn app.main:app --host 0.0.0.0 --port ${PORT:-8000}"]
