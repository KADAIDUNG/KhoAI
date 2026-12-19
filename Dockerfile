FROM python:3.12-slim

# Tạo user chuẩn UID 1000 cho Hugging Face Spaces (Docker Free 16GB RAM)
RUN useradd -m -u 1000 user
ENV HOME=/home/user \
    PATH=/home/user/.local/bin:$PATH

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

COPY --chown=user:user app ./app
COPY --chown=user:user static ./static
COPY --chown=user:user data/google_sheets.json ./data/google_sheets.json
COPY --chown=user:user data/drive_mirror.json ./data/drive_mirror.json

RUN mkdir -p /app/data/excel /app/data/gsheets /app/data/sop /app/data/skills /app/data/drive_cache /home/user/.config/rclone \
    && chown -R user:user /app /home/user

USER user

ENV PORT=7860
EXPOSE 7860

CMD ["sh", "-c", "while true; do uvicorn app.main:app --host 0.0.0.0 --port ${PORT:-7860}; sleep 1; done"]
