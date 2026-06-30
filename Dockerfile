FROM python:3.12-slim-bookworm

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    DATABASE_PATH=/data/app.db \
    WORK_ROOT=/work/jobs \
    RETENTION_HOURS=24 \
    MAX_UPLOAD_MB=20 \
    SECURE_COOKIE=1

RUN apt-get update && apt-get install -y --no-install-recommends \
    libreoffice-writer libreoffice-calc fonts-dejavu-core fonts-liberation \
    fonts-noto-core fonts-noto-extra curl \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY webapp ./webapp
COPY new_format ./new_format

RUN mkdir -p /data /work/jobs && \
    useradd --create-home --uid 10001 appuser && \
    chown -R appuser:appuser /app /data /work

USER appuser
EXPOSE 8000
HEALTHCHECK --interval=30s --timeout=5s --start-period=20s --retries=3 \
  CMD curl -fsS http://127.0.0.1:8000/health || exit 1

CMD ["uvicorn", "webapp.app.main:app", "--host", "0.0.0.0", "--port", "8000", "--proxy-headers"]
