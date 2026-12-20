FROM python:3.12-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    AI_PROVIDER=grok \
    GROK_MODEL=grok-4 \
    JOBS_DIR=/tmp/sow-mapper-jobs \
    PORT=8080

WORKDIR /app

COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY app ./app
COPY core ./core

RUN useradd --create-home --uid 1001 mapper \
    && mkdir -p /tmp/sow-mapper-jobs \
    && chown -R mapper:mapper /app /tmp/sow-mapper-jobs
USER mapper

EXPOSE 8080
CMD ["sh", "-c", "uvicorn app.main:app --host 0.0.0.0 --port ${PORT:-8080}"]
