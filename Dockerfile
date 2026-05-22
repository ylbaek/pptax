FROM python:3.11-slim

WORKDIR /app

RUN apt-get update && apt-get install -y --no-install-recommends gcc \
    && rm -rf /var/lib/apt/lists/*

# Python 패키지
COPY web/backend/requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

# 앱 소스
COPY catalog/     ./catalog/
COPY template/    ./template/
COPY web/backend/ ./web/backend/

# 환경 설정
ENV CATALOG_DIR=/app/catalog
ENV TEMPLATE_DIR=/app/template
ENV PYTHONIOENCODING=utf-8

WORKDIR /app/web/backend

EXPOSE 8000

CMD ["uvicorn", "main:app", "--host", "0.0.0.0", "--port", "8000"]
