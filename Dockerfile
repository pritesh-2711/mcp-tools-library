FROM python:3.12-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1

WORKDIR /app

RUN apt-get update \
    && apt-get install -y --no-install-recommends build-essential curl \
    libreoffice-calc libreoffice-impress libreoffice-writer libreoffice-script-provider-python \
    tesseract-ocr tesseract-ocr-hin fonts-noto-core \
    && rm -rf /var/lib/apt/lists/*

COPY pyproject.toml README.md ./
COPY mcp_server.py ./
COPY server ./server

RUN pip install --no-cache-dir .

CMD ["python", "mcp_server.py"]
