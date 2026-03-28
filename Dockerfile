FROM python:3.11-slim

WORKDIR /app

# システム依存パッケージ (docling / pypdfium2 / Pillow が必要とするもの)
RUN apt-get update && apt-get install -y --no-install-recommends \
    libgl1 \
    libglib2.0-0 \
    && rm -rf /var/lib/apt/lists/*

# Python 依存関係のインストール
COPY pyproject.toml .
RUN pip install --no-cache-dir . && pip install --no-cache-dir pypdfium2

# ソースコードをコピー
COPY . .

EXPOSE 8000

CMD ["uvicorn", "src.web.app:app", "--host", "0.0.0.0", "--port", "8000"]
