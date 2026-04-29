FROM python:3.10-slim

WORKDIR /app

# 系統依賴
RUN apt-get update && apt-get install -y \
    libglib2.0-0 libsm6 libxext6 libxrender-dev libgomp1 \
    libgl1 \
    && rm -rf /var/lib/apt/lists/*

# 升級 pip
RUN pip install --no-cache-dir --upgrade pip

# 先裝 PaddlePaddle（CPU 版，避免拉到 GPU 版）
RUN pip install --no-cache-dir paddlepaddle==3.3.1

# 裝其他套件
COPY requirements_server.txt .
RUN pip install --no-cache-dir -r requirements_server.txt

# 預先下載 OCR 模型（避免冷啟動時才下載）
RUN python -c "from paddleocr import PaddleOCR; PaddleOCR(use_textline_orientation=True, lang='ch')"

# 複製應用程式
COPY app.py product_names.py ./

ENV PORT=8080
EXPOSE 8080

CMD ["gunicorn", "--bind", "0.0.0.0:8080", "--timeout", "120", "--workers", "1", "app:app"]
