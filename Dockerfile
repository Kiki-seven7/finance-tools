# Kiki 的工具箱 · 自托管镜像（Python 后端 + 5 个内置 Skill）
# 构建:   docker build -t kiki-workbench .
# 运行:   docker run -d --name kiki-workbench -p 8765:8765 -v kiki_data:/data kiki-workbench
# 国内网络可选构建参数:
#   docker build -t kiki-workbench \
#     --build-arg APT_MIRROR=mirrors.tuna.tsinghua.edu.cn \
#     --build-arg PIP_INDEX_URL=https://pypi.tuna.tsinghua.edu.cn/simple .
FROM python:3.12-slim

# 可选：APT 源镜像主机名（如 mirrors.tuna.tsinghua.edu.cn）与 pip 源地址
ARG APT_MIRROR=
ARG PIP_INDEX_URL=

ENV PYTHONUNBUFFERED=1 \
    PYTHONDONTWRITEBYTECODE=1 \
    DEBIAN_FRONTEND=noninteractive \
    KIKI_HOME=/data \
    KIKI_HOST=0.0.0.0 \
    KIKI_PORT=8765

# nodejs: 运行技能里的 spec 生成 / spec→JSON
# tesseract-ocr + vie/eng: 越南发票扫描件 OCR（电子发票走 PyMuPDF 文本层，无需 OCR）
RUN if [ -n "$APT_MIRROR" ] && [ -f /etc/apt/sources.list.d/debian.sources ]; then \
        sed -i "s|http://deb.debian.org|http://${APT_MIRROR}|g" /etc/apt/sources.list.d/debian.sources; \
    fi \
    && apt-get update && apt-get install -y --no-install-recommends \
        nodejs \
        tesseract-ocr \
        tesseract-ocr-vie \
        tesseract-ocr-eng \
    && rm -rf /var/lib/apt/lists/* \
    && node --version && tesseract --version | head -1 && (tesseract --list-langs 2>&1 | tr '\n' ' ')

WORKDIR /app
COPY requirements.txt .
RUN if [ -n "$PIP_INDEX_URL" ]; then \
        pip install --no-cache-dir -i "$PIP_INDEX_URL" -r requirements.txt; \
    else \
        pip install --no-cache-dir -r requirements.txt; \
    fi

COPY tools/ tools/
COPY workbench/ workbench/

RUN mkdir -p /data/runs /data/assets
VOLUME ["/data"]
EXPOSE 8765

HEALTHCHECK --interval=30s --timeout=5s --start-period=10s --retries=3 \
    CMD python -c "import urllib.request; urllib.request.urlopen('http://127.0.0.1:8765/', timeout=3)" || exit 1

CMD ["python", "workbench/server.py"]
