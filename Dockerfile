FROM node:24-bookworm-slim

ENV DEBIAN_FRONTEND=noninteractive \
    PYTHONUNBUFFERED=1 \
    WARNESS_PYTHON=/opt/warness-venv/bin/python \
    WARNESS_HOST=0.0.0.0 \
    WARNESS_PORT=47831 \
    WARNESS_HOME=/data/warness

RUN apt-get update && apt-get install -y --no-install-recommends \
    python3 \
    python3-venv \
    python3-pip \
    libreoffice-impress \
    libreoffice-calc \
    libreoffice-writer \
    poppler-utils \
    fonts-noto-cjk \
    fonts-wqy-microhei \
    git \
    curl \
    ca-certificates \
  && rm -rf /var/lib/apt/lists/*

WORKDIR /app

COPY workers/office/requirements.txt ./workers/office/requirements.txt
RUN python3 -m venv /opt/warness-venv \
  && /opt/warness-venv/bin/pip install --no-cache-dir -r workers/office/requirements.txt

COPY package.json package-lock.json ./
RUN npm ci --omit=dev

COPY . .

RUN chmod +x /app/src/main.ts \
  && ln -sf /app/src/main.ts /usr/local/bin/warness \
  && mkdir -p /data/warness /workspace
VOLUME ["/data/warness", "/workspace"]
EXPOSE 47831

CMD ["node", "src/main.ts", "serve"]
