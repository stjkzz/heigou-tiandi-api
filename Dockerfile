# 黑狗天地 - Word 转 PPT API 服务
# 基于 Debian，安装 pandoc + marp-cli + ImageMagick + 中文字体

FROM python:3.11-slim-bookworm

# 安装系统依赖
RUN apt-get update && apt-get install -y --no-install-recommends \
    pandoc \
    imagemagick \
    libreoffice-writer \
    chromium \
    fonts-noto-cjk \
    fonts-wqy-zenhei \
    fonts-wqy-microhei \
    curl \
    ca-certificates \
    && rm -rf /var/lib/apt/lists/*

# 安装 Node.js 和 marp-cli
RUN curl -fsSL https://deb.nodesource.com/setup_20.x | bash - \
    && apt-get install -y nodejs \
    && npm install -g @marp-team/marp-cli \
    && rm -rf /var/lib/apt/lists/*

# 验证安装
RUN pandoc --version && marp --version && convert --version

# marp 生成 PPTX 需要浏览器。
# 用 chrome-headless-shell 替代完整 chromium 做渲染, 内存占用明显更低
# (Render 免费版只有 512MB); chromium 包保留是为了提供 chrome 运行所需的系统动态库。
# 容器内以 root 运行时 marp-cli 会自动加 --no-sandbox。
RUN npx -y @puppeteer/browsers install chrome-headless-shell@stable --path /opt/browsers \
    && ln -s /opt/browsers/chrome-headless-shell/*/chrome-headless-shell-linux64/chrome-headless-shell \
       /usr/local/bin/chrome-headless-shell
ENV CHROME_PATH=/usr/local/bin/chrome-headless-shell

# 设置工作目录
WORKDIR /app

# 复制依赖文件
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

# 复制应用代码
COPY main.py convert_worker.py ./
COPY word2ppt_linux.py ./

# 创建必要目录
RUN mkdir -p uploads outputs backgrounds

# 复制背景图（构建时）
COPY backgrounds/ ./backgrounds/

# 暴露端口
EXPOSE 8000

# 启动命令
CMD ["uvicorn", "main:app", "--host", "0.0.0.0", "--port", "8000"]
