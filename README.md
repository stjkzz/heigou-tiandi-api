# 黑狗天地 - Word 转 PPT API

## 接口文档（对齐前端代码）

### 1. 获取背景图列表
```
GET /api/covers
```
返回：`{ "covers": [{ "name": "bg-deer", "url": "/api/covers/bg-deer.jpg" }] }`

### 2. 提交转换任务
```
POST /api/jobs
Content-Type: multipart/form-data

file: <Word文件 .docx>
cover: <自定义封面图（可选）>
cover_url: <预设封面URL（可选）>
```
返回：`{ "job_id": "abc123", "status": "queued" }`

### 3. 查询任务状态
```
GET /api/jobs/{job_id}
```
返回：`{ "id": "abc123", "status": "running", "msg": "正在生成...", "file": null }`

### 4. 获取任务列表
```
GET /api/jobs
```
返回：`{ "jobs": [...] }`

### 5. 下载生成的 PPT
```
GET /download/{filename}
```

## 本地开发

```bash
# 安装依赖
pip install -r requirements.txt

# 准备背景图
mkdir -p backgrounds
cp your-bg.jpg backgrounds/

# 启动服务
python main.py
```

## Docker 构建

```bash
docker build -t heigou-api .
docker run -p 8000:8000 heigou-api
```

## 部署到 Render

1. 推送代码到 GitHub
2. 在 Render 创建 Web Service，选择 Docker 运行时
3. 自动部署
