# -*- coding: utf-8 -*-
"""
黑狗天地 - Word 转 PPT API 服务
FastAPI + 异步任务队列
接口对齐前端代码规范
"""
import os
import sys
import uuid
import shutil
import glob
import json
import asyncio
from pathlib import Path
from datetime import datetime
from typing import Optional, List
from contextlib import asynccontextmanager

from fastapi import FastAPI, File, UploadFile, Form, HTTPException, BackgroundTasks
from fastapi.responses import FileResponse, JSONResponse
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel

# 把脚本所在目录加到路径
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

# ============ 配置 ============
UPLOAD_DIR = Path("uploads")
OUTPUT_DIR = Path("outputs")
BG_DIR = Path("backgrounds")
TASKS_FILE = Path("tasks.json")
MAX_FILE_SIZE = 5 * 1024 * 1024  # 5MB
ALLOWED_BG = {".jpg", ".jpeg", ".png", ".webp"}

# ---- 腾讯云 COS (对象存储, 持久化 PPT 和任务记录) ----
# 在 Render 控制台配置以下环境变量; 不配置则回退本地临时存储(重启丢失)
COS_SECRET_ID = os.getenv("COS_SECRET_ID", "")
COS_SECRET_KEY = os.getenv("COS_SECRET_KEY", "")
COS_REGION = os.getenv("COS_REGION", "")      # 如 ap-guangzhou
COS_BUCKET = os.getenv("COS_BUCKET", "")      # 如 heigou-1300000000
COS_TASKS_KEY = "state/tasks.json"            # 任务记录在桶里的位置
COS_PPT_PREFIX = "ppts/"                      # PPT 文件前缀
COS_POSTS_KEY = "state/posts.json"            # Diary 动态记录
COS_FEED_PREFIX = "feed/images/"              # Diary 图片前缀
DIARY_PASSWORD = os.getenv("DIARY_PASSWORD", "")  # Diary 发布/删除密码 (Render 环境变量)
FEED_IMG_DIR = Path("feed_images")            # 未配置 COS 时的本地回退目录
FEED_IMG_DIR.mkdir(exist_ok=True)
MAX_IMG_SIZE = 10 * 1024 * 1024               # 单张图片 10MB
ALLOWED_IMG = {".jpg", ".jpeg", ".png", ".webp", ".gif"}

_cos_client = None
_cos_tried = False


def cos_client():
    """懒加载 COS 客户端; 未配置或初始化失败返回 None (调用方回退本地存储)"""
    global _cos_client, _cos_tried
    if _cos_tried:
        return _cos_client
    _cos_tried = True
    if not (COS_SECRET_ID and COS_SECRET_KEY and COS_REGION and COS_BUCKET):
        return None
    try:
        from qcloud_cos import CosConfig, CosS3Client
        cfg = CosConfig(Region=COS_REGION, SecretId=COS_SECRET_ID,
                        SecretKey=COS_SECRET_KEY, Scheme="https")
        _cos_client = CosS3Client(cfg)
        print("[COS] 已连接腾讯云对象存储: %s (%s)" % (COS_BUCKET, COS_REGION))
    except Exception as e:
        print("[COS] 初始化失败, 回退本地存储: %s" % e)
        _cos_client = None
    return _cos_client


def cos_upload(local_path: Path, key: str) -> bool:
    c = cos_client()
    if not c:
        return False
    try:
        with open(local_path, "rb") as f:
            c.put_object(Bucket=COS_BUCKET, Key=key, Body=f)
        return True
    except Exception as e:
        print("[COS] 上传失败 %s: %s" % (key, e))
        return False


def cos_download(key: str, local_path: Path) -> bool:
    c = cos_client()
    if not c:
        return False
    try:
        r = c.get_object(Bucket=COS_BUCKET, Key=key)
        local_path.write_bytes(r["Body"].get_raw_stream().read())
        return True
    except Exception:
        return False


def cos_delete(key: str):
    c = cos_client()
    if not c:
        return
    try:
        c.delete_object(Bucket=COS_BUCKET, Key=key)
    except Exception as e:
        print("[COS] 删除失败 %s: %s" % (key, e))


def cos_presigned_url(key: str, filename: str = "", expires: int = 3600) -> Optional[str]:
    """生成带下载文件名的预签名 URL (私有桶也能直接下载)"""
    c = cos_client()
    if not c:
        return None
    try:
        from urllib.parse import quote
        params = {}
        if filename:
            params["response-content-disposition"] = \
                "attachment; filename*=utf-8''" + quote(filename)
        return c.get_presigned_download_url(
            Bucket=COS_BUCKET, Key=key, Expired=expires, Params=params)
    except Exception as e:
        print("[COS] 签名失败 %s: %s" % (key, e))
        return None


# 确保目录存在
UPLOAD_DIR.mkdir(exist_ok=True)
OUTPUT_DIR.mkdir(exist_ok=True)
BG_DIR.mkdir(exist_ok=True)

# ============ 任务存储 ============
class TaskStore:
    def __init__(self, path: Path):
        self.path = path
        self._tasks = {}
        self._load()
    
    def _load(self):
        if self.path.exists():
            try:
                with open(self.path, "r", encoding="utf-8") as f:
                    self._tasks = json.load(f)
            except:
                self._tasks = {}
        elif cos_download(COS_TASKS_KEY, self.path):
            # 本地没有(实例重启磁盘被清空) -> 从 COS 恢复任务记录
            try:
                with open(self.path, "r", encoding="utf-8") as f:
                    self._tasks = json.load(f)
                print("[COS] 已从云端恢复 %d 条任务记录" % len(self._tasks))
            except:
                self._tasks = {}

    def _save(self):
        with open(self.path, "w", encoding="utf-8") as f:
            json.dump(self._tasks, f, ensure_ascii=False, indent=2)
        cos_upload(self.path, COS_TASKS_KEY)  # 同步到 COS, 重启不丢
    
    def get(self, task_id: str) -> dict:
        return self._tasks.get(task_id)
    
    def list_all(self) -> List[dict]:
        return list(self._tasks.values())
    
    def create(self, task_id: str, filename: str, bg_name: str = "") -> dict:
        task = {
            "id": task_id,
            "title": filename.replace(".docx", "").replace(".doc", ""),
            "filename": filename,
            "bg_name": bg_name,
            "status": "queued",  # queued / running / done / failed
            "progress": 0,
            "msg": "排队中...",
            "file": None,
            "cover": None,
            "size": 0,
            "time": datetime.now().strftime("%m-%d %H:%M"),
            "created_at": datetime.now().isoformat(),
            "completed_at": None,
            "error": None
        }
        self._tasks[task_id] = task
        self._save()
        return task
    
    def update(self, task_id: str, **kwargs):
        if task_id in self._tasks:
            self._tasks[task_id].update(kwargs)
            self._save()
    
    def delete(self, task_id: str):
        if task_id in self._tasks:
            del self._tasks[task_id]
            self._save()

task_store = TaskStore(TASKS_FILE)

# ============ Pydantic 模型 ============
class JobResponse(BaseModel):
    id: str
    title: str
    filename: str
    status: str
    msg: Optional[str] = None
    file: Optional[str] = None
    cover: Optional[str] = None
    size: int = 0
    time: str

class CoverInfo(BaseModel):
    name: str
    url: str

# ============ 转换核心 ============
import threading

# 全局转换锁: Render 免费版只有 512MB 内存, chromium 渲染较吃内存,
# 串行执行避免多个任务并发把内存打爆导致进程被 OOM 杀掉
CONVERT_LOCK = threading.Lock()


def run_conversion(task_id: str, word_path: Path, bg_path: Optional[Path], output_dir: Path):
    """串行执行转换 (带全局锁)"""
    with CONVERT_LOCK:
        _do_conversion(task_id, word_path, bg_path, output_dir)


def _do_conversion(task_id: str, word_path: Path, bg_path: Optional[Path], output_dir: Path):
    """在独立进程中运行转换"""
    import subprocess
    
    task_store.update(task_id, status="running", progress=20, msg="正在解析 Word 文件...")
    
    # 创建临时工作目录
    work_dir = output_dir / task_id
    work_dir.mkdir(exist_ok=True)
    
    try:
        # 复制文件到工作目录
        word_copy = work_dir / word_path.name
        shutil.copy2(word_path, word_copy)
        
        # 复制背景图作为 cover-bg.jpg
        if bg_path and bg_path.exists():
            shutil.copy2(bg_path, work_dir / "cover-bg.jpg")
        else:
            # 用户未指定封面: 从图池随机抽一张 (排除其他用户上传的 custom_* 封面)
            import random
            pool = [f for f in BG_DIR.iterdir()
                    if f.suffix.lower() in ALLOWED_BG and not f.name.startswith('custom_')]
            if pool:
                pick = random.choice(pool)
                shutil.copy2(pick, work_dir / "cover-bg.jpg")
        
        # 运行转换脚本
        task_store.update(task_id, progress=40, msg="正在转换内容...")
        
        convert_script = Path(__file__).parent / "convert_worker.py"
        
        result = subprocess.run(
            [sys.executable, str(convert_script), str(word_copy), str(work_dir)],
            capture_output=True,
            text=True,
            timeout=120
        )
        
        if result.returncode != 0:
            raise Exception(f"转换失败: {result.stderr}")
        
        # 查找生成的 PPT
        ppt_files = list(work_dir.glob("*_课件.pptx"))
        if not ppt_files:
            raise Exception("未找到生成的 PPT 文件")
        
        ppt_file = ppt_files[0]
        
        # 移动到输出目录，用任务ID命名
        final_name = f"{task_id}.pptx"
        final_path = output_dir / final_name
        shutil.move(str(ppt_file), str(final_path))

        # 获取文件大小
        file_size = final_path.stat().st_size

        # 上传到腾讯云 COS 持久化 (上传成功后本地副本可留可删, 下载走 COS 签名 URL)
        cos_key = COS_PPT_PREFIX + final_name
        cos_upload(final_path, cos_key)

        task_store.update(
            task_id,
            status="done",
            progress=100,
            msg="转换完成",
            file=final_name,
            size=file_size,
            completed_at=datetime.now().isoformat()
        )
        
    except Exception as e:
        task_store.update(
            task_id,
            status="failed",
            msg=str(e)[:500],
            error=str(e),
            completed_at=datetime.now().isoformat()
        )
    finally:
        # 清理工作目录
        if work_dir.exists():
            shutil.rmtree(work_dir, ignore_errors=True)

# ============ FastAPI 应用 ============
@asynccontextmanager
async def lifespan(app: FastAPI):
    # 服务重启后(崩溃/部署), 把残留的 queued/running 任务标记为失败,
    # 避免前端无限轮询永远卡在"生成中"
    for t in task_store.list_all():
        if t.get("status") in ("queued", "running"):
            task_store.update(t["id"], status="failed", msg="服务重启，请重新提交")
    yield

app = FastAPI(
    title="黑狗天地 - Word 转 PPT API",
    description="Word 数学题转 PPT 在线服务",
    version="1.0.0",
    lifespan=lifespan
)

# CORS：只放行你的 GitHub Pages 域名
app.add_middleware(
    CORSMiddleware,
    allow_origins=[
        "https://stjkzz.github.io",
        "http://localhost:3000",
        "http://127.0.0.1:3000",
        "http://localhost:5500",
        "http://127.0.0.1:5500"
    ],
    allow_credentials=True,
    allow_methods=["GET", "POST", "DELETE"],
    allow_headers=["*"],
)

# ============ API 路由（对齐前端代码） ============

@app.get("/")
async def root():
    return {"message": "黑狗天地 Word 转 PPT API", "version": "1.0.0"}

@app.get("/health")
async def health():
    return {"status": "ok"}

# 1. 取背景图池（前端调用 /api/covers）
@app.get("/api/covers")
async def get_covers():
    """获取可用的背景图列表"""
    covers = []
    for f in sorted(BG_DIR.iterdir()):
        if f.suffix.lower() in ALLOWED_BG:
            covers.append({
                "name": f.stem,
                "url": f"/api/covers/{f.name}"
            })
    return {"covers": covers}

# 获取背景图文件
@app.get("/api/covers/{filename}")
async def get_cover_image(filename: str):
    file_path = BG_DIR / filename
    if not file_path.exists() or file_path.suffix.lower() not in ALLOWED_BG:
        raise HTTPException(status_code=404, detail="背景图不存在")
    return FileResponse(file_path)

# 2. 提交任务（前端调用 POST /api/jobs）
@app.post("/api/jobs")
async def create_job(
    file: UploadFile = File(...),
    cover: Optional[UploadFile] = File(None),
    cover_url: Optional[str] = Form(None)
):
    """提交 Word 转 PPT 任务"""
    
    # 读取文件内容
    content = await file.read()
    if len(content) > MAX_FILE_SIZE:
        raise HTTPException(status_code=413, detail="文件超过 5MB 限制")
    
    # 检查文件类型
    if not file.filename.lower().endswith((".docx", ".doc")):
        raise HTTPException(status_code=400, detail="只支持 .docx 或 .doc 格式")
    
    # 生成任务 ID
    task_id = str(uuid.uuid4())[:8]
    
    # 保存上传的文件
    upload_path = UPLOAD_DIR / f"{task_id}_{file.filename}"
    with open(upload_path, "wb") as f:
        f.write(content)
    
    # 处理背景图
    bg_path = None
    bg_name = ""
    
    if cover and cover.filename:
        # 用户上传了自定义封面
        bg_content = await cover.read()
        bg_ext = Path(cover.filename).suffix.lower()
        if bg_ext not in ALLOWED_BG:
            raise HTTPException(status_code=400, detail="封面图只支持 jpg/png/webp")
        bg_name = f"custom_{task_id}{bg_ext}"
        bg_path = BG_DIR / bg_name
        with open(bg_path, "wb") as f:
            f.write(bg_content)
    elif cover_url:
        # 用户选择了预设封面 URL
        # 从 URL 提取文件名
        bg_name = cover_url.split("/")[-1].split("?")[0]
        bg_path = BG_DIR / bg_name
        if not bg_path.exists():
            # 尝试找不带扩展名的
            for ext in ALLOWED_BG:
                candidate = BG_DIR / f"{bg_name}{ext}"
                if candidate.exists():
                    bg_path = candidate
                    bg_name = candidate.name
                    break
    
    # 创建任务
    task = task_store.create(task_id, file.filename, bg_name)
    
    # 启动后台转换
    asyncio.create_task(
        asyncio.to_thread(run_conversion, task_id, upload_path, bg_path, OUTPUT_DIR)
    )
    
    return {"job_id": task_id, "status": "queued"}

# 3. 查状态（前端调用 GET /api/jobs/{id}）
@app.get("/api/jobs/{job_id}")
async def get_job_status(job_id: str):
    """查询任务状态"""
    task = task_store.get(job_id)
    if not task:
        raise HTTPException(status_code=404, detail="任务不存在")
    return {
        "id": task["id"],
        "title": task["title"],
        "status": task["status"],
        "msg": task.get("msg", ""),
        "file": task.get("file"),
        "cover": task.get("cover"),
        "size": task.get("size", 0),
        "time": task["time"]
    }

# 4. 取记录（前端调用 GET /api/jobs）
@app.get("/api/jobs")
async def list_jobs():
    """获取最近的任务列表"""
    tasks = task_store.list_all()
    tasks.sort(key=lambda x: x.get("created_at", ""), reverse=True)
    
    jobs = []
    for t in tasks:
        jobs.append({
            "id": t["id"],
            "title": t["title"],
            "status": t["status"],
            "msg": t.get("msg", ""),
            "file": t.get("file"),
            "cover": t.get("cover"),
            "size": t.get("size", 0),
            "time": t["time"]
        })
    return {"jobs": jobs}

# 5. 下文件（前端调用 GET /download/{file}）
@app.get("/download/{filename}")
async def download_file(filename: str):
    """下载生成的 PPT 文件"""
    # 安全检查：只允许下载 outputs 目录下的 .pptx 文件
    if ".." in filename or not filename.endswith(".pptx"):
        raise HTTPException(status_code=400, detail="非法文件名")
    
    file_path = OUTPUT_DIR / filename

    # 找到对应的任务，获取原始文件名
    original_name = filename
    for task in task_store.list_all():
        if task.get("file") == filename:
            original_name = task["filename"].replace(".docx", "_课件.pptx").replace(".doc", "_课件.pptx")
            break

    if not file_path.exists():
        # 本地文件丢失(实例重启) -> 重定向到腾讯云 COS 预签名下载地址
        url = cos_presigned_url(COS_PPT_PREFIX + filename, original_name)
        if url:
            from fastapi.responses import RedirectResponse
            return RedirectResponse(url)
        raise HTTPException(status_code=404, detail="文件不存在")

    return FileResponse(
        file_path,
        filename=original_name,
        media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation"
    )

# 删除任务
@app.delete("/api/jobs/{job_id}")
async def delete_job(job_id: str):
    """删除任务和关联文件"""
    task = task_store.get(job_id)
    if not task:
        raise HTTPException(status_code=404, detail="任务不存在")
    
    # 删除输出文件 (本地 + COS)
    if task.get("file"):
        output_path = OUTPUT_DIR / task["file"]
        if output_path.exists():
            output_path.unlink()
        cos_delete(COS_PPT_PREFIX + task["file"])
    
    # 删除上传文件
    upload_pattern = UPLOAD_DIR / f"{job_id}_*"
    for f in glob.glob(str(upload_pattern)):
        os.remove(f)
    
    task_store.delete(job_id)
    return {"success": True, "message": "已删除"}


# ============ Diary 动态 (朋友圈风格, 持久化到 COS) ============
class PostsStore:
    def __init__(self, path: Path):
        self.path = path
        self._posts = []
        if self.path.exists():
            try:
                self._posts = json.loads(self.path.read_text("utf-8"))
            except Exception:
                self._posts = []
        elif cos_download(COS_POSTS_KEY, self.path):
            # 实例重启磁盘被清空 -> 从 COS 恢复
            try:
                self._posts = json.loads(self.path.read_text("utf-8"))
                print("[COS] 已从云端恢复 %d 条 Diary 动态" % len(self._posts))
            except Exception:
                self._posts = []

    def _save(self):
        self.path.write_text(json.dumps(self._posts, ensure_ascii=False, indent=2), "utf-8")
        cos_upload(self.path, COS_POSTS_KEY)

    def list(self):
        return sorted(self._posts, key=lambda p: p.get("id", 0), reverse=True)

    def add(self, text: str, images: List[str]) -> dict:
        post = {
            "id": int(datetime.now().timestamp() * 1000),
            "text": text,
            "images": images,
            "time": datetime.now().isoformat()
        }
        self._posts.append(post)
        self._save()
        return post

    def delete(self, post_id: int) -> Optional[dict]:
        for p in self._posts:
            if p.get("id") == post_id:
                self._posts.remove(p)
                self._save()
                return p
        return None


posts_store = PostsStore(Path("posts.json"))


def _check_diary_pwd(password: str):
    if not DIARY_PASSWORD:
        raise HTTPException(status_code=503, detail="后端未配置 DIARY_PASSWORD")
    if password != DIARY_PASSWORD:
        raise HTTPException(status_code=403, detail="密码错误")


class PostCreate(BaseModel):
    text: str = ""
    images: List[str] = []
    password: str = ""


@app.get("/api/posts")
async def list_posts():
    """获取动态列表 (新的在前)"""
    return {"success": True, "posts": posts_store.list()}


@app.post("/api/posts")
async def create_post(body: PostCreate):
    """发布动态 (需密码)"""
    _check_diary_pwd(body.password)
    if not body.text.strip() and not body.images:
        raise HTTPException(status_code=400, detail="内容为空")
    post = posts_store.add(body.text.strip(), body.images[:9])
    return {"success": True, "post": post}


@app.delete("/api/posts/{post_id}")
async def delete_post(post_id: int, password: str = ""):
    """删除动态 (需密码), 同步删除 COS 里的图片"""
    _check_diary_pwd(password)
    post = posts_store.delete(post_id)
    if not post:
        raise HTTPException(status_code=404, detail="动态不存在")
    for u in post.get("images", []):
        if "/api/diary/img/" in u:
            cos_delete(COS_FEED_PREFIX + u.rsplit("/api/diary/img/", 1)[1])
    return {"success": True, "message": "已删除"}


@app.post("/api/diary/images")
async def diary_upload_image(file: UploadFile = File(...), password: str = Form("")):
    """上传动态配图 -> COS feed/images/, 返回可访问的图片地址"""
    _check_diary_pwd(password)
    ext = Path(file.filename or "x.jpg").suffix.lower()
    if ext not in ALLOWED_IMG:
        raise HTTPException(status_code=400, detail="只支持 jpg/jpeg/png/webp/gif 图片")
    data = await file.read()
    if len(data) > MAX_IMG_SIZE:
        raise HTTPException(status_code=413, detail="图片超过 10MB 限制")

    name = uuid.uuid4().hex[:12] + ext
    c = cos_client()
    if c:
        try:
            c.put_object(Bucket=COS_BUCKET, Key=COS_FEED_PREFIX + name, Body=data)
        except Exception as e:
            raise HTTPException(status_code=500, detail="COS 上传失败: %s" % e)
    else:
        # 未配置 COS: 存本地 (重启会丢, 仅兜底)
        (FEED_IMG_DIR / name).write_bytes(data)
    return {"success": True, "url": "/api/diary/img/" + name}


@app.get("/api/diary/img/{name}")
async def diary_image(name: str):
    """取动态配图: 重定向到 COS 预签名地址 (私有桶也能看)"""
    if "/" in name or ".." in name:
        raise HTTPException(status_code=400, detail="非法文件名")
    url = cos_presigned_url(COS_FEED_PREFIX + name, expires=3600)
    if url:
        from fastapi.responses import RedirectResponse
        return RedirectResponse(url)
    p = FEED_IMG_DIR / name
    if p.exists():
        return FileResponse(p)
    raise HTTPException(status_code=404, detail="图片不存在")


if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=int(os.getenv("PORT", 8000)))
