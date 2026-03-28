"""
Docproof Web UI — FastAPI バックエンド。

アップロード → 変換 → ダウンロードの最小構成。
"""

from __future__ import annotations

import json
import shutil
import uuid
from pathlib import Path

from fastapi import FastAPI, UploadFile, File, Form, BackgroundTasks
from fastapi.responses import HTMLResponse, FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from starlette.requests import Request

from src.core.pipeline import DocproofPipeline
from src.utils.logger import get_logger

logger = get_logger(__name__)

app = FastAPI(title="Docproof", description="PDF → 方眼紙 Excel 変換ツール")

# テンプレート・静的ファイル
BASE_DIR = Path(__file__).parent
templates = Jinja2Templates(directory=str(BASE_DIR / "templates"))
app.mount("/static", StaticFiles(directory=str(BASE_DIR / "static")), name="static")

# ジョブ管理 (インメモリ)
jobs: dict[str, dict] = {}

UPLOAD_DIR = Path("data/uploads")
OUTPUT_DIR = Path("data/out")


@app.get("/", response_class=HTMLResponse)
async def index(request: Request):
    """アップロード画面を表示する。"""
    return templates.TemplateResponse(request, "index.html")


@app.post("/upload")
async def upload_file(
    background_tasks: BackgroundTasks,
    file: UploadFile = File(...),
    use_ocr: bool = Form(False),
    gemini_verify: bool = Form(True),
):
    """ファイルをアップロードして変換ジョブを開始する。"""
    job_id = str(uuid.uuid4())[:8]
    job_dir = UPLOAD_DIR / job_id
    job_dir.mkdir(parents=True, exist_ok=True)

    # ファイル保存
    file_path = job_dir / file.filename
    with open(file_path, "wb") as f:
        content = await file.read()
        f.write(content)

    jobs[job_id] = {
        "status": "processing",
        "filename": file.filename,
        "progress": "変換を開始しています...",
        "results": [],
        "errors": [],
    }

    background_tasks.add_task(
        _run_conversion, job_id, str(file_path), use_ocr, gemini_verify
    )

    return JSONResponse({"job_id": job_id})


def _run_conversion(
    job_id: str,
    file_path: str,
    use_ocr: bool,
    gemini_verify: bool,
):
    """バックグラウンドで変換を実行する。"""
    pipeline = DocproofPipeline(str(OUTPUT_DIR / job_id))
    job = jobs[job_id]

    try:
        job["progress"] = "変換中..."
        result = pipeline.auto_layout(
            file_path,
            in_base_dir=str(UPLOAD_DIR / job_id),
            grid_size="fine",
            use_ocr=use_ocr,
            gemini_verify=gemini_verify,
        )
        if result.get("xlsx_path"):
            job["results"].append({
                "grid_size": "fine",
                "xlsx_path": result["xlsx_path"],
                "filename": Path(result["xlsx_path"]).name,
            })
    except Exception as e:
        logger.error(f"[web] 変換エラー: {e}", exc_info=True)
        job["errors"].append(str(e))

    job["status"] = "completed" if job["results"] else "error"
    job["progress"] = "完了" if job["results"] else "エラーが発生しました"


@app.get("/status/{job_id}")
async def job_status(job_id: str):
    """ジョブの状態を取得する。"""
    job = jobs.get(job_id)
    if not job:
        return JSONResponse({"error": "ジョブが見つかりません"}, status_code=404)
    return JSONResponse({
        "status": job["status"],
        "filename": job["filename"],
        "progress": job["progress"],
        "results": job["results"],
        "errors": job["errors"],
    })


@app.get("/download/{job_id}/{filename}")
async def download_file(job_id: str, filename: str):
    """変換結果をダウンロードする。"""
    job = jobs.get(job_id)
    if not job:
        return JSONResponse({"error": "ジョブが見つかりません"}, status_code=404)

    for result in job["results"]:
        if result["filename"] == filename:
            file_path = Path(result["xlsx_path"])
            if file_path.exists():
                return FileResponse(
                    path=str(file_path),
                    filename=filename,
                    media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )

    return JSONResponse({"error": "ファイルが見つかりません"}, status_code=404)
