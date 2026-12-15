"""PDF 轉 Word / Excel 本機網頁版工具後端（FastAPI）。"""

from __future__ import annotations

import shutil
import sys
import tempfile
import zipfile
from pathlib import Path
from urllib.parse import quote

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import FileResponse, HTMLResponse
from starlette.background import BackgroundTask

from converter import convert_pdf_to_docx, convert_pdf_to_xlsx, is_ocr_available

BASE_DIR = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
STATIC_DIR = BASE_DIR / "static"

app = FastAPI(title="PDF 轉 Word / Excel 工具", version="1.0.0")


def _cleanup_dir(path: str) -> None:
    shutil.rmtree(path, ignore_errors=True)


@app.get("/", response_class=HTMLResponse)
async def index() -> HTMLResponse:
    """回傳前端操作頁面。"""
    index_file = STATIC_DIR / "index.html"
    return HTMLResponse(content=index_file.read_text(encoding="utf-8"))


@app.get("/api/health")
async def health() -> dict[str, object]:
    """健康檢查與 OCR 狀態查詢。"""
    return {
        "status": "ok",
        "ocr_available": is_ocr_available(),
    }


@app.post("/api/convert")
async def convert_files(
    files: list[UploadFile] = File(...),
    target_format: str = Form("docx"),
    enable_ocr: bool = Form(True),
) -> FileResponse:
    """接收單檔或多檔 PDF，轉換為 Word (.docx)、Excel (.xlsx) 或兩者並下載。"""
    if not files:
        raise HTTPException(status_code=400, detail="請至少上傳一個 PDF 檔案。")

    if target_format not in {"docx", "xlsx", "both"}:
        raise HTTPException(status_code=400, detail="不支援的輸出格式，請選擇 docx、xlsx 或 both。")

    tmp_dir = tempfile.mkdtemp(prefix="pdf_conv_")
    output_files: list[Path] = []

    try:
        for upload in files:
            filename = upload.filename or "document.pdf"
            if not filename.lower().endswith(".pdf"):
                raise HTTPException(status_code=400, detail=f"檔案「{filename}」不是 PDF 格式。")

            stem = Path(filename).stem
            input_path = Path(tmp_dir) / filename
            content = await upload.read()
            input_path.write_bytes(content)

            if target_format in {"docx", "both"}:
                docx_path = Path(tmp_dir) / f"{stem}.docx"
                convert_pdf_to_docx(str(input_path), str(docx_path), enable_ocr=enable_ocr)
                output_files.append(docx_path)

            if target_format in {"xlsx", "both"}:
                xlsx_path = Path(tmp_dir) / f"{stem}.xlsx"
                convert_pdf_to_xlsx(str(input_path), str(xlsx_path), enable_ocr=enable_ocr)
                output_files.append(xlsx_path)

        if len(output_files) == 1:
            result_file = output_files[0]
            media_type = (
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                if result_file.suffix == ".docx"
                else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
            encoded_name = quote(result_file.name)
            return FileResponse(
                path=str(result_file),
                media_type=media_type,
                headers={"Content-Disposition": f"attachment; filename*=UTF-8''{encoded_name}"},
                background=BackgroundTask(_cleanup_dir, tmp_dir),
            )

        zip_path = Path(tmp_dir) / "converted_files.zip"
        with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
            for out_file in output_files:
                zf.write(out_file, arcname=out_file.name)

        return FileResponse(
            path=str(zip_path),
            media_type="application/zip",
            headers={"Content-Disposition": "attachment; filename=\"converted_files.zip\""},
            background=BackgroundTask(_cleanup_dir, tmp_dir),
        )
    except HTTPException:
        _cleanup_dir(tmp_dir)
        raise
    except Exception as exc:
        _cleanup_dir(tmp_dir)
        raise HTTPException(status_code=500, detail=f"轉換失敗：{exc}") from exc
