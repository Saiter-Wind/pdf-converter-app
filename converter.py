"""PDF 轉 Word (.docx) 與 Excel (.xlsx) 核心轉換模組。

支援：
1. 文字型 PDF 保留排版與表格轉為可編輯 Word（pdf2docx）
2. 掃描影像型 PDF 自動偵測並透過 Tesseract OCR（繁體中文 + 英文）轉為可編輯 Word / Excel
3. PDF 轉 Excel 自動偵測每頁表格並依頁/表建立獨立工作表（Sheet）
"""

from __future__ import annotations

import os
import shutil
from pathlib import Path
from typing import Any

import fitz  # PyMuPDF
import pdfplumber
import pytesseract
from docx import Document
from docx.shared import Pt
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from pdf2docx import Converter
from PIL import Image


import sys


def _find_tesseract_cmd() -> str | None:
    """尋找 tesseract 執行檔（最優先使用同目錄隨身版，其次 PATH 與常見安裝路徑）。"""
    # 1. 最優先：與執行檔或程式同目錄的隨身版 tesseract\tesseract.exe
    app_dirs = [
        Path(sys.executable).resolve().parent,
        Path(__file__).resolve().parent,
    ]
    for base_dir in app_dirs:
        bundled = base_dir / "tesseract" / "tesseract.exe"
        if bundled.is_file():
            tessdata_dir = bundled.parent / "tessdata"
            if tessdata_dir.is_dir():
                os.environ["TESSDATA_PREFIX"] = str(tessdata_dir)
            return str(bundled)

    # 2. 系統 PATH
    found = shutil.which("tesseract")
    if found:
        return found

    # 3. Windows 常見預設安裝路徑
    if os.name == "nt":
        candidates = [
            Path(r"C:\Program Files\Tesseract-OCR\tesseract.exe"),
            Path(r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe"),
            Path(os.environ.get("LOCALAPPDATA", "")) / "Programs" / "Tesseract-OCR" / "tesseract.exe",
        ]
        for path in candidates:
            if path.is_file():
                return str(path)
    return None


def is_ocr_available() -> bool:
    """檢查系統或隨身包是否具備 tesseract OCR 執行檔。"""
    cmd = _find_tesseract_cmd()
    if cmd:
        pytesseract.pytesseract.tesseract_cmd = cmd
        return True
    return False


def is_scanned_pdf(pdf_path: str, min_chars_per_page: int = 20) -> bool:
    """判斷 PDF 是否為掃描影像型（可提取文字極少）。"""
    doc = fitz.open(pdf_path)
    try:
        if len(doc) == 0:
            return False
        total_chars = sum(len(page.get_text("text").strip()) for page in doc)
        avg_chars = total_chars / len(doc)
        return avg_chars < min_chars_per_page
    finally:
        doc.close()


def ocr_pdf_to_text_pages(
    pdf_path: str,
    lang: str = "chi_tra+eng",
    dpi: int = 250,
) -> list[str]:
    """將 PDF 每頁渲染為高解析圖片並執行繁體中文 OCR 文字辨識。"""
    if not is_ocr_available():
        raise RuntimeError("系統未安裝 tesseract-ocr，無法執行掃描檔 OCR 辨識。")

    pages_text: list[str] = []
    doc = fitz.open(pdf_path)
    try:
        zoom = dpi / 72.0
        matrix = fitz.Matrix(zoom, zoom)
        for page in doc:
            pix = page.get_pixmap(matrix=matrix, alpha=False)
            img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
            text = pytesseract.image_to_string(img, lang=lang)
            pages_text.append(text.strip())
    finally:
        doc.close()
    return pages_text


def convert_pdf_to_docx(
    pdf_path: str,
    output_path: str,
    enable_ocr: bool = True,
    ocr_lang: str = "chi_tra+eng",
) -> dict[str, Any]:
    """將 PDF 轉換為可編輯的 Word (.docx) 檔案。"""
    Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    scanned = is_scanned_pdf(pdf_path)

    if scanned and enable_ocr and is_ocr_available():
        pages_text = ocr_pdf_to_text_pages(pdf_path, lang=ocr_lang)
        document = Document()
        style = document.styles["Normal"]
        style.font.name = "Microsoft JhengHei"
        style.font.size = Pt(11)

        for idx, text in enumerate(pages_text, start=1):
            if idx > 1:
                document.add_page_break()
            for line in text.splitlines():
                line_stripped = line.strip()
                if line_stripped:
                    document.add_paragraph(line_stripped)

        document.save(output_path)
        return {
            "output_path": output_path,
            "mode": "ocr",
            "pages": len(pages_text),
        }

    cv = Converter(pdf_path)
    try:
        cv.convert(output_path)
    finally:
        cv.close()

    doc = fitz.open(pdf_path)
    page_count = len(doc)
    doc.close()
    return {
        "output_path": output_path,
        "mode": "direct",
        "pages": page_count,
    }


def _style_worksheet(ws: Any, has_header: bool = True) -> None:
    """套用工作表基礎排版樣式與自動欄寬。"""
    header_fill = PatternFill(start_color="E8F0FE", end_color="E8F0FE", fill_type="solid")
    header_font = Font(bold=True, name="Microsoft JhengHei", size=11)
    body_font = Font(name="Microsoft JhengHei", size=10)

    for row_idx, row in enumerate(ws.iter_rows(), start=1):
        for cell in row:
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            if has_header and row_idx == 1:
                cell.fill = header_fill
                cell.font = header_font
            else:
                cell.font = body_font

    for col_idx, col_cells in enumerate(ws.columns, start=1):
        max_len = 0
        for cell in col_cells:
            val = "" if cell.value is None else str(cell.value)
            # 中文字元寬度約為英數 2 倍
            display_len = sum(2 if ord(ch) > 127 else 1 for ch in val.splitlines()[0] if val)
            if display_len > max_len:
                max_len = display_len
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len + 4, 10), 60)


def convert_pdf_to_xlsx(
    pdf_path: str,
    output_path: str,
    enable_ocr: bool = True,
    ocr_lang: str = "chi_tra+eng",
) -> dict[str, Any]:
    """將 PDF 轉換為 Excel (.xlsx)，自動偵測表格並依頁/表分工作表。"""
    Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    # 先移除預設空白工作表，最後若完全無內容再補回
    wb.remove(wb.active)

    table_count = 0
    scanned = is_scanned_pdf(pdf_path)

    if scanned and enable_ocr and is_ocr_available():
        pages_text = ocr_pdf_to_text_pages(pdf_path, lang=ocr_lang)
        for page_idx, text in enumerate(pages_text, start=1):
            ws = wb.create_sheet(title=f"Page_{page_idx}_OCR")
            ws.append(["行號", "OCR 辨識內容"])
            for line_idx, line in enumerate(text.splitlines(), start=1):
                if line.strip():
                    ws.append([line_idx, line.strip()])
            _style_worksheet(ws, has_header=True)
        wb.save(output_path)
        return {
            "output_path": output_path,
            "mode": "ocr",
            "sheets": len(wb.sheetnames),
            "tables": 0,
        }

    with pdfplumber.open(pdf_path) as pdf:
        for page_idx, page in enumerate(pdf.pages, start=1):
            tables = page.extract_tables() or []
            if tables:
                for t_idx, table in enumerate(tables, start=1):
                    sheet_name = f"P{page_idx}_Table{t_idx}"[:31]
                    ws = wb.create_sheet(title=sheet_name)
                    for row in table:
                        cleaned = [("" if cell is None else str(cell).strip()) for cell in row]
                        ws.append(cleaned)
                    _style_worksheet(ws, has_header=True)
                    table_count += 1
            else:
                text = (page.extract_text() or "").strip()
                ws = wb.create_sheet(title=f"Page_{page_idx}"[:31])
                ws.append(["行號", "頁面文字內容"])
                for line_idx, line in enumerate(text.splitlines(), start=1):
                    if line.strip():
                        ws.append([line_idx, line.strip()])
                _style_worksheet(ws, has_header=True)

    if not wb.sheetnames:
        ws = wb.create_sheet(title="Empty")
        ws.append(["此 PDF 未偵測到可提取的表格或文字"])

    wb.save(output_path)
    return {
        "output_path": output_path,
        "mode": "table" if table_count > 0 else "text",
        "sheets": len(wb.sheetnames),
        "tables": table_count,
    }
