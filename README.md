# PDF 轉 Word / Excel 本機網頁版工具

支援將 PDF 轉換為可編輯的 Word（`.docx`）與 Excel（`.xlsx`），具備以下功能：
- **網頁拖曳介面**：支援單檔或批次多檔上傳，多檔自動打包為 `.zip` 下載
- **保留排版轉 Word**：文字型 PDF 使用 `pdf2docx` 轉換，保留標題、段落與表格
- **自動表格分表轉 Excel**：使用 `pdfplumber` 偵測每頁表格，依頁/表建立獨立工作表（Sheet）
- **掃描檔繁體中文 OCR**：自動偵測掃描影像型 PDF，透過 Tesseract OCR（`chi_tra+eng`）辨識文字

## 安裝方式

```bash
pip install -r requirements.txt
```

若需要掃描檔 OCR 功能，請安裝系統套件 Tesseract OCR（含繁體中文語系）：
- **Ubuntu / Debian**：
  ```bash
  sudo apt-get install -y tesseract-ocr tesseract-ocr-chi-tra tesseract-ocr-eng
  ```
- **macOS**：
  ```bash
  brew install tesseract tesseract-lang
  ```
- **Windows**：安裝 [UB-Mannheim Tesseract](https://github.com/UB-Mannheim/tesseract/wiki) 並勾選 `Traditional Chinese`，將安裝路徑加入環境變數 `PATH`。

## 啟動方式

```bash
uvicorn app:app --host 0.0.0.0 --port 8000
```

啟動後在瀏覽器開啟 `http://localhost:8000` 即可使用。
