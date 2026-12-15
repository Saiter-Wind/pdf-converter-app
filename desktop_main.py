"""Windows 應用程式獨立啟動入口。

雙擊 .exe 後會自動在背景啟動本機 FastAPI 網頁伺服器，
並自動開啟預設瀏覽器進入 PDF 轉 Word / Excel 操作介面。
"""

from __future__ import annotations

import socket
import threading
import time
import webbrowser

import uvicorn

from app import app


def find_free_port(start_port: int = 8000, max_tries: int = 50) -> int:
    """從 start_port 開始尋找可用的本機連接埠。"""
    for port in range(start_port, start_port + max_tries):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            if s.connect_ex(("127.0.0.1", port)) != 0:
                return port
    return start_port


def _open_browser_later(url: str, delay: float = 1.2) -> None:
    time.sleep(delay)
    webbrowser.open(url)


def main() -> None:
    port = find_free_port(8000)
    url = f"http://127.0.0.1:{port}"
    print("=" * 50)
    print("  PDF 轉 Word / Excel 工具已啟動")
    print(f"  請在瀏覽器開啟：{url}")
    print("  （關閉此視窗即可結束程式）")
    print("=" * 50)

    threading.Thread(target=_open_browser_later, args=(url,), daemon=True).start()
    uvicorn.run(app, host="127.0.0.1", port=port, log_level="warning")


if __name__ == "__main__":
    main()
