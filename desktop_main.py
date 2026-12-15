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


def _open_browser_when_ready(host: str, port: int, timeout: float = 15.0) -> None:
    """等待伺服器連接埠開啟後再自動開啟瀏覽器。"""
    deadline = time.time() + timeout
    while time.time() < deadline:
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            if s.connect_ex((host, port)) == 0:
                webbrowser.open(f"http://{host}:{port}")
                return
        time.sleep(0.3)
    webbrowser.open(f"http://{host}:{port}")


def main() -> None:
    port = find_free_port(8000)
    host = "127.0.0.1"
    url = f"http://{host}:{port}"
    print("=" * 50)
    print("  PDF 轉 Word / Excel 工具已啟動")
    print(f"  請在瀏覽器開啟：{url}")
    print("  （請保持此視窗開啟，關閉即結束程式）")
    print("=" * 50)

    threading.Thread(
        target=_open_browser_when_ready,
        args=(host, port),
        daemon=True,
    ).start()
    try:
        uvicorn.run(app, host=host, port=port, log_level="warning")
    except Exception as exc:
        print(f"\n[錯誤] 伺服器啟動失敗：{exc}")
        input("按 Enter 鍵結束視窗...")


if __name__ == "__main__":
    main()
