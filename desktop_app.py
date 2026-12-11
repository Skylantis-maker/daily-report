"""Desktop GUI entry point for packaged Windows / macOS Daily Report Workbench.
Starts the local HTTP server in a background thread, opens the browser automatically,
and displays a minimal native control panel so end users never see a black terminal window.
"""
from __future__ import annotations

import os
import subprocess
import sys
import threading
import webbrowser


def _ensure_safe_stdio() -> None:
    """In PyInstaller windowed (console=False) mode on Windows, sys.stdout/stderr are None.
    Redirect them to a writable log file (or os.devnull) so print() / http.server never crashes.
    """
    if sys.stdout is not None and sys.stderr is not None:
        return
    log_stream = None
    try:
        from pathlib import Path
        log_dir = Path(os.getenv("LOCALAPPDATA") or Path.home()) / "日报工作台"
        log_dir.mkdir(parents=True, exist_ok=True)
        log_stream = open(log_dir / "workbench.log", "a", encoding="utf-8", buffering=1)
    except Exception:
        log_stream = open(os.devnull, "w", encoding="utf-8")
    if sys.stdout is None:
        sys.stdout = log_stream
    if sys.stderr is None:
        sys.stderr = log_stream


_ensure_safe_stdio()

import report_server as rs


def open_data_folder(path_str: str) -> None:
    rs.DATA_DIR.mkdir(parents=True, exist_ok=True)
    if sys.platform == "win32":
        os.startfile(path_str)
    elif sys.platform == "darwin":
        subprocess.Popen(["open", path_str])
    else:
        subprocess.Popen(["xdg-open", path_str])


def run_desktop_app() -> None:
    rs.DATA_DIR.mkdir(parents=True, exist_ok=True)
    saved_secret = rs.load_saved_secret()
    api_key = os.getenv("DEEPSEEK_API_KEY", "").strip() or saved_secret.get("api_key", "")
    model = os.getenv("DEEPSEEK_MODEL", "").strip() or saved_secret.get("model", "") or "deepseek-chat"
    preferred_port = int(os.getenv("PORT", str(rs.DEFAULT_PORT)))

    server = rs.bind_server(preferred_port, api_key=api_key, model=model)
    server_thread = threading.Thread(target=server.serve_forever, daemon=True)
    server_thread.start()

    url = server.origin
    webbrowser.open(url)

    try:
        import tkinter as tk
        from tkinter import ttk
    except Exception:
        print(f"日报工作台已启动：{url}", flush=True)
        print(f"数据目录：{rs.DATA_DIR}", flush=True)
        print("按 Ctrl+C 停止服务。", flush=True)
        try:
            server_thread.join()
        except KeyboardInterrupt:
            pass
        finally:
            server.shutdown()
            server.server_close()
        return

    root = tk.Tk()
    root.title("日报工作台")
    root.geometry("460x260")
    root.resizable(False, False)
    root.configure(bg="#f5f5f7")

    style = ttk.Style(root)
    try:
        style.theme_use("clam")
    except Exception:
        pass

    card = tk.Frame(root, bg="#ffffff", bd=0, highlightthickness=1, highlightbackground="#e5e5ea")
    card.place(relx=0.5, rely=0.5, anchor="center", width=420, height=220)

    tk.Label(
        card,
        text="日报工作台",
        font=("Microsoft YaHei UI" if sys.platform == "win32" else "PingFang SC", 16, "bold"),
        bg="#ffffff",
        fg="#1d1d1f",
    ).pack(pady=(20, 4))

    tk.Label(
        card,
        text=f"本地服务运行中 · {url}",
        font=("Microsoft YaHei UI" if sys.platform == "win32" else "PingFang SC", 10),
        bg="#ffffff",
        fg="#1d8348",
    ).pack(pady=(0, 6))

    tk.Label(
        card,
        text=f"数据目录：{rs.DATA_DIR}",
        font=("Microsoft YaHei UI" if sys.platform == "win32" else "PingFang SC", 9),
        bg="#ffffff",
        fg="#6e6e73",
        wraplength=380,
    ).pack(pady=(0, 16))

    btn_row = tk.Frame(card, bg="#ffffff")
    btn_row.pack(pady=(0, 10))

    tk.Button(
        btn_row,
        text="打开工作台网页",
        command=lambda: webbrowser.open(url),
        bg="#0071e3",
        fg="#ffffff",
        activebackground="#0077ed",
        activeforeground="#ffffff",
        relief="flat",
        padx=14,
        pady=7,
        cursor="hand2",
    ).pack(side="left", padx=6)

    tk.Button(
        btn_row,
        text="打开数据文件夹",
        command=lambda: open_data_folder(str(rs.DATA_DIR)),
        bg="#f5f5f7",
        fg="#1d1d1f",
        activebackground="#e8e8ed",
        relief="flat",
        padx=14,
        pady=7,
        cursor="hand2",
    ).pack(side="left", padx=6)

    def on_close() -> None:
        try:
            server.shutdown()
            server.server_close()
        finally:
            root.destroy()

    tk.Button(
        card,
        text="停止并退出服务",
        command=on_close,
        bg="#ffffff",
        fg="#d70015",
        activebackground="#fff1f0",
        activeforeground="#d70015",
        relief="flat",
        padx=12,
        pady=5,
        cursor="hand2",
    ).pack(pady=(2, 0))

    root.protocol("WM_DELETE_WINDOW", on_close)
    root.mainloop()


if __name__ == "__main__":
    run_desktop_app()
