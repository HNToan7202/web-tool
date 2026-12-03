"""
desktop.py — Desktop launcher cho Volvo Invoice Tool.
Khởi động Flask local server trên cổng khả dụng, mở trình duyệt và hiển thị cửa sổ điều khiển.
Dùng trực tiếp: python desktop.py
Đóng gói .exe:  pyinstaller --onefile --windowed --name VolvoInvoiceTool ...
"""
import os
import socket
import subprocess
import sys
import threading
import tkinter as tk
from tkinter import messagebox
import webbrowser

from werkzeug.serving import make_server

from app import DATA, app


def find_free_port(preferred=5000):
    """Return preferred port if available, otherwise an OS-assigned free port."""
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        if s.connect_ex(("127.0.0.1", preferred)) != 0:
            return preferred
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", 0))
        return s.getsockname()[1]


def open_data_folder():
    """Open the data directory in the OS file manager."""
    path = str(DATA)
    if sys.platform == "win32":
        os.startfile(path)
    elif sys.platform == "darwin":
        subprocess.Popen(["open", path])
    else:
        subprocess.Popen(["xdg-open", path])


def main():
    port = find_free_port(5000)
    url = f"http://127.0.0.1:{port}"

    try:
        server = make_server("127.0.0.1", port, app, threaded=True)
    except Exception as exc:
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror("Volvo Invoice Tool", f"Không thể khởi động server:\n{exc}")
        sys.exit(1)

    server_thread = threading.Thread(target=server.serve_forever, daemon=True)
    server_thread.start()

    root = tk.Tk()
    root.title("Volvo Invoice Tool")
    root.geometry("380x210")
    root.resizable(False, False)

    def open_browser():
        webbrowser.open(url)

    def on_close():
        server.shutdown()
        root.destroy()

    root.protocol("WM_DELETE_WINDOW", on_close)

    frame = tk.Frame(root, padx=20, pady=18)
    frame.pack(fill="both", expand=True)

    tk.Label(
        frame,
        text="Volvo Invoice → Hợp đồng DHK",
        font=("Segoe UI", 12, "bold") if sys.platform == "win32" else ("Helvetica", 13, "bold"),
    ).pack(pady=(0, 6))

    tk.Label(
        frame,
        text=f"Server đang chạy tại:\n{url}",
        fg="#166534",
        justify="center",
    ).pack(pady=(0, 14))

    btn_frame = tk.Frame(frame)
    btn_frame.pack(fill="x", pady=(0, 10))

    tk.Button(btn_frame, text="Mở trên trình duyệt", command=open_browser, width=18).pack(
        side="left", expand=True, padx=4
    )
    tk.Button(btn_frame, text="Thư mục dữ liệu", command=open_data_folder, width=16).pack(
        side="left", expand=True, padx=4
    )

    tk.Button(frame, text="Thoát ứng dụng", command=on_close, width=18).pack(pady=(4, 0))

    root.after(400, open_browser)
    root.mainloop()


if __name__ == "__main__":
    main()
