# -*- coding: utf-8 -*-
"""
QLYC Server — Hệ thống Giám sát & Xác minh chạy bằng file exe, chia sẻ qua LAN.

Máy chủ:  chạy file exe này, chọn thư mục lưu dữ liệu, bấm Khởi động.
Máy khác: mở trình duyệt vào địa chỉ http://<IP máy chủ>:8080
"""
import json
import os
import socket
import sys
import threading
import webbrowser

APP_NAME = "Hệ thống Giám sát & Xác minh"
DEFAULT_PORT = 8080

# Thư mục cấu hình (nhớ thư mục dữ liệu đã chọn + mã kích hoạt)
CFG_DIR = os.path.join(os.environ.get("APPDATA", os.path.expanduser("~")), "QLYC")
CFG_FILE = os.path.join(CFG_DIR, "config.json")


# ──────────────────────────────────────────────────────────
def load_cfg():
    try:
        with open(CFG_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def save_cfg(cfg):
    os.makedirs(CFG_DIR, exist_ok=True)
    with open(CFG_FILE, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)


def lan_ip():
    """Địa chỉ IP của máy này trong mạng LAN."""
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("10.255.255.255", 1))
        ip = s.getsockname()[0]
        s.close()
        return ip
    except Exception:
        try:
            return socket.gethostbyname(socket.gethostname())
        except Exception:
            return "127.0.0.1"


def prepare_data_dir(path):
    """Tạo sẵn cấu trúc thư mục dữ liệu do người dùng chọn."""
    for sub in ("", "uploads", os.path.join("uploads", "gs"),
                os.path.join("uploads", "xm"), "backup"):
        os.makedirs(os.path.join(path, sub), exist_ok=True)
    return {
        "db":      os.path.join(path, "qlyc.db"),
        "uploads": os.path.join(path, "uploads"),
        "backup":  os.path.join(path, "backup"),
        "cfg":     CFG_DIR,          # nơi giữ mã kích hoạt (để đặt lại mật khẩu admin)
    }


# ──────────────────────────────────────────────────────────
def start_server(data_dir, port, on_ready=None):
    """Khởi động máy chủ web đa luồng (nhiều máy LAN dùng cùng lúc)."""
    from waitress import serve
    import db
    import api

    paths = prepare_data_dir(data_dir)
    db.init(paths["db"])
    # Bổ sung cột nếu CSDL cũ còn thiếu
    for t in ("giamsat", "xacminh"):
        db.ensure_column(t, "lucluong", "TEXT")
        db.ensure_column(t, "soqd", "TEXT")
    db.ensure_column("xacminh", "doiphoihop", "TEXT")

    app = api.create_app(paths)

    if on_ready:
        on_ready()
    # threads: mỗi máy khách một luồng → trên 15 máy vẫn mượt
    serve(app, host="0.0.0.0", port=port, threads=24,
          connection_limit=200, channel_timeout=120, ident=None)


# ──────────────────────────────────────────────────────────
#  Cửa sổ khởi động
# ──────────────────────────────────────────────────────────
def run_gui():
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk
    import activation

    cfg = load_cfg()
    root = tk.Tk()
    root.title(APP_NAME)
    root.geometry("620x430")
    root.resizable(False, False)

    tk.Label(root, text=APP_NAME, font=("Segoe UI", 15, "bold"),
             fg="#1558b0").pack(pady=(14, 2))
    tk.Label(root, text="Máy chủ nội bộ — các máy khác truy cập qua LAN",
             font=("Segoe UI", 9), fg="#607089").pack()

    body = tk.Frame(root)
    body.pack(fill="both", expand=True, padx=18, pady=12)

    # ── Kích hoạt ─────────────────────────────────────────
    mid = activation.device_code_show(CFG_DIR)
    activated, exp_ts, was_expired = activation.status(CFG_DIR)

    lic = tk.LabelFrame(body, text=" Kích hoạt ", font=("Segoe UI", 9, "bold"))
    lic.pack(fill="x", pady=(0, 10))

    row = tk.Frame(lic); row.pack(fill="x", padx=10, pady=(8, 4))
    tk.Label(row, text="Mã máy:", width=10, anchor="w").pack(side="left")
    e_mid = tk.Entry(row, font=("Consolas", 11)); e_mid.pack(side="left", fill="x", expand=True)
    e_mid.insert(0, mid); e_mid.config(state="readonly")
    tk.Button(row, text="Chép",
              command=lambda: (root.clipboard_clear(), root.clipboard_append(mid))
              ).pack(side="left", padx=(6, 0))

    row2 = tk.Frame(lic); row2.pack(fill="x", padx=10, pady=(0, 8))
    tk.Label(row2, text="Mã mở khóa:", width=10, anchor="w").pack(side="left")
    e_code = tk.Entry(row2, font=("Consolas", 9)); e_code.pack(side="left", fill="x", expand=True)
    lbl_lic = tk.Label(lic, text="", font=("Segoe UI", 9), anchor="w")
    lbl_lic.pack(fill="x", padx=10, pady=(0, 8))

    def show_lic_state():
        if not activation.gate_on():
            lbl_lic.config(text="Bản này không yêu cầu kích hoạt.", fg="#607089")
            e_code.config(state="disabled")
            return
        if activated:
            han = "vĩnh viễn" if not exp_ts else \
                __import__("time").strftime("%H:%M %d/%m/%Y",
                                            __import__("time").localtime(exp_ts))
            lbl_lic.config(text="✅ Đã kích hoạt — hạn dùng: " + han, fg="#1b7f3b")
            e_code.config(state="disabled")
        elif was_expired:
            lbl_lic.config(text="⏰ Mã đã hết hạn. Gửi MÃ MÁY MỚI ở trên để xin gia hạn.",
                           fg="#b45309")
        else:
            lbl_lic.config(text="⚠️ Chưa kích hoạt. Gửi mã máy ở trên để lấy mã mở khóa.",
                           fg="#b45309")
    show_lic_state()

    def do_activate():
        nonlocal activated, exp_ts, was_expired
        ok, msg, mins = activation.check_code(CFG_DIR, e_code.get())
        if not ok:
            messagebox.showerror(APP_NAME, msg or "Mã không hợp lệ")
            return
        activation.save_code(CFG_DIR, e_code.get())
        activated, exp_ts, was_expired = activation.status(CFG_DIR)
        show_lic_state()
        messagebox.showinfo(APP_NAME, "Kích hoạt thành công.\nThời hạn: "
                            + activation.duration_text(mins))

    tk.Button(row2, text="Kích hoạt", command=do_activate).pack(side="left", padx=(6, 0))

    # ── Thư mục dữ liệu ───────────────────────────────────
    dd = tk.LabelFrame(body, text=" Thư mục lưu dữ liệu ", font=("Segoe UI", 9, "bold"))
    dd.pack(fill="x", pady=(0, 10))
    r3 = tk.Frame(dd); r3.pack(fill="x", padx=10, pady=8)
    e_dir = tk.Entry(r3); e_dir.pack(side="left", fill="x", expand=True)
    e_dir.insert(0, cfg.get("data_dir", ""))

    def pick_dir():
        p = filedialog.askdirectory(title="Chọn thư mục lưu dữ liệu và file YC")
        if p:
            e_dir.delete(0, "end"); e_dir.insert(0, p)
    tk.Button(r3, text="Chọn…", command=pick_dir).pack(side="left", padx=(6, 0))
    tk.Label(dd, text="Cơ sở dữ liệu và toàn bộ file YC đính kèm được lưu trong thư mục này.",
             font=("Segoe UI", 8), fg="#607089", anchor="w").pack(fill="x", padx=10, pady=(0, 8))

    # ── Cổng + nút chạy ───────────────────────────────────
    r4 = tk.Frame(body); r4.pack(fill="x")
    tk.Label(r4, text="Cổng:").pack(side="left")
    e_port = tk.Entry(r4, width=7); e_port.pack(side="left", padx=(6, 14))
    e_port.insert(0, str(cfg.get("port", DEFAULT_PORT)))

    lbl_info = tk.Label(body, text="", font=("Segoe UI", 10), justify="left",
                        anchor="w", fg="#1558b0")
    lbl_info.pack(fill="x", pady=(12, 0))

    btn = tk.Button(r4, text="▶  Khởi động máy chủ", font=("Segoe UI", 10, "bold"),
                    bg="#1558b0", fg="white", padx=14, pady=4)
    btn.pack(side="left")

    def do_start():
        if not activated:
            messagebox.showerror(APP_NAME, "Chưa kích hoạt. Nhập mã mở khóa trước."); return
        d = e_dir.get().strip()
        if not d:
            messagebox.showerror(APP_NAME, "Chưa chọn thư mục lưu dữ liệu."); return
        try:
            os.makedirs(d, exist_ok=True)
        except Exception as ex_:
            messagebox.showerror(APP_NAME, "Không tạo được thư mục:\n%s" % ex_); return
        try:
            port = int(e_port.get().strip() or DEFAULT_PORT)
        except ValueError:
            messagebox.showerror(APP_NAME, "Cổng không hợp lệ."); return

        save_cfg({"data_dir": d, "port": port})
        btn.config(state="disabled", text="Đang chạy…")
        e_dir.config(state="disabled"); e_port.config(state="disabled")

        ip = lan_ip()
        url_local = "http://localhost:%d" % port
        url_lan = "http://%s:%d" % (ip, port)
        lbl_info.config(text=(
            "✅ Máy chủ đang chạy.\n\n"
            "• Trên máy này:        %s\n"
            "• Các máy khác trong LAN:  %s\n\n"
            "Giữ cửa sổ này mở trong lúc mọi người đang dùng."
        ) % (url_local, url_lan))

        def worker():
            try:
                start_server(d, port, on_ready=lambda: webbrowser.open(url_local))
            except Exception as e2:
                messagebox.showerror(APP_NAME, "Lỗi khởi động máy chủ:\n%s" % e2)
        threading.Thread(target=worker, daemon=True).start()

    btn.config(command=do_start)

    # Tự chạy luôn nếu lần trước đã cấu hình xong
    if activated and cfg.get("data_dir"):
        root.after(400, do_start)

    root.mainloop()


def main():
    # Chạy không giao diện:  QLYC_Server.exe --nogui --dir "D:\DuLieuYC" --port 8080
    if "--nogui" in sys.argv:
        cfg = load_cfg()
        d = cfg.get("data_dir")
        port = cfg.get("port", DEFAULT_PORT)
        if "--dir" in sys.argv:
            d = sys.argv[sys.argv.index("--dir") + 1]
        if "--port" in sys.argv:
            port = int(sys.argv[sys.argv.index("--port") + 1])
        if not d:
            print("Chưa có thư mục dữ liệu. Dùng --dir để chỉ định."); return
        print("Máy chủ: http://%s:%d" % (lan_ip(), port))
        start_server(d, port)
    else:
        run_gui()


if __name__ == "__main__":
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    main()
