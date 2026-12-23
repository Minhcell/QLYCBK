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
    # Mẫu Excel mới: Ngày yêu cầu + Năm sinh (giám sát)
    db.ensure_column("giamsat", "ngayyc", "TEXT")
    db.ensure_column("giamsat", "namsinh", "TEXT")
    db.ensure_column("xacminh", "ngayyc", "TEXT")
    db.ensure_column("xacminh", "namsinh", "TEXT")
    db.ensure_column("xacminh", "loaiyc", "TEXT")

    app = api.create_app(paths)

    if on_ready:
        on_ready()
    # threads: mỗi máy khách một luồng → trên 15 máy vẫn mượt
    serve(app, host="0.0.0.0", port=port, threads=24,
          connection_limit=200, channel_timeout=120, ident=None)


# ──────────────────────────────────────────────────────────
#  Biểu tượng dưới khay hệ thống (góc phải thanh tác vụ)
# ──────────────────────────────────────────────────────────
def make_tray(title, on_open, on_show, on_quit, lan_text):
    """Trả về biểu tượng khay, hoặc None nếu máy không hỗ trợ."""
    try:
        import pystray
        from PIL import Image, ImageDraw
    except Exception:
        return None
    try:
        img = Image.new("RGB", (64, 64), "#1558b0")
        d = ImageDraw.Draw(img)
        d.ellipse((8, 8, 56, 56), fill="#ffffff")
        d.ellipse((20, 20, 44, 44), fill="#1558b0")
        menu = pystray.Menu(
            pystray.MenuItem("Mở app trên máy này", lambda *_: on_open(), default=True),
            pystray.MenuItem(lan_text, None, enabled=False),
            pystray.Menu.SEPARATOR,
            pystray.MenuItem("Hiện cửa sổ máy chủ", lambda *_: on_show()),
            pystray.MenuItem("Thoát (dừng máy chủ)", lambda *_: on_quit()),
        )
        icon = pystray.Icon("QLYC", img, title, menu)
        threading.Thread(target=icon.run, daemon=True).start()
        return icon
    except Exception:
        return None


# ──────────────────────────────────────────────────────────
#  Cửa sổ khởi động — hai bước: kích hoạt, rồi kết nối
# ──────────────────────────────────────────────────────────
def run_gui():
    import tkinter as tk
    from tkinter import filedialog, messagebox
    import activation

    cfg = load_cfg()
    st = {"running": False, "icon": None, "url_local": "", "url_lan": ""}

    root = tk.Tk()
    root.title(APP_NAME)
    root.resizable(False, False)

    tk.Label(root, text=APP_NAME, font=("Segoe UI", 15, "bold"),
             fg="#1558b0").pack(pady=(14, 2))
    sub = tk.Label(root, text="", font=("Segoe UI", 9), fg="#607089")
    sub.pack()

    body = tk.Frame(root)
    body.pack(fill="both", expand=True, padx=20, pady=12)

    f_lic = tk.Frame(body)       # bước 1: kích hoạt
    f_conn = tk.Frame(body)      # bước 2: kết nối hệ thống

    # ══ BƯỚC 1 — KÍCH HOẠT ════════════════════════════════
    mid = activation.device_code_show(CFG_DIR)
    activated, exp_ts, was_expired = activation.status(CFG_DIR)

    tk.Label(f_lic, text="Mã máy — gửi mã này để lấy mã mở khóa:",
             font=("Segoe UI", 9), fg="#334155", anchor="w").pack(fill="x")
    r1 = tk.Frame(f_lic); r1.pack(fill="x", pady=(4, 10))
    e_mid = tk.Entry(r1, font=("Consolas", 12)); e_mid.pack(side="left", fill="x", expand=True)
    e_mid.insert(0, mid); e_mid.config(state="readonly")
    tk.Button(r1, text="Chép", width=7,
              command=lambda: (root.clipboard_clear(), root.clipboard_append(e_mid.get()),
                               messagebox.showinfo(APP_NAME, "Đã chép mã máy."))
              ).pack(side="left", padx=(6, 0))

    def refresh_mid():
        e_mid.config(state="normal"); e_mid.delete(0, "end")
        e_mid.insert(0, activation.device_code_show(CFG_DIR))
        e_mid.config(state="readonly")

    tk.Label(f_lic, text="Mã mở khóa:", font=("Segoe UI", 9), fg="#334155",
             anchor="w").pack(fill="x")
    r2 = tk.Frame(f_lic); r2.pack(fill="x", pady=(4, 8))
    e_code = tk.Entry(r2, font=("Consolas", 9)); e_code.pack(side="left", fill="x", expand=True)
    tk.Button(r2, text="Kích hoạt", width=10,
              command=lambda: do_activate()).pack(side="left", padx=(6, 0))

    lbl_lic = tk.Label(f_lic, text="", font=("Segoe UI", 9), anchor="w",
                       justify="left", wraplength=480)
    lbl_lic.pack(fill="x")
    tk.Label(f_lic, text="Giữ lại mã mở khóa này — khi quên mật khẩu admin sẽ cần dán lại.",
             font=("Segoe UI", 8), fg="#607089", anchor="w", justify="left",
             wraplength=480).pack(fill="x", pady=(8, 0))

    # ══ BƯỚC 2 — KẾT NỐI HỆ THỐNG ═════════════════════════
    tk.Label(f_conn, text="Thư mục lưu dữ liệu", font=("Segoe UI", 9),
             fg="#334155", anchor="w").pack(fill="x")
    r3 = tk.Frame(f_conn); r3.pack(fill="x", pady=(4, 2))
    e_dir = tk.Entry(r3); e_dir.pack(side="left", fill="x", expand=True)
    e_dir.insert(0, cfg.get("data_dir", ""))

    def pick_dir():
        p = filedialog.askdirectory(title="Chọn thư mục lưu dữ liệu và file YC")
        if p:
            e_dir.delete(0, "end"); e_dir.insert(0, p)
    tk.Button(r3, text="Chọn…", width=7, command=pick_dir).pack(side="left", padx=(6, 0))
    tk.Label(f_conn, text="Cơ sở dữ liệu và file YC đính kèm nằm trong thư mục này.",
             font=("Segoe UI", 8), fg="#607089", anchor="w").pack(fill="x", pady=(0, 10))

    r4 = tk.Frame(f_conn); r4.pack(fill="x")
    tk.Label(r4, text="Cổng:", font=("Segoe UI", 9)).pack(side="left")
    e_port = tk.Entry(r4, width=7); e_port.pack(side="left", padx=(6, 14))
    e_port.insert(0, str(cfg.get("port", DEFAULT_PORT)))
    btn = tk.Button(r4, text="▶  Kết nối hệ thống", font=("Segoe UI", 10, "bold"),
                    bg="#1558b0", fg="white", padx=16, pady=4,
                    activebackground="#0f4596", activeforeground="white")
    btn.pack(side="left")

    lbl_info = tk.Label(f_conn, text="", font=("Segoe UI", 10), justify="left",
                        anchor="w", fg="#1558b0")
    lbl_info.pack(fill="x", pady=(12, 0))

    r5 = tk.Frame(f_conn)
    tk.Button(r5, text="🌐  Mở app", width=14,
              command=lambda: webbrowser.open(st["url_local"])).pack(side="left")
    tk.Button(r5, text="⬇  Ẩn cửa sổ", width=14,
              command=lambda: hide_window()).pack(side="left", padx=(8, 0))

    r6 = tk.Frame(f_conn)
    r6.pack(side="bottom", fill="x", pady=(10, 0))
    btn_unlic = tk.Button(r6, text="🔓  Gỡ kích hoạt", width=16, fg="#b91c1c",
                          command=lambda: do_deactivate())
    if activation.gate_on():
        btn_unlic.pack(side="right")

    # ══ Chuyển qua lại giữa hai bước ══════════════════════
    def show_lic(reason=None):
        refresh_mid()
        f_conn.pack_forget()
        f_lic.pack(fill="both", expand=True)
        sub.config(text="Bước 1 — kích hoạt phần mềm trên máy này")
        root.geometry("540x300")
        if reason is None:
            reason = "expired" if was_expired else "new"
        if reason == "expired":
            lbl_lic.config(text="⏰ Đã hết hạn. Vui lòng nhập mã gia hạn "
                                "(gửi MÃ MÁY MỚI ở trên để lấy mã).",
                           fg="#b45309")
        elif reason == "removed":
            lbl_lic.config(text="🔓 Đã gỡ kích hoạt. Gửi MÃ MÁY MỚI ở trên để lấy mã mở khóa.",
                           fg="#b45309")
        else:
            lbl_lic.config(text="⚠️ Máy này chưa kích hoạt. Gửi mã máy ở trên để lấy mã mở khóa.",
                           fg="#b45309")

    def show_conn():
        f_lic.pack_forget()
        f_conn.pack(fill="both", expand=True)
        sub.config(text="Máy chủ nội bộ — các máy khác truy cập qua LAN")
        root.geometry("540x460" if st["running"] else "540x370")

    def set_lock(on):
        """Khóa / mở khóa mọi máy truy cập (nếu máy chủ đang chạy)."""
        try:
            import api as _api
            _api.LOCK["on"] = bool(on)
        except Exception:
            pass

    def do_deactivate():
        nonlocal activated, exp_ts, was_expired
        if not messagebox.askyesno(
                APP_NAME,
                "Gỡ kích hoạt phần mềm trên máy này?\n\n"
                "• Các máy trong LAN sẽ không vào được nữa.\n"
                "• Mã mở khóa cũ không dùng lại được — phải gửi MÃ MÁY MỚI\n"
                "  để lấy mã mở khóa mới.\n\n"
                "Dữ liệu không bị xóa."):
            return
        activation.deactivate(CFG_DIR)
        activated, exp_ts, was_expired = False, 0, False
        set_lock(True)
        show_lic("removed")

    def check_expiry():
        """Kiểm tra hạn dùng mỗi 30 giây trong lúc chạy."""
        nonlocal activated, exp_ts, was_expired
        try:
            if activated and activation.gate_on():
                act, ets, expd = activation.status(CFG_DIR)
                if not act:
                    activated, exp_ts, was_expired = False, 0, True
                    set_lock(True)
                    show_window()
                    show_lic("expired")
                    messagebox.showwarning(
                        APP_NAME,
                        "⏰ Đã hết hạn.\n\nVui lòng nhập mã gia hạn để tiếp tục.\n"
                        "Gửi MÃ MÁY MỚI trên cửa sổ này để lấy mã gia hạn.")
        except Exception:
            pass
        root.after(30000, check_expiry)

    def do_activate():
        nonlocal activated, exp_ts, was_expired
        ok, msg, mins = activation.check_code(CFG_DIR, e_code.get())
        if not ok:
            messagebox.showerror(APP_NAME, msg or "Mã không hợp lệ")
            return
        activation.save_code(CFG_DIR, e_code.get())
        activated, exp_ts, was_expired = activation.status(CFG_DIR)
        set_lock(False)
        e_code.delete(0, "end")
        messagebox.showinfo(APP_NAME, "Kích hoạt thành công.\nThời hạn: "
                            + activation.duration_text(mins)
                            + "\n\nHãy lưu lại mã mở khóa này — dùng để đặt lại "
                              "mật khẩu admin nếu quên.")
        show_conn()          # xong kích hoạt là bỏ hẳn ô kích hoạt đi

    # ══ Chạy ẩn dưới khay ═════════════════════════════════
    def hide_window():
        if st["icon"] is not None:
            root.withdraw()
        else:
            root.iconify()

    def show_window():
        root.after(0, lambda: (root.deiconify(), root.lift(), root.focus_force()))

    def quit_all():
        if st["icon"] is not None:
            try:
                st["icon"].stop()
            except Exception:
                pass
        os._exit(0)

    def on_close():
        if st["running"]:
            hide_window()
        else:
            quit_all()
    root.protocol("WM_DELETE_WINDOW", on_close)

    # ══ Khởi động máy chủ ═════════════════════════════════
    def do_start(auto=False):
        if st["running"]:
            return
        d = e_dir.get().strip()
        if not d:
            if not auto:
                messagebox.showerror(APP_NAME, "Chưa chọn thư mục lưu dữ liệu.")
            return
        try:
            os.makedirs(d, exist_ok=True)
        except Exception as ex_:
            messagebox.showerror(APP_NAME, "Không tạo được thư mục:\n%s" % ex_)
            return
        try:
            port = int(e_port.get().strip() or DEFAULT_PORT)
        except ValueError:
            messagebox.showerror(APP_NAME, "Cổng không hợp lệ.")
            return

        c = load_cfg()
        c.update({"data_dir": d, "port": port})
        save_cfg(c)
        st["running"] = True
        btn.config(state="disabled", text="●  Đang chạy")
        e_dir.config(state="disabled"); e_port.config(state="disabled")

        ip = lan_ip()
        st["url_local"] = "http://localhost:%d" % port
        st["url_lan"] = "http://%s:%d" % (ip, port)
        lbl_info.config(text=(
            "✅ Hệ thống đang chạy.\n\n"
            "• Trên máy này:            %s\n"
            "• Các máy khác trong LAN:  %s"
        ) % (st["url_local"], st["url_lan"]))
        r5.pack(fill="x", pady=(12, 0))
        root.geometry("540x460")

        def worker():
            try:
                start_server(d, port, on_ready=lambda: webbrowser.open(st["url_local"]))
            except Exception as e2:
                st["running"] = False
                txt = str(e2).lower()
                if "address already in use" in txt or "10048" in txt:
                    # Thường là đã mở phần mềm này rồi, nó đang chạy ngầm
                    root.after(0, lambda: messagebox.showwarning(
                        APP_NAME,
                        "Hệ thống đang chạy sẵn rồi (cổng %d đã có người dùng).\n\n"
                        "Tìm biểu tượng phần mềm ở khay góc phải thanh tác vụ,\n"
                        "bấm vào đó để mở app. Hoặc đổi sang cổng khác." % port))
                else:
                    root.after(0, lambda: messagebox.showerror(
                        APP_NAME, "Lỗi khởi động máy chủ:\n%s" % e2))
                root.after(0, lambda: (btn.config(state="normal", text="▶  Kết nối hệ thống"),
                                       e_dir.config(state="normal"),
                                       e_port.config(state="normal")))
        threading.Thread(target=worker, daemon=True).start()

        # Thu xuống khay, máy chủ vẫn chạy ngầm cho LAN
        st["icon"] = make_tray(
            APP_NAME + " — đang chạy",
            lambda: webbrowser.open(st["url_local"]),
            show_window, lambda: root.after(0, quit_all),
            "LAN: " + st["url_lan"])
        if st["icon"] is not None:
            if not cfg.get("da_bao_khay"):
                # Lần đầu thu xuống khay thì nói rõ, không thì người dùng
                # tưởng phần mềm đã tắt và không biết cách mở lại.
                root.after(1200, lambda: messagebox.showinfo(
                    APP_NAME,
                    "Cửa sổ này sẽ ẩn xuống khay hệ thống (góc phải thanh tác vụ,\n"
                    "cạnh đồng hồ — có thể phải bấm mũi tên ^ để thấy).\n\n"
                    "Hệ thống vẫn chạy ngầm, các máy trong LAN dùng bình thường.\n\n"
                    "Bấm vào biểu tượng đó để mở app, bấm chuột phải để hiện lại\n"
                    "cửa sổ này hoặc thoát hẳn."))
                c2 = load_cfg(); c2["da_bao_khay"] = True; save_cfg(c2)
            root.after(3000, hide_window)

    btn.config(command=lambda: do_start(False))

    # ══ Vào bước nào ══════════════════════════════════════
    if activated or not activation.gate_on():
        show_conn()
        if cfg.get("data_dir"):
            root.after(500, lambda: do_start(True))
    else:
        show_lic()
    root.after(30000, check_expiry)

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
