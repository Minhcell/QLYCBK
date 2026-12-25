# -*- coding: utf-8 -*-
"""
Phần xử lý — chuyển nguyên từ api.php + auth.php sang Python.
Giữ đúng tên hành động và dạng dữ liệu trả về nên giao diện không phải sửa gì.
"""
import json
import os
import random
import re
import threading
import time
from datetime import datetime

from flask import (Flask, jsonify, request, send_from_directory, session)

import db
import import_reader as ir
from helpers import date_to_ts, ts_to_date, hom_nay, s as S, i as I

PATHS = {}
# Khóa hệ thống (do cửa sổ máy chủ bật khi hết hạn hoặc gỡ kích hoạt)
LOCK = {"on": False}
LOCK_MSG = ("Phần mềm đã hết hạn sử dụng. Vui lòng nhập mã gia hạn "
            "trên máy chủ để tiếp tục.")
LOCK_PAGE = """<!DOCTYPE html><html lang="vi"><head><meta charset="utf-8">
<title>QLYC - Đã hết hạn</title><meta http-equiv="refresh" content="30">
<style>body{font-family:Segoe UI,Arial;background:#f1f5f9;display:flex;
align-items:center;justify-content:center;height:100vh;margin:0}
.b{background:#fff;border-radius:12px;padding:36px 44px;text-align:center;
box-shadow:0 6px 24px rgba(0,0,0,.1);max-width:520px}
h2{color:#b45309;margin:0 0 12px}p{color:#334155;line-height:1.6}</style>
</head><body><div class="b"><h2>&#9200; Đã hết hạn</h2>
<p>Phần mềm đã hết hạn sử dụng.<br>Vui lòng <b>nhập mã gia hạn</b> trên máy chủ
để tiếp tục.</p><p style="font-size:13px;color:#64748b">Trang sẽ tự tải lại
sau khi máy chủ được gia hạn.</p></div></body></html>"""
_import_store = {}          # giữ dữ liệu file nhập của từng phiên làm việc
_import_lock = threading.Lock()


# ──────────────────────────────────────────────────────────
#  Quyền
# ──────────────────────────────────────────────────────────
def can_write():   return bool(session.get("uid"))
def can_edit():    return session.get("role") in ("admin", "user")
def is_admin():    return session.get("role") == "admin"


def _check_newpass(user, p, p2):
    """Quy tắc chung cho mật khẩu mới. Trả về câu báo lỗi, hoặc None nếu đạt."""
    if not (user or "").strip():
        return "Chưa nhập tên đăng nhập."
    if len(p or "") < 6:
        return "Mật khẩu phải từ 6 ký tự trở lên."
    if p != p2:
        return "Hai ô mật khẩu không giống nhau."
    if (p or "").strip().lower() == (user or "").strip().lower():
        return "Mật khẩu không được trùng tên đăng nhập."
    return None


def ok(**kw):
    d = {"ok": True}; d.update(kw); return jsonify(d)


def err(msg):
    return jsonify({"ok": False, "msg": msg})


# ──────────────────────────────────────────────────────────
#  File đính kèm — lưu trong thư mục dữ liệu người dùng chọn
# ──────────────────────────────────────────────────────────
def upload_file(field, subdir):
    f = request.files.get(field)
    if not f or not f.filename:
        return ""
    d = os.path.join(PATHS["uploads"], subdir)
    os.makedirs(d, exist_ok=True)
    ext = os.path.splitext(f.filename)[1].lower().lstrip(".")
    name = "%d_%d%s.%s" % (int(time.time()), random.randint(1000, 9999), os.urandom(3).hex(), ext)
    f.save(os.path.join(d, name))
    return "uploads/%s/%s" % (subdir, name)


def delete_file(rel):
    if not rel:
        return
    rel = str(rel).replace("\\", "/")
    if not rel.startswith("uploads/"):
        return
    p = os.path.join(PATHS["uploads"], rel[len("uploads/"):])
    try:
        if os.path.isfile(p):
            os.unlink(p)
    except OSError:
        pass


def month_after(ts):
    """Mốc đầu tháng kế tiếp của ts — dùng cho quy tắc lọc 'đến ngày' theo tháng."""
    d = datetime.fromtimestamp(ts)
    y, m = (d.year + 1, 1) if d.month == 12 else (d.year, d.month + 1)
    return int(datetime(y, m, 1).timestamp())


# ──────────────────────────────────────────────────────────
def create_app(paths):
    global PATHS
    PATHS = paths

    web_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "web")
    web_dir = os.path.abspath(web_dir)
    if not os.path.isdir(web_dir):          # khi chạy trong file exe
        import sys
        web_dir = os.path.join(getattr(sys, "_MEIPASS", "."), "web")

    app = Flask(__name__, static_folder=None)
    app.secret_key = _secret_key(paths)
    app.config["MAX_CONTENT_LENGTH"] = 256 * 1024 * 1024   # cho file nhập lớn

    # ── Hết hạn / gỡ kích hoạt → chặn mọi truy cập ──
    @app.before_request
    def _lock_gate():
        if not LOCK["on"]:
            return None
        from flask import request as _rq
        p = _rq.path or "/"
        if p.endswith(".php"):
            return jsonify(ok=False, locked=True, msg=LOCK_MSG), 403
        return LOCK_PAGE, 403, {"Content-Type": "text/html; charset=utf-8"}

    # ── Giao diện ──
    @app.route("/")
    @app.route("/index.html")
    def index():
        return send_from_directory(web_dir, "index.html")

    # ── File đính kèm (scan, văn bản kết quả) ──
    @app.route("/uploads/<path:rel>")
    def uploads(rel):
        return send_from_directory(PATHS["uploads"], rel)

    @app.route("/auth.php", methods=["POST"])
    def auth_php():
        return handle_auth()

    @app.route("/api.php", methods=["GET", "POST"])
    def api_php():
        return handle_api()

    @app.route("/ocr.php", methods=["POST"])
    def ocr_php():
        import ocr
        return ocr.handle(PATHS)

    @app.route("/ocr_part.php", methods=["GET"])
    def ocr_part_php():
        import ocr
        return ocr.send_part(PATHS, request.args.get("f", ""))

    return app


def _secret_key(paths):
    p = os.path.join(os.path.dirname(paths["db"]), ".seckey")
    try:
        with open(p, "rb") as f:
            k = f.read()
        if len(k) >= 32:
            return k
    except OSError:
        pass
    k = os.urandom(32)
    try:
        with open(p, "wb") as f:
            f.write(k)
    except OSError:
        pass
    return k


# ══════════════════════════════════════════════════════════
#  ĐĂNG NHẬP / TÀI KHOẢN  (auth.php)
# ══════════════════════════════════════════════════════════
def handle_auth():
    act = S(request.form.get("action"))

    if act == "check":
        if session.get("uid"):
            return ok(role=session["role"], username=session["username"],
                      hoten=session["hoten"])
        return jsonify({"ok": False})

    if act == "need_setup":
        # Chưa có admin nào → màn hình đăng nhập sẽ hỏi đặt mật khẩu lần đầu
        n = db.q1("SELECT COUNT(*) c FROM users WHERE role='admin'")
        return ok(setup=(not n or not n["c"]))

    if act == "setup_admin":
        n = db.q1("SELECT COUNT(*) c FROM users WHERE role='admin'")
        if n and n["c"]:
            return err("Đã có tài khoản admin. Dùng chức năng đổi mật khẩu.")
        u = S(request.form.get("username"))
        p = S(request.form.get("password"))
        p2 = S(request.form.get("password2"))
        h = S(request.form.get("hoten")) or "Quản Trị Viên"
        e = _check_newpass(u, p, p2)
        if e:
            return err(e)
        try:
            db.ex("INSERT INTO users(username,password,role,hoten) VALUES(?,?,?,?)",
                  (u, db.pwhash(p), "admin", h))
        except Exception:
            return err("Tên đăng nhập đã tồn tại")
        row = db.q1("SELECT id,username,role,hoten FROM users WHERE username=?", (u,))
        session["uid"] = row["id"]; session["username"] = row["username"]
        session["role"] = row["role"]; session["hoten"] = row["hoten"] or row["username"]
        session.permanent = True
        return ok(role=row["role"], username=row["username"], hoten=session["hoten"])

    if act == "reset_admin":
        # Quên mật khẩu admin: dán mã mở khóa đã nhập khi chạy exe lần đầu
        import activation
        codes = activation.saved_codes(PATHS.get("cfg") or "")
        if not codes:
            return err("Máy này chưa kích hoạt nên không có mã để đối chiếu.")
        got = "".join(c for c in (request.form.get("code") or "").upper()
                      if c in "0123456789ABCDEF")
        if len(got) < 100:
            return err("Chưa dán đủ mã mở khóa.")
        import hmac as _hmac
        if not any(_hmac.compare_digest(got, c) for c in codes):
            return err("Mã mở khóa không đúng với máy này.")
        row = db.q1("SELECT id,username FROM users WHERE role='admin' ORDER BY id LIMIT 1")
        p = S(request.form.get("password"))
        p2 = S(request.form.get("password2"))
        uname = row["username"] if row else S(request.form.get("username"))
        e = _check_newpass(uname, p, p2)
        if e:
            return err(e)
        if row:
            db.ex("UPDATE users SET password=?,active=1 WHERE id=?", (db.pwhash(p), row["id"]))
        else:
            db.ex("INSERT INTO users(username,password,role,hoten) VALUES(?,?,?,?)",
                  (uname, db.pwhash(p), "admin", "Quản Trị Viên"))
        return ok(username=uname,
                  msg="Đã đặt mật khẩu mới cho tài khoản admin: %s. Hãy đăng nhập "
                      "bằng tên này." % uname)

    if act == "login":
        import unicodedata as _ud
        u = _ud.normalize("NFC", S(request.form.get("username")))
        row = db.q1("SELECT id,username,role,hoten,password FROM users "
                    "WHERE username=? AND active=1 LIMIT 1", (u,))
        if not row:
            # không phân biệt chữ hoa / thường ở tên đăng nhập
            row = db.q1("SELECT id,username,role,hoten,password FROM users "
                        "WHERE username=? COLLATE NOCASE AND active=1 "
                        "ORDER BY id LIMIT 1", (u,))
        raw = request.form.get("password") or ""
        # mật khẩu lúc tạo / đặt lại đã bỏ dấu cách đầu-cuối → thử cả hai dạng
        tries = []
        for v in (raw, raw.strip(), _ud.normalize("NFC", raw),
                  _ud.normalize("NFC", raw.strip())):
            if v not in tries:
                tries.append(v)
        if row and any(db.pwcheck(row["password"], v) for v in tries):
            session["uid"] = row["id"]
            session["username"] = row["username"]
            session["role"] = row["role"]
            session["hoten"] = row["hoten"] or row["username"]
            session.permanent = True
            return ok(role=row["role"], username=row["username"],
                      hoten=session["hoten"])
        return err("Sai tên đăng nhập hoặc mật khẩu")

    if act == "logout":
        session.clear()
        return ok()

    if act == "change_pass":
        if not session.get("uid"):
            return err("Chưa đăng nhập")
        uid = I(session["uid"])
        cur = db.q1("SELECT username,password FROM users WHERE id=?", (uid,))
        if not cur or not db.pwcheck(cur["password"], request.form.get("old_pass") or ""):
            return err("Mật khẩu cũ không đúng")
        new = S(request.form.get("new_pass"))
        e = _check_newpass(cur["username"], new, new)
        if e:
            return err(e)
        if db.pwcheck(cur["password"], new):
            return err("Mật khẩu mới trùng mật khẩu cũ")
        db.ex("UPDATE users SET password=? WHERE id=?", (db.pwhash(new), uid))
        return ok(msg="Đổi mật khẩu thành công")

    if act == "list_users":
        if not is_admin():
            return err("Không có quyền")
        return ok(data=db.q("SELECT id,username,hoten,active,created_at "
                            "FROM users WHERE role='user' ORDER BY id ASC"))

    if act == "create_user":
        if not is_admin():
            return err("Không có quyền")
        u = S(request.form.get("username"))
        p = S(request.form.get("password"))
        h = S(request.form.get("hoten"))
        if not u or len(p) < 4:
            return err("Tên đăng nhập và mật khẩu (min 4 ký tự) bắt buộc")
        try:
            db.ex("INSERT INTO users(username,password,role,hoten) VALUES(?,?,?,?)",
                  (u, db.pwhash(p), "user", h))
        except Exception:
            return err("Tên đăng nhập đã tồn tại")
        return ok(msg="Tạo tài khoản thành công")

    if act == "reset_pass":
        if not is_admin():
            return err("Không có quyền")
        uid, p = I(request.form.get("uid")), S(request.form.get("new_pass"))
        if uid <= 0 or len(p) < 4:
            return err("Dữ liệu không hợp lệ")
        db.ex("UPDATE users SET password=? WHERE id=? AND role='user'",
              (db.pwhash(p), uid))
        return ok(msg="Đặt lại mật khẩu thành công")

    if act == "toggle_user":
        if not is_admin():
            return err("Không có quyền")
        db.ex("UPDATE users SET active=? WHERE id=? AND role='user'",
              (I(request.form.get("active")), I(request.form.get("uid"))))
        return ok()

    if act == "delete_user":
        if not is_admin():
            return err("Không có quyền")
        db.ex("DELETE FROM users WHERE id=? AND role='user'",
              (I(request.form.get("uid")),))
        return ok()

    return err("Action không hợp lệ")


# ══════════════════════════════════════════════════════════
#  API CHÍNH  (api.php)
# ══════════════════════════════════════════════════════════
def handle_api():
    act = S(request.form.get("action") or request.args.get("action"))
    fn = _ACTIONS.get(act)
    if fn:
        return fn()
    return err("Action không hợp lệ: " + act)


# ── DANH MỤC ──────────────────────────────────────────────
def a_dm_all():
    data = {"gs": {}, "xm": {}}
    for r in db.q("SELECT tab,loai,gia_tri FROM danhmuc ORDER BY tab,loai,thu_tu,id"):
        data.setdefault(r["tab"], {}).setdefault(r["loai"], []).append(r["gia_tri"])
    return ok(data=data)


def a_dm_add():
    if not can_edit():
        return err("Không có quyền")
    tab, loai, val = (S(request.form.get("tab")), S(request.form.get("loai")),
                      S(request.form.get("val")))
    if not tab or not loai or not val:
        return err("Thiếu dữ liệu")
    db.ex("INSERT OR IGNORE INTO danhmuc(tab,loai,gia_tri) VALUES(?,?,?)",
          (tab, loai, val))
    return ok()


def a_dm_del():
    if not can_edit():
        return err("Không có quyền")
    db.ex("DELETE FROM danhmuc WHERE tab=? AND loai=? AND gia_tri=?",
          (S(request.form.get("tab")), S(request.form.get("loai")),
           S(request.form.get("val"))))
    return ok()


# ── LỌC CHUNG cho danh sách ───────────────────────────────
def _common_filters(w, p, sdt_col):
    g = request.args.get
    for key, col in (("donvi", "donvi"), ("loaidt", "loaidt"),
                     ("tinhchat", "tinhchat"), ("doituong", "doituong")):
        if g(key):
            w.append("%s=?" % col); p.append(S(g(key)))
    if g("canbo"):
        w.append("canbo LIKE ?"); p.append("%" + S(g("canbo")) + "%")
    if g("kw"):
        kw = "%" + S(g("kw")).lower() + "%"
        w.append("(pylower(kyhieu) LIKE ? OR pylower(hoten) LIKE ? "
                 "OR pylower(%s) LIKE ? OR pylower(noidung) LIKE ? "
                 "OR pylower(soca) LIKE ?)" % sdt_col)
        p.extend([kw] * 5)


def _luc(r):
    """Lực lượng hiệu lực của một yêu cầu (đơn vị cấp phòng quyết định)."""
    return ir.detect_lucluong(r.get("donvi") or "", r.get("lucluong") or "",
                              r.get("tinhchat") or "", r.get("doituong") or "")


def _loc_luc(rows):
    """Gán lực lượng theo đơn vị + tính chất + loại ĐT, rồi lọc An ninh/Cảnh sát."""
    for r in rows:
        r["lucluong"] = _luc(r)
    want = S(request.args.get("lucluong"))
    return [r for r in rows if r["lucluong"] == want] if want else rows


def _tk(rows):
    tk = {}
    for r in rows:
        dt = r.get("doituong") or "Khác"
        e = tk.setdefault(dt, {"sl": 0, "dts": []})
        e["sl"] += 1
        if r.get("hoten"):
            e["dts"].append(r["hoten"])
    return tk


# ── GIÁM SÁT ──────────────────────────────────────────────
def a_gs_list():
    w, p = ["1=1"], []
    tu  = date_to_ts(request.args.get("tu"))  if request.args.get("tu")  else None
    den = date_to_ts(request.args.get("den")) if request.args.get("den") else None
    # LỌC NGÀY — khoảng giao nhau, so CHÍNH XÁC từng ngày:
    #   yêu cầu [ngaynhan … ngayxong] giao với điều kiện [tu … den]
    #   → ngaynhan <= den  VÀ  ngayxong >= tu
    if tu and den:
        w.append("(ngaynhan > 0 AND ngayxong > 0 AND ngaynhan <= ? AND ngayxong >= ?)")
        p.extend([den, tu])
    elif tu:
        w.append("(ngayxong > 0 AND ngayxong >= ?)"); p.append(tu)
    elif den:
        w.append("(ngaynhan > 0 AND ngaynhan <= ?)"); p.append(den)
    _common_filters(w, p, "sdtgiamsat")

    rows = db.q(
        "SELECT g.*, "
        "(SELECT COUNT(*) FROM gs_ketqua WHERE giamsat_id=g.id) so_kq, "
        "(SELECT COALESCE(SUM(so_trang),0) FROM gs_ketqua WHERE giamsat_id=g.id) tong_trang "
        "FROM giamsat g WHERE " + " AND ".join(w) +
        " ORDER BY g.ngayxong DESC, g.id DESC", p)
    rows = _loc_luc(rows)
    for r in rows:
        r["ngaynhan_f"] = ts_to_date(r["ngaynhan"])
        r["ngayxong_f"] = ts_to_date(r["ngayxong"])
    return ok(data=rows, tk=_tk(rows), total=len(rows))


def a_gs_get():
    rid = I(request.args.get("id"))
    row = db.q1("SELECT * FROM giamsat WHERE id=?", (rid,))
    if not row:
        return err("Không tìm thấy")
    row["ngaynhan_f"] = ts_to_date(row["ngaynhan"])
    row["ngayxong_f"] = ts_to_date(row["ngayxong"])
    row["lucluong"] = _luc(row)
    row["ketqua"] = db.q("SELECT * FROM gs_ketqua WHERE giamsat_id=? ORDER BY id ASC",
                         (rid,))
    return ok(data=row)


def _gs_form():
    f = request.form.get
    return dict(
        kyhieu=S(f("kyhieu")), hoten=S(f("hoten")), loaidt=S(f("loaidt")),
        tinhchat=S(f("tinhchat")), lucluong=S(f("lucluong")),
        doituong=S(f("doituong")), soca=S(f("soca")), noidung=S(f("noidung")),
        sdt=S(f("sdt")), ngaynhan=date_to_ts(f("ngaynhan")),
        ngayxong=date_to_ts(f("ngayxong")), donvi=S(f("donvi")),
        phoihop=S(f("phoihop")), canbo=S(f("canbo")), ghichu=S(f("ghichu")),
        ngayyc=S(f("ngayyc")), namsinh=S(f("namsinh")))


def _ap_luc(d):
    d["lucluong"] = ir.lucluong_phong(d["donvi"]) or d["lucluong"] or _luc(d)
    return d


# ══════════════════════════════════════════════════════════
#  KIỂM TRA TRÙNG khi đọc scan (trước khi lưu)
#  TRÙNG YÊU CẦU = cùng Số YC + cùng Đơn vị + cùng Ngày BĐ và Ngày KT.
#  Ngoài ra báo thêm trường nào trùng (SĐT, họ tên) để người dùng tự quyết.
# ══════════════════════════════════════════════════════════
def _dup_so(kyhieu):
    t = S(kyhieu).split(",")[0]
    t = re.split(r"\s+ng[àa]y\b", t, flags=re.I)[0]
    return re.sub(r"\s+", "", t).upper()


def _dup_dv(dv):
    t = ir.strip_vn(S(dv))
    m = re.search(r"(?<![a-z0-9])p\s*([ac])\s*0?(\d{1,2})(?!\d)", t)
    if m:
        return "p%s%02d" % (m.group(1), int(m.group(2)))
    t = re.sub(r"\b(cong an|ca)\b", " ", t)
    return re.sub(r"[^a-z0-9]", "", t)


def _dup_dates(*vals):
    out = []
    for v in vals:
        if isinstance(v, int) or (isinstance(v, str) and v.isdigit() and len(v) > 8):
            if int(v):
                out.append(time.strftime("%d/%m/%Y", time.localtime(int(v))))
            continue
        for m in re.finditer(r"(\d{1,2})\s*[/.\-]\s*(\d{1,2})\s*[/.\-]\s*(\d{2,4})", S(v)):
            y = m.group(3)
            y = int("20" + y) if len(y) == 2 else int(y)
            out.append("%02d/%02d/%04d" % (int(m.group(1)), int(m.group(2)), y))
    return tuple(out)


def _dup_phones(t):
    return {re.sub(r"\D", "", x) for x in re.split(r"[;,/\n]| - ", S(t))
            if len(re.sub(r"\D", "", x)) >= 8}


def _dup_name(t):
    import unicodedata
    return re.sub(r"\s+", " ", unicodedata.normalize("NFC", S(t))).strip().lower()


def a_dup_check():
    if not can_write():
        return err("Cần đăng nhập")
    import json as _json
    tab = "xm" if request.form.get("tab") == "xm" else "gs"
    try:
        rows = _json.loads(request.form.get("rows") or "[]")
    except Exception:
        rows = []
    if tab == "gs":
        recs = db.q("SELECT id,kyhieu,hoten,donvi,sdtgiamsat AS sdt,ngaynhan,ngayxong "
                     "FROM giamsat")
    else:
        recs = db.q("SELECT id,kyhieu,hoten,donvi,sdtxacminh AS sdt,ngaynhan,ngayxong "
                     "FROM xacminh")
    idx = []
    for r in recs:
        r = dict(r)
        dts = _dup_dates(r["ngaynhan"], r["ngayxong"]) if tab == "gs" else _dup_dates(r["ngayxong"])
        idx.append((r, _dup_so(r["kyhieu"]), _dup_dv(r["donvi"]), dts,
                    _dup_phones(r["sdt"]), _dup_name(r["hoten"])))
    out = []
    for x in rows:
        so, dv = _dup_so(x.get("kyhieu")), _dup_dv(x.get("donvi"))
        dts = _dup_dates(x.get("ngaynhan"), x.get("ngayxong")) if tab == "gs" \
            else _dup_dates(x.get("ngayxong"))
        ph, nm = _dup_phones(x.get("sdt")), _dup_name(x.get("hoten"))
        best, bkey = None, (-1, -1)
        for r, rso, rdv, rdts, rph, rnm in idx:
            f = []
            if so and so == rso:
                f.append("Số YC")
            if dv and dv == rdv:
                f.append("Đơn vị")
            if dts and dts == rdts:
                f.append("Ngày BĐ-KT")
            if ph and ph & rph:
                f.append("SĐT")
            if nm and nm == rnm:
                f.append("Họ tên")
            if not ({"Số YC", "SĐT", "Họ tên"} & set(f)):
                continue
            dup = "Số YC" in f and "Đơn vị" in f and "Ngày BĐ-KT" in f
            key = (1 if dup else 0, len(f))
            if key > bkey:
                bkey, best = key, (r, f, dup)
        if best:
            r, f, dup = best
            out.append({"dup": dup, "fields": f, "id": r["id"],
                        "kyhieu": S(r["kyhieu"]), "hoten": S(r["hoten"])})
        else:
            out.append({"dup": False, "fields": []})
    return ok(data=out)


def a_gs_add():
    if not can_write():
        return err("Cần đăng nhập để thêm dữ liệu")
    d = _ap_luc(_gs_form())
    scan = upload_file("scan", "gs")

    warns = []
    if d["hoten"]:
        if db.q1("SELECT id FROM giamsat WHERE pylower(TRIM(hoten))=? LIMIT 1",
                 (d["hoten"].lower(),)):
            warns.append("trùng họ tên")
    if d["sdt"]:
        if db.q1("SELECT id FROM giamsat WHERE TRIM(sdtgiamsat)=? LIMIT 1",
                 (d["sdt"],)):
            warns.append("trùng số điện thoại")

    try:
        nid = db.ex(
            "INSERT INTO giamsat(kyhieu,hoten,loaidt,tinhchat,lucluong,doituong,"
            "soca,noidung,sdtgiamsat,ngaynhan,ngayxong,donvi,doiphoihop,canbo,"
            "ghichu,scan_file,ngayyc,namsinh) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
            (d["kyhieu"], d["hoten"], d["loaidt"], d["tinhchat"], d["lucluong"],
             d["doituong"], d["soca"], d["noidung"], d["sdt"], d["ngaynhan"],
             d["ngayxong"], d["donvi"], d["phoihop"], d["canbo"], d["ghichu"], scan,
             d["ngayyc"], d["namsinh"]))
    except Exception as e:
        return err("Lỗi lưu CSDL: %s" % e)

    msg = "Lưu thành công"
    if request.form.get("nowarn"):
        warns = []                      # đã xem báo trùng lúc đọc scan → không báo lại
    if warns:
        msg += " (Lưu ý: " + ", ".join(warns) + ")"
    return ok(id=nid, msg=msg, warns=warns)


def a_gs_edit():
    if not can_edit():
        return err("Không có quyền sửa")
    rid = I(request.form.get("id"))
    d = _ap_luc(_gs_form())
    # Ô Ngày yêu cầu / Loại ĐT đã bỏ khỏi giao diện → giữ nguyên giá trị cũ khi sửa
    old = db.q1("SELECT ngayyc, loaidt FROM giamsat WHERE id=?", (rid,)) or {}
    for k in ("ngayyc", "loaidt"):
        if k not in request.form:
            d[k] = S(old[k]) if old and old[k] is not None else ""
    scan = upload_file("scan", "gs")
    sql = ("UPDATE giamsat SET kyhieu=?,hoten=?,loaidt=?,tinhchat=?,lucluong=?,"
           "doituong=?,soca=?,noidung=?,sdtgiamsat=?,ngaynhan=?,ngayxong=?,"
           "donvi=?,doiphoihop=?,canbo=?,ghichu=?,ngayyc=?,namsinh=?")
    p = [d["kyhieu"], d["hoten"], d["loaidt"], d["tinhchat"], d["lucluong"],
         d["doituong"], d["soca"], d["noidung"], d["sdt"], d["ngaynhan"],
         d["ngayxong"], d["donvi"], d["phoihop"], d["canbo"], d["ghichu"],
         d["ngayyc"], d["namsinh"]]
    if scan:
        sql += ",scan_file=?"; p.append(scan)
    sql += " WHERE id=?"; p.append(rid)
    db.ex(sql, p)
    return ok(msg="Cập nhật thành công")


def _del_guard(allow_user=False):
    """Xóa yêu cầu phải nhập đúng MẬT KHẨU ADMIN.
    - Tài khoản Admin: nhập mật khẩu của mình (hoặc của Admin khác).
    - Tài khoản phụ (khi allow_user=True, tức xóa từng yêu cầu): phải nhập mật khẩu của 1 Admin.
    - Xóa tất cả: chỉ Admin."""
    if not is_admin() and not (allow_user and can_edit()):
        return "Chỉ tài khoản Admin mới được xóa" if not allow_user else "Không có quyền xóa"
    pw = request.form.get("delpw") or ""
    if not pw:
        return "Chưa nhập mật khẩu Admin"
    for row in db.q("SELECT password FROM users WHERE role='admin'"):
        if db.pwcheck(row["password"], pw) or db.pwcheck(row["password"], pw.strip()):
            return None
    return "Mật khẩu Admin không đúng"


def a_gs_del():
    e = _del_guard(allow_user=True)
    if e:
        return err(e)
    rid = I(request.form.get("id"))
    row = db.q1("SELECT scan_file FROM giamsat WHERE id=?", (rid,))
    if row:
        delete_file(row["scan_file"])
    for kq in db.q("SELECT file_word FROM gs_ketqua WHERE giamsat_id=?", (rid,)):
        delete_file(kq["file_word"])
    db.ex("DELETE FROM giamsat WHERE id=?", (rid,))
    return ok()


def a_gs_del_all():
    if not is_admin():
        return err("Chỉ tài khoản Admin mới được xóa tất cả")
    if S(request.form.get("confirm")) != "XOA TAT CA":
        return err("Chưa xác nhận đúng")
    e = _del_guard()
    if e:
        return err(e)
    cnt = db.q1("SELECT COUNT(*) c FROM giamsat")["c"]
    for r in db.q("SELECT scan_file FROM giamsat WHERE scan_file<>''"):
        delete_file(r["scan_file"])
    for r in db.q("SELECT file_word FROM gs_ketqua WHERE file_word<>''"):
        delete_file(r["file_word"])
    db.ex("DELETE FROM gs_ketqua")
    db.ex("DELETE FROM giamsat")
    db.ex("DELETE FROM sqlite_sequence WHERE name='giamsat'")
    return ok(deleted=cnt)


def a_gs_kq_add():
    if not can_write():
        return err("Cần đăng nhập")
    fw = upload_file("file_word", "gs")
    nid = db.ex("INSERT INTO gs_ketqua(giamsat_id,so_vb,ngay_vb,tom_tat,"
                "file_word,so_trang) VALUES(?,?,?,?,?,?)",
                (I(request.form.get("gid")), S(request.form.get("sovb")),
                 S(request.form.get("ngayvb")), S(request.form.get("tomtat")),
                 fw, I(request.form.get("sotrang"))))
    return ok(id=nid)


def a_gs_kq_del():
    if not can_edit():
        return err("Không có quyền")
    rid = I(request.form.get("id"))
    row = db.q1("SELECT file_word FROM gs_ketqua WHERE id=?", (rid,))
    if row:
        delete_file(row["file_word"])
    db.ex("DELETE FROM gs_ketqua WHERE id=?", (rid,))
    return ok()


# ── XÁC MINH ──────────────────────────────────────────────
_XEND = ("CASE WHEN ngayxong IS NOT NULL AND ngayxong<>'' "
         "AND ngayxong NOT GLOB '*[^0-9]*' THEN CAST(ngayxong AS INTEGER) "
         "ELSE ngaynhan END")


def a_xm_list():
    w, p = ["1=1"], []
    tu  = date_to_ts(request.args.get("tu"))  if request.args.get("tu")  else None
    den = date_to_ts(request.args.get("den")) if request.args.get("den") else None
    # Lọc ngày giống giám sát — xác minh có ngayxong dạng chữ nên ép về số
    if tu and den:
        w.append("(ngaynhan > 0 AND ngaynhan <= ? AND (%s) >= ?)" % _XEND)
        p.extend([den, tu])
    elif tu:
        w.append("((%s) >= ?)" % _XEND); p.append(tu)
    elif den:
        w.append("(ngaynhan > 0 AND ngaynhan <= ?)"); p.append(den)
    _common_filters(w, p, "sdtxacminh")
    lyc = S(request.args.get("loaiyc"))
    if lyc:
        w.append("loaiyc LIKE ?"); p.append("%" + lyc + "%")

    rows = db.q(
        "SELECT x.*, "
        "(SELECT COUNT(*) FROM xm_ketqua WHERE xacminh_id=x.id) so_kq, "
        "(SELECT COALESCE(SUM(so_trang),0) FROM xm_ketqua WHERE xacminh_id=x.id) tong_trang "
        "FROM xacminh x WHERE " + " AND ".join(w) +
        " ORDER BY x.ngaynhan DESC, x.id DESC", p)
    rows = _loc_luc(rows)
    for r in rows:
        r["ngaynhan_f"] = ts_to_date(r["ngaynhan"])
    return ok(data=rows, tk=_tk(rows), total=len(rows))


def a_xm_get():
    rid = I(request.args.get("id"))
    row = db.q1("SELECT * FROM xacminh WHERE id=?", (rid,))
    if not row:
        return err("Không tìm thấy")
    row["ngaynhan_f"] = ts_to_date(row["ngaynhan"])
    row["lucluong"] = _luc(row)
    row["ketqua"] = db.q("SELECT * FROM xm_ketqua WHERE xacminh_id=? ORDER BY id ASC",
                         (rid,))
    return ok(data=row)


def _xm_form():
    f = request.form.get
    return dict(
        kyhieu=S(f("kyhieu")), hoten=S(f("hoten")), loaidt=S(f("loaidt")),
        tinhchat=S(f("tinhchat")), lucluong=S(f("lucluong")),
        doituong=S(f("doituong")), soca=S(f("soca")), noidung=S(f("noidung")),
        sdt=S(f("sdt")), ngaynhan=date_to_ts(f("ngaynhan")),
        ngayxong=S(f("ngayxong")), donvi=S(f("donvi")),
        phoihop=S(f("phoihop")), canbo=S(f("canbo")), ghichu=S(f("ghichu")),
        ngayyc=S(f("ngayyc")), namsinh=S(f("namsinh")))


def a_xm_add():
    if not can_write():
        return err("Cần đăng nhập để thêm dữ liệu")
    d = _ap_luc(_xm_form())
    d["loaiyc"] = S(request.form.get("loaiyc"))
    d["ngaynhan"] = d["ngaynhan"] or date_to_ts(hom_nay())
    scan = upload_file("scan", "xm")

    warns = []
    if d["hoten"]:
        if db.q1("SELECT id FROM xacminh WHERE pylower(TRIM(hoten))=? LIMIT 1",
                 (d["hoten"].lower(),)):
            warns.append("trùng họ tên")
    if d["sdt"]:
        if db.q1("SELECT id FROM xacminh WHERE TRIM(sdtxacminh)=? LIMIT 1",
                 (d["sdt"],)):
            warns.append("trùng số điện thoại")

    try:
        nid = db.ex(
            "INSERT INTO xacminh(kyhieu,hoten,loaidt,tinhchat,lucluong,doituong,"
            "soca,noidung,sdtxacminh,ngaynhan,ngayxong,donvi,canbo,ghichu,scan_file,"
            "ngayyc,namsinh,doiphoihop,loaiyc)"
            " VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
            (d["kyhieu"], d["hoten"], d["loaidt"], d["tinhchat"], d["lucluong"],
             d["doituong"], d["soca"], d["noidung"], d["sdt"], d["ngaynhan"],
             d["ngayxong"], d["donvi"], d["canbo"], d["ghichu"], scan,
             d["ngayyc"], d["namsinh"], d["phoihop"], d["loaiyc"]))
    except Exception as e:
        return err("Lỗi lưu CSDL: %s" % e)

    msg = "Lưu thành công"
    if request.form.get("nowarn"):
        warns = []
    if warns:
        msg += " (Lưu ý: " + ", ".join(warns) + ")"
    return ok(id=nid, msg=msg, warns=warns)


def a_xm_edit():
    if not can_edit():
        return err("Không có quyền sửa")
    rid = I(request.form.get("id"))
    d = _ap_luc(_xm_form())
    d["loaiyc"] = S(request.form.get("loaiyc"))
    # Ô Ngày yêu cầu / Loại ĐT đã bỏ khỏi giao diện → giữ nguyên giá trị cũ khi sửa
    old = db.q1("SELECT ngayyc, loaidt, canbo, loaiyc, doiphoihop FROM xacminh "
                "WHERE id=?", (rid,)) or {}
    for k, col in (("phoihop", "doiphoihop"), ("loaiyc", "loaiyc")):
        if k not in request.form:
            d[k] = S(old[col]) if old and old[col] is not None else ""
    for k in ("ngayyc", "loaidt", "canbo"):
        if k not in request.form:
            d[k] = S(old[k]) if old and old[k] is not None else ""
    scan = upload_file("scan", "xm")
    sql = ("UPDATE xacminh SET kyhieu=?,hoten=?,loaidt=?,tinhchat=?,lucluong=?,"
           "doituong=?,soca=?,noidung=?,sdtxacminh=?,ngaynhan=?,ngayxong=?,"
           "donvi=?,canbo=?,ghichu=?,ngayyc=?,namsinh=?,doiphoihop=?,loaiyc=?")
    p = [d["kyhieu"], d["hoten"], d["loaidt"], d["tinhchat"], d["lucluong"],
         d["doituong"], d["soca"], d["noidung"], d["sdt"], d["ngaynhan"],
         d["ngayxong"], d["donvi"], d["canbo"], d["ghichu"],
         d["ngayyc"], d["namsinh"], d["phoihop"], d["loaiyc"]]
    if scan:
        sql += ",scan_file=?"; p.append(scan)
    sql += " WHERE id=?"; p.append(rid)
    db.ex(sql, p)
    return ok(msg="Cập nhật thành công")


def a_xm_del():
    e = _del_guard(allow_user=True)
    if e:
        return err(e)
    rid = I(request.form.get("id"))
    row = db.q1("SELECT scan_file FROM xacminh WHERE id=?", (rid,))
    if row:
        delete_file(row["scan_file"])
    for kq in db.q("SELECT file_word FROM xm_ketqua WHERE xacminh_id=?", (rid,)):
        delete_file(kq["file_word"])
    db.ex("DELETE FROM xacminh WHERE id=?", (rid,))
    return ok()


def a_xm_del_all():
    if not is_admin():
        return err("Chỉ tài khoản Admin mới được xóa tất cả")
    if S(request.form.get("confirm")) != "XOA TAT CA":
        return err("Chưa xác nhận đúng")
    e = _del_guard()
    if e:
        return err(e)
    cnt = db.q1("SELECT COUNT(*) c FROM xacminh")["c"]
    for r in db.q("SELECT scan_file FROM xacminh WHERE scan_file<>''"):
        delete_file(r["scan_file"])
    for r in db.q("SELECT file_word FROM xm_ketqua WHERE file_word<>''"):
        delete_file(r["file_word"])
    db.ex("DELETE FROM xm_ketqua")
    db.ex("DELETE FROM xacminh")
    db.ex("DELETE FROM sqlite_sequence WHERE name='xacminh'")
    return ok(deleted=cnt)


def a_xm_kq_add():
    if not can_write():
        return err("Cần đăng nhập")
    fw = upload_file("file_word", "xm")
    nid = db.ex("INSERT INTO xm_ketqua(xacminh_id,so_vb,ngay_vb,tom_tat,"
                "file_word,so_trang) VALUES(?,?,?,?,?,?)",
                (I(request.form.get("xid")), S(request.form.get("sovb")),
                 S(request.form.get("ngayvb")), S(request.form.get("tomtat")),
                 fw, I(request.form.get("sotrang"))))
    return ok(id=nid)


def a_xm_kq_del():
    if not can_edit():
        return err("Không có quyền")
    rid = I(request.form.get("id"))
    row = db.q1("SELECT file_word FROM xm_ketqua WHERE id=?", (rid,))
    if row:
        delete_file(row["file_word"])
    db.ex("DELETE FROM xm_ketqua WHERE id=?", (rid,))
    return ok()


# ══════════════════════════════════════════════════════════
#  ĐỌC FILE NHẬP HÀNG LOẠT
# ══════════════════════════════════════════════════════════
def _sid():
    if "sid" not in session:
        session["sid"] = os.urandom(12).hex()
    return session["sid"]


def a_parse_import():
    if not can_write():
        return err("Cần đăng nhập")
    f = request.files.get("file")
    if not f or not f.filename:
        return err("Chưa chọn file")

    ext = os.path.splitext(f.filename)[1].lower().lstrip(".")
    allowed = ["csv", "xlsx", "xls", "docx", "doc"]
    if ext not in allowed:
        return err("Định dạng không hỗ trợ. Chỉ nhận: " + ", ".join(allowed))

    import tempfile
    tmp = os.path.join(tempfile.gettempdir(),
                       "imp_%d_%d.%s" % (int(time.time()),
                                         random.randint(1000, 9999), ext))
    f.save(tmp)
    try:
        arr = ir.read_file(tmp, ext)
    finally:
        try:
            os.unlink(tmp)
        except OSError:
            pass

    if not arr or len(arr) < 2:
        return err("File rỗng hoặc không đọc được bảng dữ liệu. "
                   "Nếu là .xls/.doc cũ cần cài LibreOffice, "
                   "hoặc lưu lại thành .xlsx/.csv.")

    # Dòng tiêu đề
    h_idx = 0
    for n in range(min(len(arr), 6)):
        joined = ir.strip_vn(" ".join(str(c) for c in arr[n]))
        if ("ho ten" in joined or "ky hieu" in joined or "stt" in joined
                or "so yeu cau" in joined or "ten doi tuong" in joined):
            h_idx = n
            break

    tab = "xm" if S(request.form.get("tab")) == "xm" else "gs"
    map_fn = ir.map_header_xm if tab == "xm" else ir.map_header
    if ir.is_mau_moi(arr[h_idx]):
        # Mẫu Excel mới: chỉ lấy 11 cột quy định, cột dư bỏ qua
        headers = ir.map_headers_moi(arr[h_idx])
    else:
        headers = [map_fn(h) for h in arr[h_idx]]

    rows = []
    for n in range(h_idx + 1, len(arr)):
        r = arr[n]
        if all(str(c).strip() == "" for c in r):
            continue
        obj = {}
        for idx, key in enumerate(headers):
            if key and key != "stt":
                cell = str(r[idx]) if idx < len(r) and r[idx] is not None else ""
                cell = cell.replace("\u00a0", " ")
                obj[key] = re.sub(r"\s+", " ", cell).strip()

        # Mẫu Excel mới: "Thời gian thực hiện yêu cầu" = "9/9/2025-9/12/2025"
        #   → ngày đầu vào Ngày bắt đầu, ngày sau vào Ngày kết thúc
        if "thoigian" in obj:
            bd, kt = ir.split_thoigian(obj.pop("thoigian"))
            if bd and tab != "xm" and not obj.get("ngaynhan"):
                obj["ngaynhan"] = bd
            if kt and not obj.get("ngayxong"):
                # Xác minh: ô "Ngày BĐ - KT" giữ dạng khoảng "bd-kt"
                obj["ngayxong"] = (bd + "-" + kt) if (tab == "xm" and bd) else kt
        if "ngayyc" in obj:
            obj["ngayyc"] = ir.excel_date(obj["ngayyc"])
        if "namsinh" in obj:
            obj["namsinh"] = ir.excel_date(obj["namsinh"])
        if "ngaynhan" in obj:
            obj["ngaynhan"] = ir.excel_date(obj["ngaynhan"])
        if tab == "xm" and not obj.get("ngaynhan"):
            obj["ngaynhan"] = hom_nay()
        if "ngayxong" in obj:
            v = obj["ngayxong"]
            # Xác minh: cột "Ngày BĐ-KT" là khoảng thời gian dạng chữ
            obj["ngayxong"] = v if (tab == "xm" and re.search(r"[-–]|đến", v)) \
                else ir.excel_date(v)
        if "doituong" in obj:
            obj["doituong"] = ir.map_doituong(obj["doituong"])
        obj["lucluong"] = ir.detect_lucluong(
            obj.get("donvi", ""), obj.get("lucluong", ""),
            obj.get("tinhchat", ""), obj.get("doituong", ""))
        obj.setdefault("soqd", "")

        if not obj.get("kyhieu") and not obj.get("hoten") and not obj.get("sdt"):
            continue
        for k, v in list(obj.items()):
            obj[k] = re.sub(r"[\x00-\x08\x0B\x0C\x0E-\x1F]", "", str(v))
        rows.append(obj)

    with _import_lock:
        _import_store[_sid()] = rows

    return ok(rows=rows[:50], count=len(rows), preview_only=len(rows) > 50)


def _take_import_rows():
    with _import_lock:
        rows = _import_store.pop(_sid(), None)
    if not rows:
        try:
            rows = json.loads(request.form.get("rows") or "[]")
        except ValueError:
            rows = []
    return rows if isinstance(rows, list) else []


def a_gs_import():
    if not can_write():
        return err("Cần đăng nhập để nhập dữ liệu")
    rows = _take_import_rows()
    added = skipped = bkkhac = 0
    for r in rows:
        # Dòng chỉ có BK4.2/BK4.3 (xác minh), không có BK4.1 → không thêm vào Giám sát
        lyc_raw = ir.strip_vn(S(r.get("loaiyc")))
        if lyc_raw and ir.norm_loaiyc(lyc_raw) and \
           not re.search(r"4\s*[.,]\s*1|giam sat", lyc_raw):
            bkkhac += 1
            continue
        hoten = S(r.get("hoten")); sdt = S(r.get("sdt"))
        ngaynhan = date_to_ts(r.get("ngaynhan"))
        ngayxong = date_to_ts(r.get("ngayxong"))
        key = ir.norm_kyhieu(r.get("kyhieu"))

        # Trùng khi CẢ 5 giống: số công văn + họ tên + SĐT + ngày BĐ + ngày KT
        dup = False
        for ex_ in db.q("SELECT kyhieu FROM giamsat WHERE pylower(TRIM(hoten))=? "
                        "AND TRIM(sdtgiamsat)=? AND ngaynhan=? AND ngayxong=?",
                        (hoten.lower(), sdt, ngaynhan, ngayxong)):
            if ir.norm_kyhieu(ex_["kyhieu"]) == key:
                dup = True
                break
        if dup:
            skipped += 1
            continue

        db.ex("INSERT INTO giamsat(kyhieu,hoten,loaidt,tinhchat,lucluong,doituong,"
              "soca,soqd,noidung,sdtgiamsat,ngaynhan,ngayxong,donvi,doiphoihop,"
              "canbo,ghichu,ngayyc,namsinh) VALUES(?,?,'',?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
              (S(r.get("kyhieu")), hoten, S(r.get("tinhchat")), S(r.get("lucluong")),
               S(r.get("doituong")), S(r.get("soca")), S(r.get("soqd")),
               S(r.get("noidung")), sdt, ngaynhan, ngayxong, S(r.get("donvi")),
               S(r.get("phoihop")), S(r.get("canbo")), S(r.get("ghichu")),
               S(r.get("ngayyc")), S(r.get("namsinh"))))
        added += 1
    return ok(added=added, skipped=skipped, bkkhac=bkkhac)


def a_xm_import():
    if not can_write():
        return err("Cần đăng nhập để nhập dữ liệu")
    rows = _take_import_rows()
    added = skipped = bk41 = 0
    for r in rows:
        # Dòng chỉ có BK4.1 (giám sát), không có BK4.2/BK4.3 → không thêm vào Xác minh
        lyc_raw = ir.strip_vn(S(r.get("loaiyc")))
        if lyc_raw and not ir.norm_loaiyc(lyc_raw) and \
           re.search(r"4\s*[.,]\s*1|giam sat", lyc_raw):
            bk41 += 1
            continue
        hoten = S(r.get("hoten")); sdt = S(r.get("sdt"))
        ngaynhan = date_to_ts(r.get("ngaynhan") or hom_nay())
        ngayxong = S(r.get("ngayxong"))       # lưu nguyên dạng chữ
        key = ir.norm_kyhieu(r.get("kyhieu"))

        dup = False
        for ex_ in db.q("SELECT kyhieu FROM xacminh WHERE pylower(TRIM(hoten))=? "
                        "AND TRIM(sdtxacminh)=? AND TRIM(ngayxong)=?",
                        (hoten.lower(), sdt, ngayxong)):
            if ir.norm_kyhieu(ex_["kyhieu"]) == key:
                dup = True
                break
        if dup:
            skipped += 1
            continue

        db.ex("INSERT INTO xacminh(kyhieu,hoten,loaidt,tinhchat,lucluong,doituong,"
              "soca,soqd,noidung,sdtxacminh,ngaynhan,ngayxong,donvi,canbo,ghichu,"
              "ngayyc,namsinh,doiphoihop,loaiyc)"
              " VALUES(?,?,'',?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
              (S(r.get("kyhieu")), hoten, S(r.get("tinhchat")), S(r.get("lucluong")),
               S(r.get("doituong")), S(r.get("soca")), S(r.get("soqd")),
               S(r.get("noidung")), sdt, ngaynhan, ngayxong, S(r.get("donvi")),
               S(r.get("canbo")), S(r.get("ghichu")),
               S(r.get("ngayyc")), S(r.get("namsinh")),
               S(r.get("phoihop")), ir.norm_loaiyc(r.get("loaiyc") or "")))
        added += 1
    return ok(added=added, skipped=skipped, bk41=bk41)


_ACTIONS = {
    "dm_all": a_dm_all, "dm_add": a_dm_add, "dm_del": a_dm_del,
    "gs_list": a_gs_list, "gs_get": a_gs_get, "gs_add": a_gs_add,
    "dup_check": a_dup_check,
    "gs_edit": a_gs_edit, "gs_del": a_gs_del, "gs_del_all": a_gs_del_all,
    "gs_kq_add": a_gs_kq_add, "gs_kq_del": a_gs_kq_del,
    "xm_list": a_xm_list, "xm_get": a_xm_get, "xm_add": a_xm_add,
    "xm_edit": a_xm_edit, "xm_del": a_xm_del, "xm_del_all": a_xm_del_all,
    "xm_kq_add": a_xm_kq_add, "xm_kq_del": a_xm_kq_del,
    "parse_import": a_parse_import,
    "gs_import": a_gs_import, "xm_import": a_xm_import,
}
