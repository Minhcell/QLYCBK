# -*- coding: utf-8 -*-
"""
Lớp cơ sở dữ liệu SQLite cho Hệ thống Giám sát & Xác minh.
Thay cho MySQL của XAMPP — không cần cài gì, chạy nhiều máy LAN cùng lúc.
Dùng chế độ WAL để nhiều máy đọc/ghi đồng thời vẫn nhanh.
"""
import os
import sqlite3
import threading
import hashlib

_local = threading.local()
DB_PATH = None


def init(db_path):
    """Đặt đường dẫn file CSDL và tạo bảng nếu chưa có."""
    global DB_PATH
    DB_PATH = db_path
    os.makedirs(os.path.dirname(db_path), exist_ok=True)
    con = _new_conn()
    _create_schema(con)
    con.commit()


def _new_conn():
    con = sqlite3.connect(DB_PATH, timeout=30, check_same_thread=False)
    con.row_factory = sqlite3.Row
    # WAL: nhiều máy đọc trong khi 1 máy ghi — không khóa lẫn nhau
    con.execute("PRAGMA journal_mode=WAL")
    con.execute("PRAGMA synchronous=NORMAL")
    con.execute("PRAGMA busy_timeout=30000")
    con.execute("PRAGMA foreign_keys=ON")
    # LOWER() của SQLite chỉ xử lý chữ không dấu → dùng hàm Python cho tiếng Việt
    con.create_function("pylower", 1,
                        lambda v: v.lower() if isinstance(v, str) else v)
    return con


def conn():
    """Mỗi luồng (mỗi máy khách) có kết nối riêng → xử lý song song."""
    c = getattr(_local, "con", None)
    if c is None:
        c = _new_conn()
        _local.con = c
    return c


def q(sql, params=()):
    """Truy vấn trả về danh sách dòng."""
    cur = conn().execute(sql, params)
    rows = [dict(r) for r in cur.fetchall()]
    cur.close()
    return rows


def q1(sql, params=()):
    """Truy vấn trả về 1 dòng hoặc None."""
    rows = q(sql, params)
    return rows[0] if rows else None


def ex(sql, params=()):
    """Thực thi câu lệnh ghi, trả về id vừa thêm."""
    c = conn()
    cur = c.execute(sql, params)
    c.commit()
    rid = cur.lastrowid
    cur.close()
    return rid


def exmany(sql, seq):
    c = conn()
    cur = c.executemany(sql, seq)
    c.commit()
    n = cur.rowcount
    cur.close()
    return n


def sha256(s):
    return hashlib.sha256((s or "").encode("utf-8")).hexdigest()


# ── Mật khẩu ────────────────────────────────────────────────
# Lưu dạng băm có muối (PBKDF2), không lưu mật khẩu gốc.
# Vẫn chấp nhận bản băm kiểu cũ để tài khoản tạo trước đó đăng nhập được.
def pwhash(password):
    import secrets
    salt = secrets.token_bytes(16)
    h = hashlib.pbkdf2_hmac("sha256", (password or "").encode("utf-8"),
                            salt, 200000, dklen=32)
    return "pbkdf2$200000$%s$%s" % (salt.hex(), h.hex())


def pwcheck(stored, password):
    import hmac as _hmac
    stored = stored or ""
    if stored.startswith("pbkdf2$"):
        try:
            _, it, salt, want = stored.split("$", 3)
            got = hashlib.pbkdf2_hmac("sha256", (password or "").encode("utf-8"),
                                      bytes.fromhex(salt), int(it), dklen=32).hex()
            return _hmac.compare_digest(got, want)
        except Exception:
            return False
    return bool(stored) and _hmac.compare_digest(stored, sha256(password))


# ════════════════════════════════════════════════════════════
# CẤU TRÚC BẢNG — giữ đúng như MySQL cũ để mọi chức năng chạy y nguyên
# ════════════════════════════════════════════════════════════
def _create_schema(con):
    con.executescript("""
    CREATE TABLE IF NOT EXISTS users (
      id         INTEGER PRIMARY KEY AUTOINCREMENT,
      username   TEXT NOT NULL UNIQUE,
      password   TEXT NOT NULL,
      role       TEXT NOT NULL DEFAULT 'user',
      hoten      TEXT,
      active     INTEGER DEFAULT 1,
      created_at TEXT DEFAULT (datetime('now','localtime'))
    );

    CREATE TABLE IF NOT EXISTS danhmuc (
      id      INTEGER PRIMARY KEY AUTOINCREMENT,
      tab     TEXT NOT NULL,
      loai    TEXT NOT NULL,
      gia_tri TEXT NOT NULL,
      thu_tu  INTEGER DEFAULT 0,
      UNIQUE (tab, loai, gia_tri)
    );

    CREATE TABLE IF NOT EXISTS giamsat (
      id          INTEGER PRIMARY KEY AUTOINCREMENT,
      kyhieu      TEXT,
      hoten       TEXT,
      loaidt      TEXT,
      tinhchat    TEXT,
      lucluong    TEXT,
      doituong    TEXT,
      soca        TEXT,
      soqd        TEXT,
      noidung     TEXT,
      sdtgiamsat  TEXT,
      ngaynhan    INTEGER DEFAULT 0,
      ngayxong    INTEGER DEFAULT 0,
      donvi       TEXT,
      doiphoihop  TEXT,
      canbo       TEXT,
      ghichu      TEXT,
      scan_file   TEXT,
      created_at  TEXT DEFAULT (datetime('now','localtime'))
    );

    CREATE TABLE IF NOT EXISTS gs_ketqua (
      id         INTEGER PRIMARY KEY AUTOINCREMENT,
      giamsat_id INTEGER NOT NULL,
      so_vb      TEXT,
      ngay_vb    TEXT,
      tom_tat    TEXT,
      file_word  TEXT,
      so_trang   INTEGER DEFAULT 0,
      created_at TEXT DEFAULT (datetime('now','localtime')),
      FOREIGN KEY (giamsat_id) REFERENCES giamsat(id) ON DELETE CASCADE
    );

    CREATE TABLE IF NOT EXISTS xacminh (
      id          INTEGER PRIMARY KEY AUTOINCREMENT,
      kyhieu      TEXT,
      hoten       TEXT,
      loaidt      TEXT,
      tinhchat    TEXT,
      lucluong    TEXT,
      doituong    TEXT,
      soca        TEXT,
      soqd        TEXT,
      noidung     TEXT,
      sdtxacminh  TEXT,
      ngaynhan    INTEGER DEFAULT 0,
      ngayxong    TEXT,
      donvi       TEXT,
      doiphoihop  TEXT,
      canbo       TEXT,
      ghichu      TEXT,
      scan_file   TEXT,
      created_at  TEXT DEFAULT (datetime('now','localtime'))
    );

    CREATE TABLE IF NOT EXISTS xm_ketqua (
      id         INTEGER PRIMARY KEY AUTOINCREMENT,
      xacminh_id INTEGER NOT NULL,
      so_vb      TEXT,
      ngay_vb    TEXT,
      tom_tat    TEXT,
      file_word  TEXT,
      so_trang   INTEGER DEFAULT 0,
      created_at TEXT DEFAULT (datetime('now','localtime')),
      FOREIGN KEY (xacminh_id) REFERENCES xacminh(id) ON DELETE CASCADE
    );

    -- Chỉ mục giúp lọc/thống kê nhanh khi dữ liệu nhiều nghìn dòng
    CREATE INDEX IF NOT EXISTS ix_gs_ngay   ON giamsat(ngaynhan, ngayxong);
    CREATE INDEX IF NOT EXISTS ix_gs_donvi  ON giamsat(donvi);
    CREATE INDEX IF NOT EXISTS ix_gs_ll     ON giamsat(lucluong);
    CREATE INDEX IF NOT EXISTS ix_gs_dt     ON giamsat(doituong);
    CREATE INDEX IF NOT EXISTS ix_xm_ngay   ON xacminh(ngaynhan);
    CREATE INDEX IF NOT EXISTS ix_xm_donvi  ON xacminh(donvi);
    CREATE INDEX IF NOT EXISTS ix_xm_ll     ON xacminh(lucluong);
    CREATE INDEX IF NOT EXISTS ix_xm_dt     ON xacminh(doituong);
    """)

    # KHÔNG tạo sẵn tài khoản nào. Lần đầu chạy, người dùng tự đặt mật khẩu
    # admin ngay trên màn hình đăng nhập.

    # Danh mục mặc định
    n = con.execute("SELECT COUNT(*) c FROM danhmuc").fetchone()["c"]
    if n == 0:
        _seed_danhmuc(con)


def _seed_danhmuc(con):
    donvi = ['PC01','PC02','PC03','PC04','PC05','PC06','PC08','PC10',
             'PA01','PA02','PA03','PA04','PA05',
             'CA Biên Hòa','CA Vĩnh Cửu','CA Trảng Bom','CA Thống Nhất',
             'CATX Long Khánh','CA Long Thành','CA Tân Phú','CA Định Quán',
             'CA Cẩm Mỹ','CA Nhơn Trạch','CA Xuân Lộc']
    loaidt   = ['Di động','Cố định','VoIP','Sim rác','Khác']
    tinhchat = ['Hình sự','Ma túy','Kinh tế','An ninh','Môi trường','Khác']
    doituong = ['Chuyên án','Hiềm nghi','Sưu tra','Truy nã','Truy tìm','Truy xét',
                'QLNV','KTNV','LQANQG','Khiếu kiện','Vụ án','Khác']
    rows = []
    for tab in ('gs', 'xm'):
        for loai, vals in (('donvi', donvi), ('loaidt', loaidt),
                           ('tinhchat', tinhchat), ('doituong', doituong)):
            for i, v in enumerate(vals, 1):
                rows.append((tab, loai, v, i))
    con.executemany(
        "INSERT OR IGNORE INTO danhmuc(tab,loai,gia_tri,thu_tu) VALUES(?,?,?,?)",
        rows)


def ensure_column(table, column, decl):
    """Thêm cột nếu CSDL cũ còn thiếu (giống ensureColumn bên PHP)."""
    cols = [r["name"] for r in q("PRAGMA table_info(%s)" % table)]
    if column not in cols:
        ex("ALTER TABLE %s ADD COLUMN %s %s" % (table, column, decl))
