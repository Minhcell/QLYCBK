# -*- coding: utf-8 -*-
"""
ĐỌC FILE NHẬP HÀNG LOẠT (Excel .xlsx/.xls, CSV, Word .docx/.doc)
Chuyển nguyên logic từ import_reader.php — giữ đúng mọi quy tắc đã thống nhất.
"""
import csv
import html
import io
import os
import re
import shutil
import subprocess
import tempfile
import time
import zipfile
from datetime import datetime, timedelta

from helpers import strip_vn


# ════════════════════════════════════════════════════════════
def read_file(path, ext):
    ext = (ext or "").lower()
    if ext == "csv":
        return read_csv(path)
    if ext == "xlsx":
        return read_xlsx(path)
    if ext == "xls":
        return read_xls(path)
    if ext == "docx":
        return read_docx(path)
    if ext == "doc":
        return read_doc(path)
    return []


# ── CSV ─────────────────────────────────────────────────────
def read_csv(path):
    try:
        with open(path, "rb") as f:
            raw = f.read()
    except OSError:
        return []
    if raw[:3] == b"\xef\xbb\xbf":
        raw = raw[3:]
    try:
        text = raw.decode("utf-8")
    except UnicodeDecodeError:
        text = raw.decode("windows-1252", "replace")

    lines = re.split(r"\r\n|\r|\n", text)
    # Phát hiện dấu phân cách: , ; hoặc tab
    delim = ","
    if lines:
        c, sc, t = lines[0].count(","), lines[0].count(";"), lines[0].count("\t")
        if sc > c and sc >= t:
            delim = ";"
        elif t > c and t > sc:
            delim = "\t"
    rows = []
    for row in csv.reader([ln for ln in lines if ln != ""], delimiter=delim):
        rows.append(row)
    return rows


# ── XLSX = file ZIP chứa XML ────────────────────────────────
def read_xlsx(path):
    try:
        zf = zipfile.ZipFile(path)
    except Exception:
        return []
    with zf:
        # 1. Bảng chuỗi dùng chung
        shared = []
        try:
            ss = zf.read("xl/sharedStrings.xml").decode("utf-8", "replace")
            for si in re.findall(r"<si[ >].*?</si>", ss, re.S):
                txt = "".join(re.findall(r"<t[^>]*>(.*?)</t>", si, re.S))
                shared.append(_xml_decode(txt))
        except KeyError:
            pass

        # 2. Mọi sheet — bảng dữ liệu không nhất thiết ở sheet đầu
        names = sorted(n for n in zf.namelist()
                       if re.match(r"^xl/worksheets/sheet\d+\.xml$", n))

        # 3. Chọn sheet có dòng tiêu đề khớp nhiều cột nhất
        best, best_score = [], -1
        kws = ['stt', 'ky hieu', 'ho ten', 'sdt', 'loai dt',
               'ngay bd', 'ngay kt', 'don vi',
               'so yeu cau', 'ten doi tuong', 'thue bao', 'nam sinh']
        for n in names:
            try:
                sheet = zf.read(n).decode("utf-8", "replace")
            except Exception:
                continue
            rows = _parse_sheet_xml(sheet, shared)
            if not rows:
                continue
            score = 0
            for r in rows[:8]:
                joined = strip_vn(" ".join(str(x) for x in r))
                hit = sum(1 for k in kws if k in joined)
                score = max(score, hit)
            if score > best_score or (score == best_score and len(rows) > len(best)):
                best_score, best = score, rows
    return best


def _parse_sheet_xml(sheet, shared):
    rows = []
    for row_xml in re.findall(r"<row[^>]*>(.*?)</row>", sheet, re.S):
        cells = []
        # Ô trống dạng <c .../> phải bắt TRƯỚC, nếu không nó nuốt luôn ô kế bên
        # (lỗi cũ: ô Bí số trống nhận số rác, cột Thời gian bị mất)
        for m in re.finditer(r"<c\s([^>]*?)/>|<c\s([^>]*[^/])>(.*?)</c>", row_xml, re.S):
            attr = m.group(1) or m.group(2) or ""
            body = m.group(3) or ""
            col = len(cells)
            rr = re.search(r'r="([A-Z]+)\d+"', attr)
            if rr:
                col = _col_to_num(rr.group(1))
            typ = ""
            tt = re.search(r't="([^"]+)"', attr)
            if tt:
                typ = tt.group(1)
            val = ""
            vv = re.search(r"<v[^>]*>(.*?)</v>", body, re.S)
            if vv:
                val = vv.group(1)
                if typ == "s":
                    idx = int(val or 0)
                    val = shared[idx] if 0 <= idx < len(shared) else ""
                else:
                    val = _xml_decode(val)
            else:
                it = re.search(r"<t[^>]*>(.*?)</t>", body, re.S)
                if it:
                    val = _xml_decode(it.group(1))
            while len(cells) < col:
                cells.append("")
            if col < len(cells):
                cells[col] = val
            else:
                cells.append(val)
        rows.append(cells)
    return rows


def _col_to_num(col):
    n = 0
    for ch in col:
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def _xml_decode(v):
    return html.unescape(v or "")


# ── XLS / DOC cũ — nhờ LibreOffice chuyển đổi ───────────────
def _find_lo():
    for p in (r"C:\Program Files\LibreOffice\program\soffice.exe",
              r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
              "/usr/bin/soffice", "/usr/bin/libreoffice"):
        if os.path.exists(p):
            return p
    return shutil.which("soffice") or shutil.which("libreoffice") or ""


def _convert(path, to):
    lo = _find_lo()
    if not lo:
        return ""
    out = tempfile.mkdtemp(prefix="qlyc_conv_")
    try:
        subprocess.run([lo, "--headless", "--convert-to", to,
                        "--outdir", out, path],
                       timeout=120, stdout=subprocess.DEVNULL,
                       stderr=subprocess.DEVNULL)
    except Exception:
        return ""
    base = os.path.splitext(os.path.basename(path))[0] + "." + to
    full = os.path.join(out, base)
    return full if os.path.exists(full) else ""


def read_xls(path):
    f = _convert(path, "csv")
    if not f:
        return []
    try:
        return read_csv(f)
    finally:
        _rm(f)


def read_doc(path):
    f = _convert(path, "docx")
    if not f:
        return []
    try:
        return read_docx(f)
    finally:
        _rm(f)


def _rm(p):
    try:
        os.unlink(p)
        os.rmdir(os.path.dirname(p))
    except OSError:
        pass


# ── DOCX — lấy bảng đầu tiên ────────────────────────────────
def read_docx(path):
    try:
        with zipfile.ZipFile(path) as zf:
            xml = zf.read("word/document.xml").decode("utf-8", "replace")
    except Exception:
        return []
    tm = re.search(r"<w:tbl>(.*?)</w:tbl>", xml, re.S)
    if not tm:
        return []
    rows = []
    for tr in re.findall(r"<w:tr[ >].*?</w:tr>", tm.group(1), re.S):
        cells = []
        for tc in re.findall(r"<w:tc[ >](.*?)</w:tc>", tr, re.S):
            txt = "".join(re.findall(r"<w:t[^>]*>(.*?)</w:t>", tc, re.S))
            cells.append(_xml_decode(txt))
        rows.append(cells)
    return rows


# ════════════════════════════════════════════════════════════
# MAP TÊN CỘT — TAB GIÁM SÁT
# ════════════════════════════════════════════════════════════
def map_header(h):
    t = strip_vn(h)
    if t == "":
        return None
    if re.search(r"^stt$|^so tt|thu tu", t):                       return "stt"
    # ── Mẫu Excel mới: Số yêu cầu, Ngày yêu cầu, Năm sinh, Số thuê bao/IMEI,
    #    Bí số chuyên án, Thời gian thực hiện yêu cầu (dd/mm/yyyy-dd/mm/yyyy)
    if re.search(r"thoi gian thuc hien|thoi gian yeu cau|thoi gian hieu luc|thoi han thuc hien", t):
        return "thoigian"
    if re.search(r"ngay yeu cau|ngay yc", t):                      return "ngayyc"
    if re.search(r"so yeu cau", t):                                 return "kyhieu"
    if re.search(r"nam sinh|ngay sinh", t):                         return "namsinh"
    if re.search(r"thue bao|imei", t):                              return "sdt"
    if re.search(r"bi so", t):                                      return "soca"
    if re.search(r"ky hieu|kyhieu|so yc|so cong van", t):           return "kyhieu"
    if re.search(r"ho ten|hoten|ho va ten|ten doi tuong", t):       return "hoten"
    if re.search(r"so dien thoai|sdt|dien thoai", t):               return "sdt"
    if re.search(r"loai doi tuong|loai dt|^doi tuong", t):          return "doituong"
    if re.search(r"ma chuyen an|chuyen an|ma ca|so ho so|soca", t): return "soca"
    if re.search(r"so quyet dinh|quyet dinh|so qd|^qd$", t):        return "soqd"
    if re.search(r"noi dung|noidung|vu viec", t):                   return "noidung"
    if re.search(r"tinh chat|tinhchat", t):                         return "tinhchat"
    if re.search(r"ngay bat dau|bat dau|ngay nhan|tu ngay|ngay bd|^bd$|ngay b d", t):
        return "ngaynhan"
    if re.search(r"ngay ket thuc|ket thuc|ngay xong|den ngay|ngay kt|^kt$", t):
        return "ngayxong"
    if re.search(r"don vi|donvi", t):                               return "donvi"
    if re.search(r"luc luong|lucluong|^ll$", t):                    return "lucluong"
    if re.search(r"trinh sat|phoi hop|phoihop", t):                 return "phoihop"
    if re.search(r"can bo|canbo|thuc hien", t) and not re.search(r"ket qua", t):
        return "canbo"
    if re.search(r"ket qua|ketqua|ghi chu|ghichu", t):              return "ghichu"
    return None


# ════════════════════════════════════════════════════════════
# MAP TÊN CỘT — TAB XÁC MINH (cấu trúc file khác giám sát)
#   Nội dung → SĐT xác minh | Ngày đến → ngaynhan | Ngày BĐ-KT → ngayxong
#   Cán bộ phối hợp → LĐ/CB thực hiện
# ════════════════════════════════════════════════════════════
def map_header_xm(h):
    t = strip_vn(h)
    if t == "":
        return None
    if re.search(r"^stt$|^so tt|thu tu", t):                   return "stt"
    # ── Mẫu Excel mới (giống giám sát) ──
    if re.search(r"thoi gian thuc hien|thoi gian yeu cau|thoi gian hieu luc|thoi han thuc hien", t):
        return "thoigian"
    if re.search(r"ngay yeu cau|ngay yc", t):                  return "ngayyc"
    if re.search(r"so yeu cau", t):                             return "kyhieu"
    if re.search(r"nam sinh|ngay sinh", t):                     return "namsinh"
    if re.search(r"thue bao|imei", t):                          return "sdt"
    if re.search(r"bi so", t):                                  return "soca"
    if re.search(r"vu viec", t) and not re.search(r"ma ca|chuyen an|so ho so", t):
        return "noidung"
    if re.search(r"ky hieu|kyhieu|so yc|so cong van", t):       return "kyhieu"
    if re.search(r"ho ten|hoten|ho va ten|ten doi tuong", t):   return "hoten"
    if re.search(r"loai doi tuong|loai dt|^doi tuong", t):      return "doituong"
    if re.search(r"ma ca|ma chuyen an|chuyen an|vu viec|so ho so|soca", t):
        return "soca"
    if re.search(r"tinh chat|tinhchat|^t\.?chat", t):           return "tinhchat"
    if re.search(r"noi dung|noidung", t):                       return "sdt"
    if re.search(r"so dien thoai|sdt|dien thoai", t):           return "sdt"
    if re.search(r"ngay den|^den$|ngay nhan", t):               return "ngaynhan"
    if re.search(r"bd\s*-\s*kt|bd kt|bat dau.*ket thuc|ngay bd|ngay kt|thoi han", t):
        return "ngayxong"
    if re.search(r"don vi|donvi", t):                           return "donvi"
    if re.search(r"luc luong|lucluong|^ll$", t):                return "lucluong"
    if re.search(r"loai yeu cau|loai yc|bien phap|^bk\b", t):
        return "loaiyc"
    if re.search(r"phoi hop|phoihop|trinh sat|lanh dao", t):
        return "phoihop"
    if re.search(r"can bo|canbo|thuc hien", t):
        return "canbo"
    if re.search(r"ket qua|ketqua|ghi chu|ghichu", t):          return "ghichu"
    return None


# ════════════════════════════════════════════════════════════
# XÁC ĐỊNH LỰC LƯỢNG
#   1. Cột "Lực lượng" trong file
#   2. ĐƠN VỊ: PA01..PA09 → An ninh | PC01..PC11, CA địa phương → Cảnh sát
#   3. TÍNH CHẤT / ĐỐI TƯỢNG riêng của một lực lượng
#      (Truy nã / Truy tìm / Truy xét / Chuyên án dùng chung → phải dựa đơn vị)
# ════════════════════════════════════════════════════════════
# Lực lượng: ưu tiên TÍNH CHẤT, rồi LOẠI ĐỐI TƯỢNG, cuối cùng mới tới ĐƠN VỊ
_TC_CS = r"hinh su|kinh te|ma tuy|moi truong|tham nhung|chuc vu|trat tu|giao thong"\
         r"|cong nghe cao|buon lau|hang gia|co bac|ma tuy|xa hoi"
_TC_AN = r"gian diep|phan dong|lqanqg|lien quan an ninh|an ninh quoc gia|an ninh"\
         r"|khung bo|bao loan|ton giao|dan toc|chinh tri"
_DT_CS = r"\b(hn|st|tx|tt|tn)\b|hiem nghi|suu tra|truy xet|truy tim|truy na"
_DT_AN = r"\b(qlnv|ktnv|lqanqg)\b"


def lucluong_phong(donvi):
    """Đơn vị cấp phòng (PA.. / PC.. / Phòng An ninh, Cảnh sát) → lực lượng."""
    dv = strip_vn(donvi)
    m = re.search(r"(?<![a-z0-9])p\s*\.?\s*([ac])\s*\.?\s*\d", dv)
    if m:
        return "An ninh" if m.group(1) == "a" else "Cảnh sát"
    if re.search(r"phong.*an ninh", dv):
        return "An ninh"
    if re.search(r"phong.*canh sat", dv):
        return "Cảnh sát"
    return ""


def detect_lucluong(donvi, san_lucluong="", tinhchat="", doituong=""):
    """Thứ tự: đơn vị cấp phòng → lực lượng đã chọn → tính chất
    → loại đối tượng → Công an phường/xã."""
    ll = lucluong_phong(donvi)
    if ll:
        return ll
    san = strip_vn(san_lucluong)
    if "an ninh" in san:
        return "An ninh"
    if "canh sat" in san:
        return "Cảnh sát"
    tc = strip_vn(tinhchat)
    if tc:
        if re.search(_TC_AN, tc):
            return "An ninh"
        if re.search(_TC_CS, tc):
            return "Cảnh sát"
    dt = strip_vn(doituong)
    if dt:                                   # "CA" (chuyên án) dùng chung → bỏ qua
        if re.search(_DT_AN, dt):
            return "An ninh"
        if re.search(_DT_CS, dt):
            return "Cảnh sát"
    dv = strip_vn(donvi)
    if dv and re.search(r"^ca[a-z]*[\s\.]|^ca\b|cong an", dv):
        return "Cảnh sát"
    return ""


def norm_loaiyc(v):
    """BK4.2 / định vị → "Định vị"; BK4.3 / CCDL → "CCDL"; khác → rỗng."""
    t = strip_vn(v)
    out = []
    if re.search(r"dinh vi|4\s*[.,]\s*2", t):
        out.append("Định vị")
    if re.search(r"ccdl|cung cap du lieu|4\s*[.,]\s*3", t):
        out.append("CCDL")
    return ", ".join(out)


# ════════════════════════════════════════════════════════════
# CHUẨN HOÁ LOẠI ĐỐI TƯỢNG — nhận cả tên đầy đủ lẫn viết tắt
# ════════════════════════════════════════════════════════════
_DT_FULL = [
    ("chuyen an", "Chuyên án"), ("hiem nghi", "Hiềm nghi"),
    ("suu tra", "Sưu tra"),     ("truy na", "Truy nã"),
    ("truy tim", "Truy tìm"),   ("truy xet", "Truy xét"),
    ("qlnv", "QLNV"),           ("ktnv", "KTNV"),
    ("lqanqg", "LQANQG"),       ("khieu kien", "Khiếu kiện"),
    ("vu an", "Vụ án"),
]
_DT_ABBR = {"hn": "Hiềm nghi", "st": "Sưu tra", "tn": "Truy nã",
            "tt": "Truy tìm", "tx": "Truy xét", "ca": "Chuyên án"}


def map_doituong(v):
    t = re.sub(r"\s+", " ", strip_vn(v)).strip()
    if t == "":
        return ""
    for key, label in _DT_FULL:
        if key in t:
            return label
    for tok in re.split(r"[\s,;/\.]+", t):
        if tok in _DT_ABBR:
            return _DT_ABBR[tok]
    return str(v or "").strip()


# ════════════════════════════════════════════════════════════
# CHUẨN HOÁ KÝ HIỆU để so trùng — chỉ lấy SỐ CÔNG VĂN
#   "CV1396/pc04", "YC 1396/PC04" → "1396/pc04"
# ════════════════════════════════════════════════════════════
def norm_kyhieu(v):
    t = str(v or "").strip().lower()
    m = re.search(r"(\d{1,6}\s*/\s*[a-zđ0-9\-]+)", t)
    if m:
        return re.sub(r"\s+", "", m.group(1))
    m = re.search(r"(\d{2,6})", t)
    if m:
        return m.group(1)
    return re.sub(r"\s+", "", t)


# ════════════════════════════════════════════════════════════
# MẪU EXCEL MỚI (Đồng Tháp) — CHỈ NHẬN ĐÚNG 11 CỘT, CỘT DƯ BỎ QUA
# ════════════════════════════════════════════════════════════
_MOI_RULES = [
    ("loaiyc",   r"^loai (yeu cau|yc)$"),
    ("thoigian", r"^thoi gian (thuc hien|yeu cau|hieu luc)|^thoi han"),
    ("ngayyc",   r"^ngay (yeu cau|yc)$"),
    ("kyhieu",   r"^(so (yeu cau|yc)|ky hieu( yc)?)$"),
    ("donvi",    r"^don vi( yeu cau| yc)?$"),
    ("hoten",    r"^(ten doi tuong|ho ten( doi tuong)?|ho va ten)$"),
    ("namsinh",  r"^(nam sinh|ngay sinh)$"),
    ("sdt",      r"^(so )?thue bao|imei"),
    ("noidung",  r"^(vu viec|noi dung vu viec)$"),
    ("doituong", r"^loai doi tuong$"),
    ("tinhchat", r"^tinh chat$"),
    ("soca",     r"^bi so|^ma chuyen an"),
]


def _norm_moi(h):
    t = strip_vn(h)
    t = re.sub(r"[^a-z0-9]+", " ", t)
    return re.sub(r"\s+", " ", t).strip()


def is_mau_moi(header_row):
    """Hàng tiêu đề có phải mẫu Excel mới không."""
    j = " | ".join(_norm_moi(h) for h in header_row)
    return bool(re.search(r"so yeu cau|thoi gian (thuc hien|hieu luc)|bi so|thue bao", j))


def map_headers_moi(header_row):
    """Ghép cột theo mẫu mới. Cột không thuộc 11 cột → None (bỏ qua).
    Nếu 2 cột cùng nghĩa thì lấy cột đầu tiên."""
    out, used = [], set()
    for h in header_row:
        t = _norm_moi(h)
        key = None
        for k, rx in _MOI_RULES:
            if re.search(rx, t):
                key = k
                break
        if key in used:
            key = None
        if key:
            used.add(key)
        out.append(key)
    return out


# ════════════════════════════════════════════════════════════
# TÁCH "THỜI GIAN THỰC HIỆN YÊU CẦU" → (ngày bắt đầu, ngày kết thúc)
#   "09/9/2025-9/12/2025" → ("9/9/2025", "9/12/2025")
#   Nhận cả "từ 9/9/2025 đến 9/12/2025", "9/9 - 9/12/2025" (mượn năm sau)
# ════════════════════════════════════════════════════════════
def split_thoigian(v):
    t = str(v or "").strip()
    if t == "":
        return "", ""
    # Cả ô là 1 ngày dạng số serial Excel
    if re.match(r"^\d+(\.\d+)?$", t):
        d = excel_date(t)
        return d, ""
    found = re.findall(r"(\d{1,2})\s*[/\-.]\s*(\d{1,2})(?:\s*[/\-.]\s*(\d{2,4}))?", t)
    dates = []
    for dd, mm, yy in found:
        if yy and len(yy) == 2:
            yy = "20" + yy
        if not (1 <= int(dd) <= 31 and 1 <= int(mm) <= 12):
            # Ngày sai (VD "0/12/2026") → để trống nhưng GIỮ VỊ TRÍ,
            # để ngày sau vẫn vào Ngày kết thúc
            dates.append(None)
            continue
        dates.append([int(dd), int(mm), yy])
    if not any(dates):
        return "", ""
    first, last = dates[0], dates[-1] if len(dates) > 1 else None
    if first and last and not last[2] and first[2]:
        last[2] = first[2]
    if first and last and not first[2] and last[2]:
        first[2] = last[2]

    def fmt(x):
        return "%d/%d/%s" % (x[0], x[1], x[2]) if (x and x[2]) else ""
    return fmt(first), (fmt(last) if last else "")


# ════════════════════════════════════════════════════════════
# NGÀY EXCEL (số serial) → dd/mm/yyyy
# ════════════════════════════════════════════════════════════
def excel_date(v):
    t = str(v or "").strip()
    if t == "":
        return ""
    m = re.match(r"^(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})$", t)
    if m:
        y = m.group(3)
        y = "20" + y if len(y) == 2 else y
        return "%d/%d/%s" % (int(m.group(1)), int(m.group(2)), y)
    m = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})", t)
    if m:
        return "%d/%d/%s" % (int(m.group(3)), int(m.group(2)), m.group(1))
    try:
        n = float(t)
    except ValueError:
        return t
    if 20000 < n < 80000:
        # Excel đếm từ 1/1/1900, có lỗi năm nhuận 1900 → trừ 2
        d = datetime(1900, 1, 1) + timedelta(days=int(n) - 2)
        return "%d/%d/%d" % (d.day, d.month, d.year)
    return t
