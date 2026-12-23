# -*- coding: utf-8 -*-
"""Hàm dùng chung — chuyển từ config.php sang Python."""
import re
import time
from datetime import datetime


def hom_nay():
    """Ngày hiện tại của máy chủ, dạng d/m/yyyy (Ngày Đến mặc định — xác minh)."""
    t = datetime.now()
    return "%d/%d/%d" % (t.day, t.month, t.year)


def date_to_ts(d):
    """dd/mm/yyyy → timestamp (giống dateToTs trong config.php)."""
    if not d:
        return 0
    s = str(d).strip().replace("/", "-").replace(".", "-")
    if not s:
        return 0
    m = re.match(r"^(\d{1,2})-(\d{1,2})-(\d{2,4})$", s)
    if m:
        day, mon, yr = int(m.group(1)), int(m.group(2)), m.group(3)
        yr = int("20" + yr) if len(yr) == 2 else int(yr)
        try:
            return int(datetime(yr, mon, day).timestamp())
        except ValueError:
            return 0
    m = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})$", s)
    if m:
        try:
            return int(datetime(int(m.group(1)), int(m.group(2)),
                                int(m.group(3))).timestamp())
        except ValueError:
            return 0
    return 0


def ts_to_date(ts):
    """timestamp → dd/mm/yyyy (giống tsToDate)."""
    try:
        ts = int(ts or 0)
    except (TypeError, ValueError):
        return ""
    return time.strftime("%d/%m/%Y", time.localtime(ts)) if ts else ""


def s(v):
    """Chuỗi an toàn, đã cắt khoảng trắng."""
    return str(v).strip() if v is not None else ""


def i(v, default=0):
    try:
        return int(str(v).strip())
    except (TypeError, ValueError):
        return default


_VN_MAP = str.maketrans({
    **{c: 'a' for c in 'àáạảãâầấậẩẫăằắặẳẵ'},
    **{c: 'e' for c in 'èéẹẻẽêềếệểễ'},
    **{c: 'i' for c in 'ìíịỉĩ'},
    **{c: 'o' for c in 'òóọỏõôồốộổỗơờớợởỡ'},
    **{c: 'u' for c in 'ùúụủũưừứựửữ'},
    **{c: 'y' for c in 'ỳýỵỷỹ'},
    'đ': 'd',
})


def strip_vn(v):
    """Bỏ dấu tiếng Việt để so khớp (giống importStripVN)."""
    t = str(v or "").strip().lower().replace("\u00a0", " ")
    t = t.translate(_VN_MAP)
    return re.sub(r"\s+", " ", t).strip()
