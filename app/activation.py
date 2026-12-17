# -*- coding: utf-8 -*-
"""
Khóa kích hoạt — cùng cơ chế với các app khác (Đo Sóng CGI, Gọi Mã Hóa):
  Máy chủ hiện MÃ MÁY  →  bạn tạo MÃ MỞ KHÓA bằng TaoMaKhoa.apk  →  nhập vào.
Mã mở khóa được ký bằng khóa riêng; app chỉ giữ khóa công khai (UNLOCK_PUBKEY)
nên không ai tự chế mã được. Mã có thể giới hạn thời hạn hoặc vĩnh viễn.
"""
import base64
import hashlib
import json
import os
import subprocess
import time

# Khóa công khai được nhúng lúc build từ secret UNLOCK_PUBKEY (base64, Ed25519)
UNLOCK_PUBKEY = os.environ.get("UNLOCK_PUBKEY", "@@UNLOCK_PUBKEY@@")

APP_ID = "QLYC"           # mã app, nằm trong mã máy để mã của app khác không dùng được


def machine_id():
    """Mã máy: lấy từ định danh phần cứng Windows, rút gọn cho dễ đọc."""
    raw = ""
    try:
        out = subprocess.check_output(
            ["wmic", "csproduct", "get", "UUID"],
            stderr=subprocess.DEVNULL, timeout=10)
        raw = out.decode("utf-8", "ignore")
    except Exception:
        pass
    if not raw.strip():
        try:
            import winreg
            k = winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE,
                               r"SOFTWARE\Microsoft\Cryptography")
            raw = winreg.QueryValueEx(k, "MachineGuid")[0]
        except Exception:
            raw = os.environ.get("COMPUTERNAME", "") + os.environ.get("USERNAME", "")
    h = hashlib.sha256((APP_ID + "|" + raw.strip()).encode()).hexdigest().upper()
    # Dạng XXXX-XXXX-XXXX-XXXX cho dễ đọc, dễ đọc qua điện thoại
    s = h[:16]
    return "-".join(s[i:i + 4] for i in range(0, 16, 4))


def _verify(payload_b64, sig_b64):
    try:
        from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PublicKey
        pub = Ed25519PublicKey.from_public_bytes(base64.b64decode(UNLOCK_PUBKEY))
        pub.verify(base64.b64decode(sig_b64), base64.b64decode(payload_b64))
        return True
    except Exception:
        return False


def check_code(code, mid=None):
    """
    Kiểm tra mã mở khóa. Trả về (hợp_lệ, thông_báo, hạn_dùng).
    Mã có dạng: <payload base64>.<chữ ký base64>
    payload = {"m": mã máy, "app": "QLYC", "exp": 0 hoặc mốc thời gian}
    """
    mid = mid or machine_id()
    code = (code or "").strip().replace("\n", "").replace(" ", "")
    if "." not in code:
        return False, "Mã mở khóa không đúng định dạng", 0
    payload_b64, sig_b64 = code.split(".", 1)
    if not _verify(payload_b64, sig_b64):
        return False, "Mã mở khóa không hợp lệ", 0
    try:
        data = json.loads(base64.b64decode(payload_b64).decode("utf-8"))
    except Exception:
        return False, "Mã mở khóa hỏng", 0
    if data.get("app") and data["app"] != APP_ID:
        return False, "Mã này của app khác", 0
    if data.get("m") != mid:
        return False, "Mã không đúng với máy này", 0
    exp = int(data.get("exp") or 0)
    if exp and time.time() > exp:
        return False, "Mã mở khóa đã hết hạn", exp
    return True, "", exp


def load_saved(cfg_dir):
    """Đọc mã đã lưu; trả về (đã_kích_hoạt, hạn_dùng)."""
    p = os.path.join(cfg_dir, "license.json")
    if not os.path.exists(p):
        return False, 0
    try:
        with open(p, "r", encoding="utf-8") as f:
            saved = json.load(f).get("code", "")
    except Exception:
        return False, 0
    ok, _, exp = check_code(saved)
    return ok, exp


def save_code(cfg_dir, code):
    os.makedirs(cfg_dir, exist_ok=True)
    with open(os.path.join(cfg_dir, "license.json"), "w", encoding="utf-8") as f:
        json.dump({"code": code.strip()}, f)
