# -*- coding: utf-8 -*-
"""
Kích hoạt bằng chữ ký số — CÙNG CƠ CHẾ với Đo Sóng CGI / Gọi Mã Hóa.

  Máy chủ hiện MÃ MÁY (28 ký tự hex)  →  dùng Tạo Mã Khóa ký "unlock2|MÃMÁY"
  →  dán MÃ MỞ KHÓA vào app.

App chỉ chứa KHÓA CÔNG KHAI (secret UNLOCK_PUBKEY, chèn lúc build) nên chỉ
kiểm tra được, không tạo được mã.

  Mã vĩnh viễn : 128 ký tự hex = chữ ký r||s của "unlock2|MÃMÁY"
  Mã có hạn    : 136 ký tự hex = 128 ký tự chữ ký của "unlock3|MÃMÁY|SỐPHÚT"
                 + 8 ký tự hex là SỐ PHÚT. Tính giờ từ lúc nhập mã.
"""
import hashlib
import json
import os
import re
import secrets
import subprocess
import time

# Khóa công khai chèn lúc build từ secret UNLOCK_PUBKEY (base64url, 65 byte, P-256)
UNLOCK_PUBKEY = os.environ.get("UNLOCK_PUBKEY", "@@UNLOCK_PUBKEY@@")

_ALPHA = "0123456789ABCDEFGHJKMNPQRSTVWXYZ"
_state = None          # nội dung license.json đang dùng
_cfg_dir = None


def gate_on():
    """Có bật khóa kích hoạt không (khóa công khai đã được chèn chưa)."""
    k = (UNLOCK_PUBKEY or "").strip()
    return len(k) > 20 and not k.startswith("@@") and not k.startswith("__")


# ──────────────────────────────────────────────────────────
#  Lưu / đọc trạng thái
# ──────────────────────────────────────────────────────────
def _path(cfg_dir):
    return os.path.join(cfg_dir, "license.json")


def _load(cfg_dir):
    global _state, _cfg_dir
    if _state is not None and _cfg_dir == cfg_dir:
        return _state
    _cfg_dir = cfg_dir
    try:
        with open(_path(cfg_dir), "r", encoding="utf-8") as f:
            _state = json.load(f)
    except Exception:
        _state = {}
    return _state


def _save(cfg_dir):
    os.makedirs(cfg_dir, exist_ok=True)
    with open(_path(cfg_dir), "w", encoding="utf-8") as f:
        json.dump(_state, f, ensure_ascii=False)


# ──────────────────────────────────────────────────────────
#  MÃ MÁY — 28 ký tự hex: 12 hex theo lần cài + 16 hex mã thiết bị
# ──────────────────────────────────────────────────────────
def _install_id(cfg_dir):
    st = _load(cfg_dir)
    v = st.get("installId", "")
    if len(v) < 16:
        b = secrets.token_bytes(12)
        v = "".join(_ALPHA[x % 32] + _ALPHA[(x >> 3) % 32] for x in b)
        st["installId"] = v
        _save(cfg_dir)
    return v


def _device_id16(cfg_dir):
    """16 ký tự hex cố định theo máy (lấy từ định danh phần cứng Windows)."""
    raw = ""
    try:
        out = subprocess.check_output(["wmic", "csproduct", "get", "UUID"],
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
            raw = ""
    raw = re.sub(r"[^0-9a-fA-F]", "", raw)
    if len(raw) > 16:
        raw = raw[:16]
    if raw:                              # có lấy được → chèn 0 vào đầu cho đủ 16
        return raw.rjust(16, "0").upper()

    st = _load(cfg_dir)
    v = st.get("devId16", "")
    if len(v) < 16:
        v = secrets.token_bytes(8).hex().upper()
        st["devId16"] = v
        _save(cfg_dir)
    return v


def device_code_raw(cfg_dir):
    st = _load(cfg_dir)
    iid = _install_id(cfg_dir)
    gen = int(st.get("gen", 0))
    seed = ("dev2|%s|%d" % (iid, gen)) if gen > 0 else ("dev2|" + iid)
    h = hashlib.sha256(seed.encode("utf-8")).digest()
    head = "".join("%02X" % b for b in h[:6])
    return head + _device_id16(cfg_dir)


def device_code_show(cfg_dir):
    """Mã máy hiển thị, tách nhóm 4 cho dễ đọc."""
    r = device_code_raw(cfg_dir)
    return "-".join(r[i:i + 4] for i in range(0, len(r), 4))


# ──────────────────────────────────────────────────────────
#  Kiểm tra chữ ký ECDSA P-256
# ──────────────────────────────────────────────────────────
def _public_key():
    import base64
    from cryptography.hazmat.primitives.asymmetric import ec
    s = UNLOCK_PUBKEY.strip().replace("+", "-").replace("/", "_").replace("=", "")
    raw = base64.urlsafe_b64decode(s + "=" * (-len(s) % 4))
    if len(raw) != 65 or raw[0] != 4:
        raise ValueError("khóa công khai không hợp lệ")
    return ec.EllipticCurvePublicKey.from_encoded_point(ec.SECP256R1(), raw)


def _verify_msg(msg, sig_hex):
    try:
        from cryptography.hazmat.primitives import hashes
        from cryptography.hazmat.primitives.asymmetric import ec, utils as asu
        if len(sig_hex) % 2 == 1:
            sig_hex = sig_hex[:-1]
        sig = bytes.fromhex(sig_hex)
        if len(sig) != 64:
            return False
        r = int.from_bytes(sig[:32], "big")
        s = int.from_bytes(sig[32:], "big")
        der = asu.encode_dss_signature(r, s)
        _public_key().verify(der, msg.encode("utf-8"),
                             ec.ECDSA(hashes.SHA256()))
        return True
    except Exception:
        return False


def code_minutes(dev, hex_code):
    """Số phút của mã: 0 = vĩnh viễn, -1 = mã sai."""
    if len(hex_code) == 128:
        return 0 if _verify_msg("unlock2|" + dev, hex_code) else -1
    if len(hex_code) == 136:
        try:
            mins = int(hex_code[128:], 16)
        except ValueError:
            return -1
        if mins > 0 and _verify_msg("unlock3|%s|%d" % (dev, mins), hex_code[:128]):
            return mins
    return -1


# ──────────────────────────────────────────────────────────
#  Giờ hiện tại không lùi được (chống chỉnh lùi đồng hồ máy)
# ──────────────────────────────────────────────────────────
def _now(cfg_dir):
    st = _load(cfg_dir)
    seen = int(st.get("maxSeen", 0))
    n = max(int(time.time() * 1000), seen)
    if n - seen > 30000:
        st["maxSeen"] = n
        _save(cfg_dir)
    return n


# ──────────────────────────────────────────────────────────
#  Giao diện dùng bởi cửa sổ khởi động
# ──────────────────────────────────────────────────────────
def check_code(cfg_dir, code):
    """Kiểm tra mã nhập vào. Trả về (hợp_lệ, thông_báo, số_phút)."""
    hx = re.sub(r"[^0-9A-F]", "", (code or "").upper())
    if not hx:
        return False, "Chưa nhập mã mở khóa", -1
    mins = code_minutes(device_code_raw(cfg_dir), hx)
    if mins < 0:
        return False, "Mã mở khóa không đúng với máy này", -1
    return True, "", mins


def save_code(cfg_dir, code):
    """Lưu mã và mốc bắt đầu tính hạn."""
    st = _load(cfg_dir)
    sig = re.sub(r"[^0-9A-F]", "", (code or "").upper())
    st["sig"] = sig
    # Mã đầu tiên từng nhập trên máy này — dùng để đặt lại mật khẩu admin
    # khi quên. Giữ nguyên kể cả sau này gia hạn bằng mã khác.
    if not st.get("sig_first"):
        st["sig_first"] = sig
    st["start"] = _now(cfg_dir)
    st["expired"] = False
    _save(cfg_dir)


def saved_codes(cfg_dir):
    """Các mã mở khóa đã dùng trên máy này (mã đầu tiên và mã hiện tại)."""
    if not cfg_dir:
        return []
    st = _load(cfg_dir)
    out = []
    for k in ("sig_first", "sig"):
        v = st.get(k)
        if v and v not in out:
            out.append(v)
    return out


def status(cfg_dir):
    """
    Trạng thái kích hoạt.
    Trả về (đã_kích_hoạt, hạn_dùng_giây hoặc 0 nếu vĩnh viễn, vừa_hết_hạn).
    """
    if not gate_on():
        return True, 0, False            # chưa chèn khóa → không yêu cầu kích hoạt
    st = _load(cfg_dir)
    sig = st.get("sig")
    if not sig:
        return False, 0, bool(st.get("expired"))
    mins = code_minutes(device_code_raw(cfg_dir), sig)
    if mins < 0:
        return False, 0, bool(st.get("expired"))
    if mins == 0:
        return True, 0, False            # vĩnh viễn
    end = int(st.get("start", 0)) + mins * 60000
    if _now(cfg_dir) < end:
        return True, end // 1000, False
    # Hết hạn → khóa lại, đổi sang mã máy mới để xin gia hạn
    st.pop("sig", None)
    st.pop("start", None)
    st["gen"] = int(st.get("gen", 0)) + 1
    st["expired"] = True
    _save(cfg_dir)
    return False, 0, True


def deactivate(cfg_dir):
    """Gỡ kích hoạt trên máy này: xóa mã đang dùng, đổi sang MÃ MÁY MỚI
    (mã cũ không dùng lại được). Giữ mã đầu tiên để đặt lại mật khẩu admin."""
    st = _load(cfg_dir)
    st.pop("sig", None)
    st.pop("start", None)
    st["gen"] = int(st.get("gen", 0)) + 1
    st["expired"] = False
    _save(cfg_dir)


def duration_text(mins):
    """Mô tả thời hạn cho dễ đọc."""
    if mins <= 0:
        return "Vĩnh viễn"
    d, h, m = mins // 1440, (mins % 1440) // 60, mins % 60
    out = []
    if d:
        out.append("%d ngày" % d)
    if h:
        out.append("%d giờ" % h)
    if not d and m:
        out.append("%d phút" % m)
    return " ".join(out) or "%d phút" % mins
