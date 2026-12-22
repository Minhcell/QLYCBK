# -*- coding: utf-8 -*-
"""
Đọc file scan PDF/ảnh và Word (.doc/.docx) → tự động điền 9 ô nhập yêu cầu.
Chuyển nguyên logic từ ocr.php, giữ đúng mọi quy tắc đã chỉnh qua nhiều lần thử.
"""
import glob
import html
import os
import random
import re
import shutil
import subprocess
import time
import zipfile
import zlib

from flask import jsonify, request

VIET = "àáâãèéêìíòóôõùúăđĩũơưạảấầẩẫậắằẳẵặẹẻẽếềểễệỉịọỏốồổỗộớờởỡợụủứừửữựỳỷỹỵ"
VIET_RE = re.compile("[" + VIET + "]")

PATHS = {}
TMP = ""


def _ascii_tmp(pref):
    """Thư mục tạm có đường dẫn KHÔNG dấu, không ký tự lạ.
    Tesseract / Ghostscript trên Windows không mở được file trong thư mục
    có chữ tiếng Việt (VD: D:\\Dữ liệu QLYC) → đọc scan ra rỗng."""
    cands = [pref]
    if os.name == "nt":
        cands += [os.path.join(os.environ.get("ProgramData", r"C:\ProgramData"), "QLYC", "ocr_tmp"),
                  os.path.join(os.environ.get("SystemDrive", "C:") + "\\", "QLYC_ocr_tmp")]
    import tempfile
    cands.append(os.path.join(tempfile.gettempdir(), "qlyc_ocr"))
    for d in cands:
        try:
            if not d.isascii():
                continue
            os.makedirs(d, exist_ok=True)
            t = os.path.join(d, "_w.tmp")
            with open(t, "w") as fh:
                fh.write("1")
            os.remove(t)
            return d
        except Exception:
            continue
    os.makedirs(pref, exist_ok=True)
    return pref


# ══════════════════════════════════════════════════════════
def handle(paths):
    global PATHS, TMP
    PATHS = paths
    TMP = _ascii_tmp(os.path.join(paths["uploads"], "tmp"))

    f = request.files.get("scan")
    if not f or not f.filename:
        return jsonify({"ok": False, "msg": "Chưa chọn file"})

    del RUN_ERR[:]
    ext = os.path.splitext(f.filename)[1].lower().lstrip(".")
    tab = "xm" if (request.form.get("tab") or "") == "xm" else "gs"
    uid = "%d_%d" % (int(time.time()), random.randint(1000, 9999))
    log = []

    # ── WORD (.doc / .docx) ───────────────────────────────
    if ext in ("doc", "docx"):
        tmp_doc = os.path.join(TMP, "doc_%s.%s" % (uid, ext))
        f.save(tmp_doc)
        raw, log = _read_word(tmp_doc, log)
        _rm(tmp_doc)
        if len(raw.strip()) < 10:
            hint = ("File này là .doc cũ (Word 97-2003). Cần cài LibreOffice để đọc, "
                    "hoặc mở bằng Word rồi Lưu thành .docx.")
            return jsonify({"ok": False, "debug": log, "msg": hint})
        return _send(parse(raw, tab), raw, log)

    # ── PDF / ẢNH ─────────────────────────────────────────
    tmp_in = os.path.join(TMP, "scan_%s.%s" % (uid, ext))
    f.save(tmp_in)
    log.append("%dKB" % round(os.path.getsize(tmp_in) / 1024))

    raw = ""
    # BƯỚC 1: PDF có sẵn text (xuất từ Word) → đọc thẳng, không cần OCR
    if ext == "pdf":
        raw = pdf_text(tmp_in)
        log.append("pdfText=%d" % len(raw.strip()))
        if len(raw.strip()) >= 30:
            viet = len(VIET_RE.findall(raw))
            labels = bool(re.search(r"[Hh]ọ\s+(?:và\s+)?tên|[Ll]oại\s+đối\s+tượng"
                                    r"|[Đđ]iện\s+thoại", raw))
            log.append("pdfText_viet=%d labels=%d" % (viet, 1 if labels else 0))
            # PDF scan đôi khi nhúng lớp text OCR rác → bỏ, OCR lại
            if viet < 20 or not labels:
                log.append("pdfText RÁC → chuyển sang OCR")
                raw = ""

    # BƯỚC 2: OCR bằng Tesseract
    has_vie = None
    if len(raw.strip()) < 30:
        tess = find_tess()
        if not tess:
            _rm(tmp_in)
            return jsonify({
                "ok": False, "install_guide": True, "debug": log,
                "msg": "PDF/ảnh này cần OCR nhưng chưa cài Tesseract. "
                       "Nếu PDF từ Word, hãy thử lại — hoặc cài Tesseract OCR "
                       "cho file scan ảnh."})
        raw, has_vie, log = _run_ocr(tess, tmp_in, ext, uid, raw, log)

    _rm(tmp_in)
    if RUN_ERR:
        log.extend(RUN_ERR[-6:])

    if len(raw.strip()) < 20:
        msg = ("Không đọc được PDF. Nếu là PDF scan ảnh: cần cài Tesseract + "
               "Ghostscript và scan rõ ở 300 DPI. Nếu là PDF từ Word: thử mở lại "
               "bằng Word và xuất PDF chuẩn, hoặc upload thẳng file Word."
               ) if ext == "pdf" else (
               "Ảnh quá mờ hoặc không đọc được chữ. Scan lại ở 300 DPI trở lên, "
               "để thẳng, đủ sáng.")
        det = ["thư mục tạm=" + TMP]
        for x in log:
            if x.startswith("list-langs"):
                x = "có tiếng Việt" if ",vie" in x else "THIẾU gói tiếng Việt (vie)"
            elif not any(k in x for k in ("tess=", "Ghostscript", "GS_render", "no_png",
                                          "NO_TXT", "ret=", "LỖI")):
                continue
            if x not in det:
                det.append(x)
        msg += "\n\nChi tiết (chụp màn hình gửi người hỗ trợ): " + " | ".join(det[-8:])
        return jsonify({"ok": False, "debug": log, "msg": msg})

    # Thiếu gói tiếng Việt → vẫn trả kết quả nhưng kèm cảnh báo
    if has_vie is False and len(VIET_RE.findall(raw)) < 5:
        d = parse(raw, tab)
        d.update({"ok": True, "raw_text": raw[:3000], "debug": log,
                  "warning": "Tesseract chưa có gói tiếng Việt nên đọc sai dấu. "
                             "Hãy cài file vie.traineddata vào thư mục tessdata "
                             "của Tesseract để đọc đúng tiếng Việt."})
        return jsonify(d)

    return _send(parse(raw, tab), raw, log)


def _send(d, raw, log):
    d.update({"ok": True, "raw_text": raw[:3000], "debug": log})
    return jsonify(d)


def _rm(p):
    try:
        os.unlink(p)
    except OSError:
        pass


RUN_ERR = []


def _run(cmd, timeout=180):
    kw = {}
    if os.name == "nt":
        kw["creationflags"] = 0x08000000          # CREATE_NO_WINDOW
    try:
        r = subprocess.run(cmd, capture_output=True, timeout=timeout,
                           stdin=subprocess.DEVNULL, **kw)
        if r.returncode != 0:
            err = (r.stderr or b"").decode("utf-8", "replace").strip().splitlines()
            RUN_ERR.append("%s ret=%d %s" % (os.path.basename(str(cmd[0])), r.returncode,
                                             (err[-1] if err else "")[:160]))
        return r.returncode, (r.stdout or b"").decode("utf-8", "replace")
    except Exception as e:
        RUN_ERR.append("%s LỖI %s" % (os.path.basename(str(cmd[0])), str(e)[:160]))
        return -1, ""


# ══════════════════════════════════════════════════════════
#  ĐỌC WORD
# ══════════════════════════════════════════════════════════
def _read_word(tmp_doc, log):
    with open(tmp_doc, "rb") as fh:
        head = fh.read(8)
    is_zip = head[:2] == b"PK"
    is_ole = head[:4] == b"\xd0\xcf\x11\xe0"
    log.append("magic=%s zip=%d ole=%d" % (head[:4].hex(), is_zip, is_ole))

    raw = ""
    if is_zip:
        raw = docx_read(tmp_doc)
        log.append("ziparchive=%d" % len(raw.strip()))

    # LibreOffice — ép xuất UTF-8 để giữ đúng dấu tiếng Việt
    if len(raw.strip()) < 20:
        lo = find_lo()
        log.append("LibreOffice=" + (lo or "KHÔNG có"))
        if lo:
            base = os.path.splitext(os.path.basename(tmp_doc))[0]
            rc, _ = _run([lo, "--headless", "--convert-to",
                          "txt:Text (encoded):UTF8", "--outdir", TMP, tmp_doc])
            lt = os.path.join(TMP, base + ".txt")
            log.append("LO_ret=%d txt=%d" % (rc, int(os.path.exists(lt))))
            if os.path.exists(lt):
                with open(lt, "rb") as fh:
                    data = fh.read()
                if data[:3] == b"\xef\xbb\xbf":
                    data = data[3:]
                for enc in ("utf-8", "utf-16", "utf-16-le", "cp1258",
                            "windows-1252", "latin-1"):
                    try:
                        dec = data.decode(enc)
                    except (UnicodeDecodeError, LookupError):
                        continue
                    if len(dec.strip()) > 20:
                        raw = dec
                        log.append("LO_enc=" + enc)
                        break
                _rm(lt)

    # .doc cũ (OLE) — bóc text thô
    if len(raw.strip()) < 20 and is_ole:
        raw = doc_ole_text(tmp_doc)
        log.append("oleText=%d" % len(raw.strip()))

    return raw, log


def docx_read(p):
    try:
        with zipfile.ZipFile(p) as z:
            xml = z.read("word/document.xml").decode("utf-8", "replace")
    except Exception:
        return ""
    return xml2txt(xml)


def xml2txt(xml):
    xml = re.sub(r'<w:br\s+w:type="page"\s*/>', "\n\n", xml, flags=re.I)
    xml = re.sub(r"<w:br[^/]*/>", "\n", xml, flags=re.I)
    xml = re.sub(r"</w:p>", "\n", xml, flags=re.I)
    xml = re.sub(r"</w:r>", " ", xml, flags=re.I)
    t = re.sub(r"<[^>]*>", "", xml)
    t = html.unescape(t)
    t = re.sub(r"[ \t]{2,}", " ", t)
    return t.strip()


def doc_ole_text(p):
    try:
        with open(p, "rb") as fh:
            c = fh.read()
    except OSError:
        return ""
    out = ""
    # Word lưu nội dung dạng UTF-16LE
    for m in re.finditer(rb"(?:[\x20-\x7E\xC0-\xFF][\x00\x01]){4,}", c):
        try:
            out += m.group(0).decode("utf-16-le", "ignore") + " "
        except Exception:
            pass
    if len(out.strip()) < 30:
        out = ""
        for m in re.finditer(rb"[\x20-\x7E\xC0-\xFF]{4,}", c):
            chunk = m.group(0).decode("cp1258", "ignore")
            if re.search(r"[a-zA-ZÀ-ỹ]{3,}", chunk):
                out += chunk + "\n"
    out = re.sub(r"[ \t]{2,}", " ", out)
    out = re.sub(r"\n{2,}", "\n", out)
    return out.strip()


# ══════════════════════════════════════════════════════════
#  ĐỌC TEXT TRỰC TIẾP TỪ PDF
# ══════════════════════════════════════════════════════════
def pdf_text(path):
    try:
        with open(path, "rb") as fh:
            data = fh.read()
    except OSError:
        return ""

    # 1. pdftotext (poppler) — chính xác nhất
    pt = find_pdftotext()
    if pt:
        out = path + ".txt"
        _run([pt, "-enc", "UTF-8", path, out])
        if os.path.exists(out):
            try:
                with open(out, "r", encoding="utf-8", errors="replace") as fh:
                    text = fh.read()
            finally:
                _rm(out)
            if len(text.strip()) > 30:
                return text

    # 2. Ghostscript txtwrite
    gs = find_gs()
    if gs:
        out = path + ".gstxt"
        _run([gs, "-dNOPAUSE", "-dBATCH", "-dNOSAFER", "-dQUIET",
              "-sDEVICE=txtwrite", "-sOutputFile=" + out, path])
        if os.path.exists(out):
            try:
                with open(out, "rb") as fh:
                    b = fh.read()
            finally:
                _rm(out)
            if b[:3] == b"\xef\xbb\xbf":
                b = b[3:]
            try:
                text = b.decode("utf-8")
            except UnicodeDecodeError:
                text = b.decode("utf-16", "replace")
            if len(text.strip()) > 30:
                return text

    # 3. Tự bóc text từ stream PDF (FlateDecode)
    text = ""
    for st in re.findall(rb"stream\r?\n(.*?)\r?\nendstream", data, re.S):
        dec = None
        for fn in (lambda x: zlib.decompress(x),
                   lambda x: zlib.decompress(x, -15)):
            try:
                dec = fn(st)
                break
            except Exception:
                pass
        if dec is None:
            dec = st
        d = dec.decode("latin-1", "replace")
        for m in re.findall(r"\(((?:[^()\\]|\\.)*)\)\s*Tj", d, re.S):
            text += pdf_unescape(m)
        for arr in re.findall(r"\[(.*?)\]\s*TJ", d, re.S):
            for m in re.findall(r"\(((?:[^()\\]|\\.)*)\)", arr, re.S):
                text += pdf_unescape(m)
        text += "\n"
    return text.strip()


def pdf_unescape(v):
    for a, b in (("\\(", "("), ("\\)", ")"), ("\\\\", "\\"),
                 ("\\n", "\n"), ("\\r", "\r"), ("\\t", "\t")):
        v = v.replace(a, b)
    return v


# ══════════════════════════════════════════════════════════
#  OCR bằng Tesseract
# ══════════════════════════════════════════════════════════
def _run_ocr(tess, tmp_in, ext, uid, raw, log):
    tess_dir = os.path.dirname(tess)
    tess_data = ""
    prefix = os.environ.get("TESSDATA_PREFIX", "")
    for td in [os.path.join(tess_dir, "tessdata"),
               os.path.join(tess_dir, "..", "tessdata"),
               r"C:\Program Files\Tesseract-OCR\tessdata",
               r"C:\Program Files (x86)\Tesseract-OCR\tessdata",
               os.path.join(prefix.rstrip("\\/"), "tessdata") if prefix else "",
               prefix]:
        if td and os.path.exists(os.path.join(td, "vie.traineddata")):
            tess_data = os.path.abspath(td)
            break
    log.append("tess=" + tess)
    log.append("tessdata=" + (tess_data or
               "KHÔNG thấy vie.traineddata ở các vị trí mặc định"))

    rc, out = _run([tess, "--list-langs"])
    langs = [l.strip() for l in out.splitlines()]
    log.append("list-langs(ret=%d)=%s" % (rc, ",".join(langs)))

    has_vie = "vie" in langs or bool(tess_data)
    lang = "vie" if has_vie else "eng"
    td_arg = ["--tessdata-dir", tess_data] if tess_data else []
    log.append("DÙNG lang=%s tdArg=%s" % (lang, tess_data or "không"))

    if ext == "pdf":
        gs = find_gs()
        if gs:
            raw, log = _ocr_pdf(gs, tess, tmp_in, uid, lang, td_arg, raw, log)
        else:
            log.append("Ghostscript KHÔNG có")

    # Ảnh jpg/png, hoặc PDF khi Ghostscript thất bại
    if len(raw.strip()) < 20:
        base = os.path.join(TMP, "scan_" + uid)
        _run([tess, tmp_in, base, "-l", lang] + td_arg +
             ["--psm", "6", "--oem", "3"])
        if os.path.exists(base + ".txt"):
            with open(base + ".txt", "r", encoding="utf-8", errors="replace") as fh:
                raw = fh.read()
            _rm(base + ".txt")
        if raw.strip() and need_phone_retry(raw) and ext != "pdf":
            extra_txt = _phone_pass(None, tess, None, tmp_in, base, 1, lang, td_arg, log)
            if extra_txt:
                raw += OCR_SDT_MARK + extra_txt

    return raw, has_vie, log


def _ocr_pdf(gs, tess, tmp_in, uid, lang, td_arg, raw, log):
    with open(tmp_in, "rb") as fh:
        data = fh.read()

    # Đếm số trang
    pages = 0
    cm = re.findall(rb"/Count\s+(\d+)", data)
    if cm:
        pages = max(int(x) for x in cm)
    if pages < 1:
        pages = len(re.findall(rb"/Type\s*/Page(?![s])", data))
    if pages < 1:
        _, o = _run([gs, "-dNOPAUSE", "-dBATCH", "-dNOSAFER", "-dQUIET",
                     "-sDEVICE=bbox", tmp_in])
        pages = o.count("HiResBoundingBox")
    if pages < 1:
        pages = 10
    log.append("pages=%d" % pages)

    sdt_extra = []
    # Render tất cả trang một lần
    pat = os.path.join(TMP, "scan_%s_p%%d.png" % uid)
    rc, _ = _run([gs, "-dNOPAUSE", "-dBATCH", "-dNOSAFER", "-dQUIET",
                  "-sDEVICE=pnggray", "-r300", "-sOutputFile=" + pat, tmp_in])
    log.append("GS_render_all ret=%d" % rc)

    for pg in range(1, pages + 1):
        png = os.path.join(TMP, "scan_%s_p%d.png" % (uid, pg))
        ptx = os.path.join(TMP, "scan_%s_p%d" % (uid, pg))

        if not os.path.exists(png):
            _run([gs, "-dNOPAUSE", "-dBATCH", "-dNOSAFER", "-dQUIET",
                  "-sDEVICE=pnggray", "-r400",
                  "-dFirstPage=%d" % pg, "-dLastPage=%d" % pg,
                  "-sOutputFile=" + png, tmp_in])

        if not os.path.exists(png) or os.path.getsize(png) < 2000:
            log.append("p%d_no_png" % pg)
            _rm(png)
            continue

        # psm 6 (khối text đều) trước
        tr, _ = _run([tess, png, ptx, "-l", lang] + td_arg +
                     ["--psm", "6", "--oem", "1"])
        pg_text = _read_txt(ptx + ".txt")
        vc = len(VIET_RE.findall(pg_text))

        # Ít chữ Việt → thử psm 4 (text nhiều cột)
        if vc < 10:
            _rm(ptx + ".txt")
            _run([tess, png, ptx, "-l", lang] + td_arg +
                 ["--psm", "4", "--oem", "1"])
            alt = _read_txt(ptx + ".txt")
            if len(VIET_RE.findall(alt)) > vc:
                pg_text = alt

        if pg_text.strip() and need_phone_retry(pg_text):
            extra_txt = _phone_pass(gs, tess, tmp_in, png, ptx, pg, lang, td_arg, log)
            if extra_txt:
                sdt_extra.append(extra_txt)

        if pg_text.strip():
            raw += "\n\n--- TRANG %d ---\n%s" % (pg, pg_text)
            log.append("p%d_ts=%d chars=%d viet=%d"
                       % (pg, tr, len(pg_text.strip()), vc))
        else:
            log.append("p%d_NO_TXT ret=%d" % (pg, tr))
        _rm(ptx + ".txt")
        _rm(png)

    if sdt_extra:
        raw += OCR_SDT_MARK + "\n".join(sdt_extra)
    return raw, log


def _phone_pass(gs, tess, tmp_in, png, ptx, pg, lang, td_arg, log):
    """Đọc lại trang để lấy số ĐT/IMEI/IMSI (chữ in nghiêng hay bị hụt số):
    psm 11 (chữ rời) trên ảnh cũ + ảnh 450 DPI psm 6 và psm 11."""
    texts = []
    _run([tess, png, ptx + "_s", "-l", lang] + td_arg + ["--psm", "11", "--oem", "1"])
    texts.append(_read_txt(ptx + "_s.txt")); _rm(ptx + "_s.txt")
    if gs and tmp_in:
        hi = ptx + "_hi.png"
        _run([gs, "-dNOPAUSE", "-dBATCH", "-dNOSAFER", "-dQUIET",
              "-sDEVICE=pnggray", "-r450", "-dFirstPage=%d" % pg, "-dLastPage=%d" % pg,
              "-sOutputFile=" + hi, tmp_in])
        if os.path.exists(hi):
            for psm in ("6", "11"):
                _run([tess, hi, ptx + "_h", "-l", lang] + td_arg + ["--psm", psm, "--oem", "1"])
                texts.append(_read_txt(ptx + "_h.txt")); _rm(ptx + "_h.txt")
            _rm(hi)
    good = [t for t in texts if t.strip() and not need_phone_retry(t)]
    log.append("p%d_sdt_retry=%d/%d" % (pg, len(good), len(texts)))
    return "\n".join(good or texts)


def _read_txt(p):
    if not os.path.exists(p):
        return ""
    with open(p, "r", encoding="utf-8", errors="replace") as fh:
        return fh.read()


# ══════════════════════════════════════════════════════════
#  TÌM PHẦN MỀM NGOÀI
# ══════════════════════════════════════════════════════════
def find_gs():
    for base in (r"C:\Program Files\gs", r"C:\Program Files (x86)\gs"):
        if not os.path.isdir(base):
            continue
        for d in sorted(os.listdir(base), reverse=True):
            for sub in (r"bin\gswin64c.exe", r"bin\gswin32c.exe"):
                p = os.path.join(base, d, sub)
                if os.path.exists(p):
                    return p
    for g in ("gswin64c", "gswin32c", "gs"):
        p = shutil.which(g)
        if p:
            return p
    return ""


def find_tess():
    la = os.environ.get("LOCALAPPDATA", "")
    for p in (r"C:\Program Files\Tesseract-OCR\tesseract.exe",
              r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
              os.path.join(la, "Programs", "Tesseract-OCR", "tesseract.exe") if la else "",
              os.path.join(la, "Tesseract-OCR", "tesseract.exe") if la else "",
              os.path.join(os.environ.get("TESSERACT_DIR", ""), "tesseract.exe")
              if os.environ.get("TESSERACT_DIR") else ""):
        if not p:
            continue
        if os.path.exists(p):
            return p
    return shutil.which("tesseract") or ""


def find_lo():
    for p in (r"C:\Program Files\LibreOffice\program\soffice.exe",
              r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
        if os.path.exists(p):
            return p
    return shutil.which("soffice") or shutil.which("libreoffice") or ""


def find_pdftotext():
    for p in (r"C:\Program Files\poppler\bin\pdftotext.exe",
              r"C:\poppler\bin\pdftotext.exe",
              r"C:\xampp\poppler\bin\pdftotext.exe"):
        if os.path.exists(p):
            return p
    return shutil.which("pdftotext") or ""


# ══════════════════════════════════════════════════════════
#  PHÂN TÍCH VĂN BẢN → 9 TRƯỜNG
# ══════════════════════════════════════════════════════════
def clean_dots(v):
    v = re.sub(r"(?<!\d)[\.…]{2,}(?!\d)", "", v)
    v = re.sub(r"_+", "", v)
    v = re.sub(r"\s+", " ", v)
    return v.strip(" \t\n\r.,;:()")


def match_doituong(t):
    l = (t or "").lower()
    for k, vs in (("Chuyên án", ["chuyên án"]), ("Hiềm nghi", ["hiềm nghi"]),
                  ("Sưu tra", ["sưu tra"]), ("Truy nã", ["truy nã", "truy na"]),
                  ("Truy tìm", ["truy tìm", "truy tim"]),
                  ("Truy xét", ["truy xét", "truy xet"]),
                  ("QLNV", ["qlnv"]), ("KTNV", ["ktnv"]), ("LQANQG", ["lqanqg"]),
                  ("Khiếu kiện", ["khiếu kiện"]), ("Vụ án", ["vụ án"])):
        for v in vs:
            if v in l:
                return k
    return ""


def match_tinhchat(t):
    l = (t or "").lower()
    for k, vs in (("Hình sự", ["hình sự"]), ("Ma túy", ["ma túy", "ma tuy"]),
                  ("Kinh tế", ["kinh tế"]), ("An ninh", ["an ninh"]),
                  ("Phản động", ["phản động"]), ("Gián điệp", ["gián điệp"]),
                  ("Môi trường", ["môi trường"])):
        for v in vs:
            if v in l:
                return k
    return ""


def norm_d(d):
    d = str(d).strip().replace("-", "/").replace(".", "/")
    p = d.split("/")
    if len(p) != 3:
        return d
    y = "20" + p[2] if len(p[2]) == 2 else p[2]
    return "%s/%s/%s" % (p[0].lstrip("0") or "0", p[1].lstrip("0") or "0", y)


def _title(v):
    return " ".join(w[:1].upper() + w[1:].lower() if w else w
                    for w in str(v).split(" "))


# ══════════════════════════════════════════════════════════
#  SỐ ĐIỆN THOẠI / IMEI / IMSI — chịu lỗi OCR (chữ in nghiêng)
# ══════════════════════════════════════════════════════════
# nhãn có thể bị OCR dính chữ ("SốIMSI", "IMEIT") nên không đòi ranh giới từ
PHONE_LABEL = (r"[Đđ]i[ệêeẹ]n\s*tho[aạ]i|S[ĐD]T|ĐTDĐ|thu[êe]\s*bao"
               r"|[I1l]M[E3]I[A-Z]?|[I1l]M[S5]I[A-Z]?|di\s*đ[oộ]ng")
OCR_SDT_MARK = "\n\n--- OCR_SDT ---\n"
# chữ hay bị đọc nhầm thành số khi scan chữ nghiêng
_OCR_DIGIT = str.maketrans({"O": "0", "o": "0", "Q": "0", "D": "0", "U": "0",
                            "I": "1", "l": "1", "|": "1", "!": "1", "i": "1",
                            "J": "1", "j": "1", "L": "1", "T": "7",
                            "S": "5", "s": "5", "B": "8", "Z": "2", "z": "2",
                            "g": "9", "q": "9", "G": "6", "b": "6", "A": "4"})


def _phone_runs(text):
    """Các cụm giống dãy số (có thể lẫn chữ đọc nhầm, dấu cách, chấm)."""
    out = []
    for m in re.finditer(r"[0-9OoQDUIl|!iJjLTSsBZzgqGbA+(][0-9OoQDUIl|!iJjLTSsBZzgqGbA\s.\-,()+]{6,30}",
                         text):
        run = m.group(0)
        if sum(ch.isdigit() for ch in run) < 6:
            continue
        # cắt tại khoảng trống lớn / dấu phẩy giữa hai số khác nhau
        for part in re.split(r",|;|\s{3,}|\s[-–/]\s", run):
            # bỏ chữ đứng riêng ở hai đầu (tên nhà mạng, chữ thường) — không phải số
            toks = part.split()
            while toks and not re.search(r"\d", toks[0]):
                toks.pop(0)
            while toks and not re.search(r"\d", toks[-1]):
                toks.pop()
            part = " ".join(toks)
            dig = re.sub(r"[\s.\-()+]", "", part).translate(_OCR_DIGIT)
            dig = re.sub(r"\D", "", dig)
            if len(dig) >= 9:
                out.append(dig)
    return out


def _norm_phone(d):
    """Chuẩn hoá: trả (số, hợp_lệ)."""
    if d.startswith("84") and len(d) == 11:
        d = "0" + d[2:]
    if len(d) == 9 and d[0] in "35789":
        d = "0" + d                      # mất số 0 đầu
    if len(d) == 10 and d[0] == "0":
        return d, True                   # di động 10 số
    if len(d) == 11 and d[0] == "0":
        return d, True                   # cố định / số cũ 11 số
    if len(d) == 15:
        return d, True                   # IMEI / IMSI
    if len(d) in (14, 16):
        return d, True                   # IMEI có/không số kiểm tra
    return d, False


def extract_phones(lines, skip=()):
    """Tìm SĐT / IMEI / IMSI trên các dòng có nhãn. Trả (chuỗi, có_số_hợp_lệ)."""
    good, bad = [], []
    for idx, ln in enumerate(lines):
        if idx in skip:
            continue
        m = re.search(PHONE_LABEL, ln, re.I)
        if not m or re.search(r"li[êe]n\s*h[êệe]", ln, re.I):
            continue
        val = ln[m.end():]
        cands = _phone_runs(val)
        if not cands and idx + 1 < len(lines) and idx + 1 not in skip \
           and not re.search(PHONE_LABEL + r"|li[êe]n\s*h[êệe]", lines[idx + 1], re.I):
            cands = _phone_runs(lines[idx + 1])
        for c in cands:
            num, ok = _norm_phone(c)
            (good if ok else bad).append(num)
    uniq = []
    for n in good:
        if n not in uniq:
            uniq.append(n)
    if uniq:
        return "; ".join(uniq), True
    return (bad[0] if bad else ""), False


def need_phone_retry(text):
    """Có nhãn SĐT/IMEI/IMSI nhưng chưa đọc ra số hợp lệ → OCR lại."""
    ls = [l.strip() for l in text.split("\n") if l.strip()]
    if not any(re.search(PHONE_LABEL, l, re.I) for l in ls):
        return False
    return not extract_phones(ls)[1]


BK_RE = r"[BbßẞD8]\s*[KkX]\s*[4A]\s*[.,:;]?\s*([123])(?!\d)"


def _span(txt):
    """Chuỗi có ngày → (ngày bắt đầu, ngày kết thúc)."""
    t = re.sub(r"[Oo]", "0", txt)
    t = re.sub(r"\s*/\s*", "/", t)
    for _ in range(2):
        t = re.sub(r"(\d)\s+(\d)", r"\1\2", t)
    ds = re.findall(r"(\d{1,2}/\d{1,2}/\d{2,4})", t)
    if len(ds) < 2:
        for o in re.findall(r"\b(\d{1,2})[^\d\s]{1,2}(\d{1,2})[^\d\s]{1,2}(20\d{2})\b", t):
            ds.append("%s/%s/%s" % o)
    if not ds:
        return None
    bd, kt = norm_d(ds[0]), (norm_d(ds[-1]) if len(ds) > 1 else "")
    mt = re.search(r"[đĐ]ến\s*(?:ng[àa]y\s*)?(\d{1,2}/\d{1,2}/\d{2,4})", t)
    if mt:
        kt = norm_d(mt.group(1))
    mf = re.search(r"[Tt]ừ\s*(?:ng[àa]y\s*)?(\d{1,2}/\d{1,2}/\d{2,4})", t)
    if mf:
        bd = norm_d(mf.group(1))
    return bd, kt


def general_span(lines, skip):
    """Dòng "Thời hạn"/"Từ ngày" chung, KHÔNG thuộc mục BK4.x."""
    n = len(lines)
    for i in range(n):
        if i in skip or not re.search(r"[Tt]h[ờo]i\s+h[aạ]n|[Tt]ừ\s+ng[àa]y", lines[i]):
            continue
        txt = lines[i]
        for k in range(i + 1, min(i + 3, n)):
            if k in skip or re.search(r"^\s*(\d+\.|[IVX]+\.)\s", lines[k]):
                break
            txt += " " + lines[k]
        sp = _span(txt)
        if sp:
            return sp
    return None


def bk_dates(lines):
    """Mục "Biện pháp KTNV đề nghị áp dụng": trả {"1": (bđ, kt), "2": …, "3": …}
    lấy ngày trên dòng BK4.x (và tối đa 2 dòng sau, tới khi gặp BK khác/mục mới)."""
    out, block = {}, set()
    n = len(lines)
    for i in range(n):
        m = re.search(BK_RE, lines[i])
        if not m:
            continue
        key = m.group(1)
        block.add(i)
        txt = lines[i][m.end():]
        for k in range(i + 1, min(i + 3, n)):
            if re.search(BK_RE, lines[k]) or re.search(r"^\s*(\d+\.|[IVX]+\.)\s", lines[k]):
                break
            block.add(k)
            txt += " " + lines[k]
        sp = _span(txt)
        if sp and key not in out:
            out[key] = sp
    return out, block


def parse(raw, tab="gs"):
    # Phần OCR phụ (đọc lại riêng để lấy số điện thoại)
    extra = ""
    if OCR_SDT_MARK in raw:
        raw, extra = raw.split(OCR_SDT_MARK, 1)
    # Chuẩn hoá: sửa các lỗi OCR hay gặp
    raw = re.sub(r"\r\n|\r", "\n", raw)
    raw = re.sub(r"(\d)\s*/\s*([A-Za-z0-9])", r"\1/\2", raw)
    raw = re.sub(r"\b(20[0-9])\s([0-9])\b", r"\1\2", raw)
    raw = re.sub(r"([bcdfghjklmnpqrstvwxyz])\s+([" + VIET + "])", r"\1\2", raw)

    lines = [l.strip() for l in raw.split("\n")]
    lines = [l for l in lines if l != ""]
    n_l = len(lines)

    r = {"kyhieu": "", "hoten": "", "doituong": "", "tinhchat": "",
         "noidung": "", "sdt": "", "ngaynhan": "", "ngayxong": "", "phoihop": "",
         "namsinh": ""}

    def find_line(pat):
        for idx in range(n_l):
            if re.search(pat, lines[idx]):
                return idx
        return -1

    def after_colon(line):
        p = line.rfind(":")
        return line[p + 1:].strip() if p >= 0 else ""

    # ══ 1. KÝ HIỆU = Số VB + ngày soạn thảo ══
    so_vb = ngay = ""
    for ln in lines:
        ln_fix = re.sub(r"^\s*S[5650ốô6o]\s*:", "Số:", ln, flags=re.I)
        m = re.search(r"[Ss][ốô65o0]\s*[:\.]?\s*"
                      r"(\d{1,4}\s*/\s*[A-Za-zĐđ0-9][A-Za-zĐđ0-9\-/.]{1,30})", ln_fix)
        if m:
            so_vb = re.sub(r"\s+", "", m.group(1).strip())
            break
    if not so_vb:
        for idx in range(min(n_l, 8)):
            m = re.search(r"\b(\d{1,4}\s*/\s*[A-Za-zĐđ]{2,}[A-Za-zĐđ0-9\-/.]{0,25})",
                          lines[idx])
            if m:
                so_vb = re.sub(r"\s+", "", m.group(1).strip())
                break

    for idx in range(min(n_l, 16)):
        ld = lines[idx]
        m = re.search(r"ng[àad]?[yY]\s+(\d{1,2})\s+th[áad]?ng\s+(\d{1,2})"
                      r"\s+n[ăad]?m\s+(20\d{2})", ld, re.I)
        if m:
            ngay = "%d/%d/%s" % (int(m.group(1)), int(m.group(2)), m.group(3)); break
        m = re.search(r"ng[àad]?[yY]\s+(\d{1,2})\s*/\s*(\d{1,2})\s*/\s*(20\d{2})",
                      ld, re.I)
        if m:
            ngay = "%d/%d/%s" % (int(m.group(1)), int(m.group(2)), m.group(3)); break
        m = re.search(r",\s*ng[àad]?[yY]?\s*(\d{1,2})\s+th[áad]?ng?\s*(\d{1,2})"
                      r"\s+n[ăad]?m?\s*(20\d{2})", ld, re.I)
        if m:
            ngay = "%d/%d/%s" % (int(m.group(1)), int(m.group(2)), m.group(3)); break
    if not ngay:
        hdr = " ".join(lines[:14])
        m = re.search(r"(\d{1,2})\s+th[áad]?ng?\s*(\d{1,2})\s+n[ăad]?m?\s*(20\d{2})",
                      hdr, re.I)
        if m:
            ngay = "%d/%d/%s" % (int(m.group(1)), int(m.group(2)), m.group(3))

    if so_vb and ngay:
        r["kyhieu"] = so_vb + ", ngày " + ngay
    elif so_vb:
        r["kyhieu"] = so_vb
    elif ngay:
        r["kyhieu"] = ngay

    # ══ 2. HỌ VÀ TÊN ══ (tránh nhầm "Họ và tên lãnh đạo / cán bộ")
    i = -1
    for k in range(n_l):
        if re.search(r"[Hh]ọ\s+(?:và\s+)?[Tt]ên\s*:", lines[k]) \
           and not re.search(r"lãnh\s*đạo|cán\s*bộ", lines[k]):
            i = k
            break
    if i >= 0:
        m = re.search(r"[Hh]ọ\s+(?:và\s+)?[Tt]ên\s*:\s*(.+)$", lines[i])
        if m:
            val = re.split(r"\s+[Tt]ên\s+g[oọ]i|\s+[Nn]ăm\s+sinh"
                           r"|\s+[Tt]ôn\s+giáo|\.", m.group(1))[0]
            val = val.strip(" \t.,;:-")
            if len(val) < 2 and i + 1 < n_l:
                val = lines[i + 1].strip(" \t.,;:-")
            r["hoten"] = val

    # ══ 3. LOẠI ĐỐI TƯỢNG ══
    i = find_line(r"[Ll]oại\s+đối\s+tượng")
    if i >= 0:
        val = after_colon(lines[i])
        if len(val) < 2:
            m = re.search(r"\)\s*:?\s*(.+)$", lines[i])
            if m:
                val = m.group(1).strip(" \t.,;:")
        if len(val) < 2 and i + 1 < n_l:
            val = lines[i + 1].strip(" \t.,;:-")
        val = clean_dots(val)
        if len(val) >= 2:
            r["doituong"] = match_doituong(val) or _title(val)

    # ══ 4. TÍNH CHẤT ══
    i = find_line(r"[Tt]ính\s+ch[aấ]t")
    if i >= 0:
        val = after_colon(lines[i])
        if len(val) < 2 and i + 1 < n_l:
            val = lines[i + 1].strip(" \t.,;:-")
        val = clean_dots(val)
        if len(val) >= 2:
            r["tinhchat"] = match_tinhchat(val) or _title(val)

    # ══ 5. NỘI DUNG VỤ VIỆC ══ (đọc hết câu, dừng ở "Những quan hệ cần chú ý")
    i = find_line(r"[Tt]óm\s+t[ắaă]t\s+ho[aạ]t\s+đ[oộ]ng"
                  r"|[Vv]ai\s+tr[òo]\s+ho[aạ]t\s+đ[oộ]ng")
    if i < 0:
        i = find_line(r"[Tt]óm\s+t[ắaă]t")
    if i >= 0:
        val = after_colon(lines[i])
        for k in range(i + 1, n_l):
            nx = lines[k]
            if re.search(r"[Nn]h[ữu]ng\s+quan\s+h[êệe]", nx):
                break
            if re.search(r"^\s*(II|III|IV|V)\.\s", nx):
                break
            if re.search(r"^[-–]\s*(Đi[êệe]n\s+tho[aạ]i|S[ốo]\s+l[ưuợ]ng"
                         r"|N[ơo]i\s+|Qu[êe]\s+qu|Đ[aặ]c\s+đi)", nx):
                break
            if re.search(r"^\s*\d+\.\s+(Y[êe]u\s+c[âầ]u|N[ôộ]i\s+dung"
                         r"|Th[ờo]i\s+h[aạ]n)", nx):
                break
            val += " " + nx
        val = re.split(r"[-–]?\s*[Nn]h[ữu]ng\s+quan\s+h[êệe]", val)[0]
        val = clean_dots(val)
        if len(val) >= 2:
            r["noidung"] = val

    # ══ 6. SĐT / IMEI / IMSI ══ (bỏ dòng "liên hệ" và số của LĐ/CB phối hợp)
    skip = set()
    for k in range(n_l):
        if re.search(r"[Hh]ọ\s+(?:và\s+)?[Tt]ên\s+(lãnh\s*đạo|cán\s*bộ)", lines[k]):
            skip.update(range(k, min(k + 3, n_l)))
    # ưu tiên dòng "Điện thoại di động"
    i = find_line(r"[Đđ]i[ệe]n\s+tho[aạ]i\s+di\s+đ[oộ]ng")
    sdt, ok = ("", False)
    if i >= 0 and i not in skip:
        sdt, ok = extract_phones(lines[i:i + 2], ())
    if not ok:
        sdt2, ok2 = extract_phones(lines, skip)
        if ok2 or not sdt:
            sdt, ok = sdt2, ok2
    if not ok and extra:
        el = [l.strip() for l in extra.split("\n") if l.strip()]
        sdt3, ok3 = extract_phones(el, ())
        if ok3 or not sdt:
            sdt, ok = sdt3, ok3
    r["sdt"] = sdt

    # ══ 6b. NĂM SINH ══
    for k in range(n_l):
        m = re.search(r"[Nn][ăaắ]m\s*sinh|[Ss]inh\s*(?:ngày|năm)|[Nn]gày[,\s]*(?:tháng[,\s]*)?(?:năm\s*)?sinh",
                      lines[k])
        if not m:
            continue
        tail = lines[k][m.end():]
        if not re.search(r"\d", tail) and k + 1 < n_l:
            tail = lines[k + 1]
        t2 = re.sub(r"[OoQD]", "0", tail)
        t2 = re.sub(r"[Il|]", "1", t2)
        md = re.search(r"(\d{1,2})\s*[/\-.]\s*(\d{1,2})\s*[/\-.]\s*((?:19|20)\d{2})", t2)
        if md:
            r["namsinh"] = "%d/%d/%s" % (int(md.group(1)), int(md.group(2)), md.group(3))
            break
        my = re.search(r"\b((?:19|20)\d{2})\b", t2)
        if my:
            r["namsinh"] = my.group(1)
            break

    # ══ 7. NGÀY BẮT ĐẦU + KẾT THÚC ══
    i = find_line(r"[Tt]ừ\s+ng[àa]y|[Tt]ừ\s+\d+\s*gi[ờo]|[Tt]h[ờo]i\s+h[aạ]n")
    if i >= 0:
        ln = lines[i]
        for k in range(i + 1, min(i + 4, n_l)):
            if re.search(r"^\s*\d+\.\s|^[IVX]+\.\s", lines[k]):
                break
            ln += " " + lines[k]
        ln = re.sub(r"\s*/\s*", "/", ln)
        for _ in range(2):
            ln = re.sub(r"(\d)\s+(\d)", r"\1\2", ln)

        d_r = r"(\d{1,2}/\d{1,2}/\d{2,4})"
        dates = re.findall(d_r, ln)
        if len(dates) < 2:
            for o in re.findall(r"\b(\d{1,2})[^\d\s]{1,2}(\d{1,2})[^\d\s]{1,2}(20\d{2})\b",
                                ln):
                dates.append("%s/%s/%s" % o)

        if len(dates) >= 1:
            r["ngaynhan"] = norm_d(dates[0])
        if len(dates) >= 2:
            r["ngayxong"] = norm_d(dates[-1])

        m2 = re.search(r"[đĐ]ến\s+(?:ng[àa]y\s*|\d+\s*gi[ờo][^,\n]*,?\s*ng[àa]y\s*)?"
                       + d_r, ln)
        if m2:
            r["ngayxong"] = norm_d(m2.group(1))
        m1 = re.search(r"[Tt]ừ\s+(?:ng[àa]y\s*|\d+\s*gi[ờo][^,\n]*,?\s*ng[àa]y\s*)"
                       + d_r, ln)
        if m1:
            r["ngaynhan"] = norm_d(m1.group(1))

        if not r["ngayxong"] and len(dates) >= 2:
            r["ngayxong"] = norm_d(dates[-1])

    # ══ 7b. BIỆN PHÁP KTNV ĐỀ NGHỊ ÁP DỤNG: BK4.1 / BK4.2 / BK4.3 ══
    #   Giám sát → ngày của BK4.1 ; Xác minh → ngày của BK4.2, BK4.3
    bk, bk_block = bk_dates(lines)
    mine = ("2", "3") if tab == "xm" else ("1",)
    if bk_block and not any(bk.get(k) for k in mine):
        # Phiếu có mục BK nhưng không có BK của tab này → không lấy ngày BK tab kia,
        # chỉ dùng dòng "Thời hạn" chung (nếu có)
        g = general_span(lines, bk_block)
        r["ngaynhan"], r["ngayxong"] = (g if g else ("", ""))
    if tab == "xm":
        spans = [bk[k] for k in ("2", "3") if bk.get(k)]
        if spans:
            def _ts(x):
                try:
                    dd, mm, yy = [int(v) for v in x.split("/")]
                    return yy * 10000 + mm * 100 + dd
                except Exception:
                    return 0
            starts = [a for a, b in spans if a]
            ends = [b for a, b in spans if b]
            bd = min(starts, key=_ts) if starts else ""
            kt = max(ends, key=_ts) if ends else ""
            if bd:
                r["ngaynhan"] = bd
            if bd and kt:
                r["ngayxong"] = bd + " - " + kt      # ô "Ngày BĐ - KT"
            elif kt:
                r["ngayxong"] = kt
    else:
        if bk.get("1"):
            bd, kt = bk["1"]
            if bd:
                r["ngaynhan"] = bd
            if kt:
                r["ngayxong"] = kt

    # ══ 8. LÃNH ĐẠO / CÁN BỘ PHỐI HỢP ══
    def person(label_re, prefix):
        idx = find_line(label_re)
        if idx < 0:
            return ""
        ten = after_colon(lines[idx])
        ten = re.split(r"\s+[Cc]hức\s*vụ|\s+[Đđ]ơn\s*vị", ten)[0].strip(" \t.,;:-")
        sdt = ""
        for k in range(idx, min(idx + 3, n_l)):
            ms = re.search(r"[Đđ]iện\s+tho[aạ]i[^:]*:\s*(\d[\d\s]{8,13})", lines[k])
            if ms:
                sdt = re.sub(r"\D", "", ms.group(1))
                break
        return (prefix + " " + ten + ("-" + sdt if sdt else "")) if ten else ""

    part_ld = person(r"[Hh]ọ\s+(?:và\s+)?[Tt]ên\s+lãnh\s*đạo", "LĐ")
    part_cb = person(r"[Hh]ọ\s+(?:và\s+)?[Tt]ên\s+cán\s*bộ", "CB")
    if part_ld and part_cb:
        r["phoihop"] = part_ld + "/(" + part_cb + ")"
    elif part_ld:
        r["phoihop"] = part_ld
    elif part_cb:
        r["phoihop"] = part_cb

    return r
