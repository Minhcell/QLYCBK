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
import sys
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
    uid = "%d_%d" % (int(time.time()), random.randint(100000000, 999999999))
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

    # Nhiều phiếu yêu cầu scan chung 1 file PDF → tách từng yêu cầu
    multi = None
    if ext == "pdf" and len(raw.strip()) >= 20:
        try:
            multi = _split_requests(raw, tmp_in, uid, tab, log)
        except Exception as e:
            log.append("split LỖI %s" % str(e)[:100])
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

    if isinstance(multi, dict) and multi.get("single"):
        d = parse(multi["single"], tab)
        d["cv_kem"] = True              # có công văn kèm → lưu cả file (công văn + yêu cầu)
        return _send(d, raw, log)
    if multi:
        return jsonify({"ok": True, "multi": multi, "debug": log, "raw_text": raw[:3000]})
    return _send(parse(raw, tab), raw, log)


# ══════════════════════════════════════════════════════════
#  TÁCH NHIỀU YÊU CẦU TRONG 1 FILE PDF
#  Trang bắt đầu 1 phiếu mới: đầu trang có quốc hiệu "CỘNG HÒA XÃ HỘI…/Độc lập…"
#  hoặc "CÔNG AN TỈNH/PHƯỜNG…" kèm "Số: …/…".
# ══════════════════════════════════════════════════════════
def _is_doc_start(page_text):
    top = [l for l in page_text.split("\n") if l.strip()][:16]
    t = _strip_vn(" ".join(top)).lower()
    if re.search(r"cong\s*h[o0]a\s*x[a]\s*h[o0]i|d[o0]c\s*l[a]p\s*[-–—.]?\s*t[u]\s*d[o0]"
                 r"|h[a]nh\s*ph[u]c", t):
        return True
    return bool(re.search(r"c[o0]ng\s*an\s*(?:tinh|thanh\s*pho|phuong|xa)", t) and
                re.search(r"\bs[o0]\s*[:.]?\s*\d{1,5}\s*/\s*[a-z]", t))


def _split_pages(raw):
    if "--- TRANG " in raw:
        parts = re.split(r"\n*--- TRANG (\d+) ---\n", raw)
        pages = []
        for k in range(1, len(parts) - 1, 2):
            pages.append((int(parts[k]), parts[k + 1]))
        return pages
    if "\f" in raw:
        return [(i + 1, t) for i, t in enumerate(raw.split("\f")) if t.strip()]
    return []


def _cleanup_parts():
    try:
        now = time.time()
        for fn in os.listdir(TMP):
            if fn.startswith("part_") and now - os.path.getmtime(os.path.join(TMP, fn)) > 86400:
                _rm(os.path.join(TMP, fn))
    except Exception:
        pass


# ── Phân biệt PHIẾU YÊU CẦU và CÔNG VĂN theo mục ký ở trang cuối ──
#  Yêu cầu : ký "LÃNH ĐẠO PA06", "LÃNH ĐẠO CÔNG AN THÀNH PHỐ/TỈNH", "LÃNH ĐẠO CỤC A06"...
#  Công văn: chỉ chữ ký đơn vị yêu cầu "TRƯỞNG PHÒNG", "KT. TRƯỞNG PHÒNG", "PHÓ TRƯỞNG PHÒNG"...
_YC_SIG = re.compile(
    r"L[A4]NH\s*D[A4][O0]|P\s*A\s*[O0]\s*6\b|(?<![A-Z])A\s*[O0]\s*6\b|CUC\s*A|"
    r"PHE\s*DUYET|C[O0]NG\s*AN\s*(?:THANH\s*PH[O0]|TINH|TP)\b")
_CV_SIG = re.compile(
    r"(?<![A-Z])(?:K\s*\.?\s*T\s*[.:]?\s*)?(?:PH[O0]\s*)?(?:TRU[O0]NG\s*PH[O0]NG|GIAM\s*D[O0]C|"
    r"TRU[O0]NG\s*C[O0]NG\s*AN|CHI\s*HUY\s*TRU[O0]NG|DOI\s*TRU[O0]NG|THU\s*TRU[O0]NG)")


def _upper_lines(txt, tail_frac=0.35):
    lines = [l for l in txt.split("\n") if l.strip()]
    out = []
    for ln in lines[int(len(lines) * tail_frac):]:
        letters = [c for c in ln if c.isalpha()]
        if len(letters) >= 4 and sum(c.isupper() for c in letters) >= 0.6 * len(letters):
            out.append(_strip_vn(ln).upper())
    return out


def _page_sig(txt):
    """'yc' nếu trang có mục ký LÃNH ĐẠO PA06/CÔNG AN TP/CỤC A06; 'cv' nếu chỉ có
    chữ ký trưởng/phó phòng (đơn vị yêu cầu); None nếu không có mục ký."""
    ups = _upper_lines(txt)
    if any(_YC_SIG.search(u) for u in ups):
        return "yc"
    # dòng chức danh viết thường/hoa lẫn: ngắn, không có dấu ":" ("Lãnh đạo PA06", "Lãnh đạo Cục A06")
    lines = [l for l in txt.split("\n") if l.strip()]
    for ln in lines[int(len(lines) * 0.35):]:
        if ":" in ln:
            continue
        u = _strip_vn(ln).upper()
        hits = re.findall(r"L[A4]NH\s*D[A4][O0]\s*(?:P\s*A\s*[O0]\s*6|A\s*[O0]\s*6|CUC|C[O0]NG\s*AN)", u)
        # 1 dòng chức danh ngắn, hoặc nhiều ô ký nằm chung 1 dòng ("Lãnh đạo PA06  Lãnh đạo Cục A06")
        if hits and (len(ln.split()) <= 9 or len(hits) >= 2):
            return "yc"
    if any(_CV_SIG.search(u) for u in ups):
        return "cv"
    return None


_REQ_LABELS = [r"h[o0]\s*(?:va\s*)?ten", r"nam\s*sinh", r"(?:so\s*)?dien\s*thoai|\bsdt\b",
               r"loai\s*doi\s*tuong", r"tinh\s*chat", r"tom\s*tat", r"bien\s*phap",
               r"\bbk\s*4\s*[.,]\s*[123]", r"que\s*quan|noi\s*o|thuong\s*tru"]
_CV_LABELS = [r"\bv\s*/\s*v\b", r"kinh\s*gui", r"noi\s*nhan", r"nhu\s*tren", r"luu\s*[:.]?\s*vt",
              r"de\s*xuat"]


def _feat(g):
    t = _strip_vn("\n".join(x[1] for x in g)).lower()
    return (sum(1 for r_ in _REQ_LABELS if re.search(r_, t)),
            sum(1 for r_ in _CV_LABELS if re.search(r_, t)))


def _group_kinds(groups, gsigs):
    """'yc' = phiếu yêu cầu, 'cv' = công văn đề xuất.
    1) Có văn bản mang mục ký LÃNH ĐẠO PA06/CA TP/CỤC A06 → chỉ những văn bản đó là yêu cầu,
       còn lại là công văn.
    2) Không đọc được mục ký → dựa vào thể thức: công văn có V/v, Kính gửi, Nơi nhận…,
       phiếu yêu cầu có nhiều mục thông tin (họ tên, năm sinh, loại đối tượng, biện pháp…)."""
    if any("yc" in sg for sg in gsigs):
        return ["yc" if "yc" in sg else "cv" for sg in gsigs]
    feats = [_feat(g) for g in groups]
    kinds = []
    for (fr, fc), sg in zip(feats, gsigs):
        if fc >= 2 and fr <= 4:
            kinds.append("cv")
        elif fc >= 1 and fr <= 2:
            kinds.append("cv")
        elif "cv" in sg and fr <= 3:
            kinds.append("cv")
        else:
            kinds.append("yc")
    # tất cả đều bị coi là yêu cầu nhưng có văn bản mang thể thức công văn rõ hơn hẳn
    if len(kinds) >= 2 and any(f[1] <= 1 for f in feats):
        # có văn bản không mang thể thức công văn (phiếu yêu cầu) → văn bản nào có
        # từ 2 dấu hiệu công văn trở lên (V/v, Kính gửi, Nơi nhận, Như trên, Lưu VT…) là công văn
        for i, (fr, fc) in enumerate(feats):
            if fc >= 2:
                kinds[i] = "cv"
    if kinds and all(k == "cv" for k in kinds):
        # không còn yêu cầu nào → coi văn bản nhiều mục thông tin nhất là yêu cầu
        i = max(range(len(feats)), key=lambda k: feats[k][0])
        kinds[i] = "yc"
    return kinds


def _split_requests(raw, tmp_in, uid, tab, log):
    pages = _split_pages(raw)
    if len(pages) < 2:
        return None
    # Văn bản mới bắt đầu khi: trang có quốc hiệu/số VB ở đầu, HOẶC trang trước đã có mục ký
    # (trang cuối của văn bản trước).
    groups, gsigs = [], []
    prev_end = False
    for no, txt in pages:
        sg = _page_sig(txt)
        if not groups or prev_end or _is_doc_start(txt):
            groups.append([])
            gsigs.append([])
        groups[-1].append((no, txt))
        if sg:
            gsigs[-1].append(sg)
        prev_end = bool(sg)
    kinds = [(k, 0) for k in _group_kinds(groups, gsigs)]
    log.append("split: %d trang → %d văn bản %s" % (
        len(pages), len(groups),
        ", ".join("%s(trang %d-%d)" % (k, g[0][0], g[-1][0]) for (k, _), g in zip(kinds, groups))))
    # Gắn công văn cho các yêu cầu: công văn đứng trước → đi kèm các yêu cầu sau nó
    # (tới công văn kế tiếp); công văn ở cuối mà không có yêu cầu nào sau → kèm các yêu cầu trước.
    reqs = []                     # (group yêu cầu, [trang công văn kèm])
    cur_cv = []
    pending = []                  # yêu cầu chưa có công văn (đứng trước công văn đầu tiên)
    for (kind, _), g in zip(kinds, groups):
        pg = [no for no, _ in g]
        if kind == "cv":
            if pending and not cur_cv:
                pass
            cur_cv = pg
            continue
        reqs.append([g, list(cur_cv)])
        if not cur_cv:
            pending.append(len(reqs) - 1)
    # công văn chỉ đứng SAU các yêu cầu (không có công văn trước) → kèm cho các yêu cầu đó
    if pending:
        first_cv = None
        for (kind, _), g in zip(kinds, groups):
            if kind == "cv":
                first_cv = [no for no, _ in g]
                break
        if first_cv:
            for i in pending:
                reqs[i][1] = first_cv
    n_cv = sum(1 for k, _ in kinds if k == "cv")
    if len(reqs) < 2:
        if len(reqs) == 1 and n_cv:
            # 1 công văn + 1 yêu cầu → đọc thông tin từ phiếu yêu cầu, lưu cả file
            g = reqs[0][0]
            return {"single": "".join("\n\n--- TRANG %d ---\n%s" % (no, t) for no, t in g)}
        return None               # 1 yêu cầu → đọc như 1 file, lưu cả file
    _cleanup_parts()
    gs = find_gs()
    out = []
    for k, (g, cv) in enumerate(reqs, 1):
        a, b = g[0][0], g[-1][0]
        text = "".join("\n\n--- TRANG %d ---\n%s" % (no, t) for no, t in g)
        d = parse(text, tab)
        part = ""
        if gs:
            name = "part_%s_%d.pdf" % (uid, k)
            dst = os.path.join(TMP, name)
            plist = sorted(set(cv + [no for no, _ in g]))   # giữ thứ tự trang như file gốc
            _run([gs, "-dNOPAUSE", "-dBATCH", "-dQUIET", "-sDEVICE=pdfwrite",
                  "-sPageList=" + ",".join(str(x) for x in plist),
                  "-sOutputFile=" + dst, tmp_in])
            if not (os.path.isfile(dst) and os.path.getsize(dst) > 500) and not cv:
                _run([gs, "-dNOPAUSE", "-dBATCH", "-dQUIET", "-sDEVICE=pdfwrite",
                      "-dFirstPage=%d" % a, "-dLastPage=%d" % b,
                      "-sOutputFile=" + dst, tmp_in])
            if os.path.isfile(dst) and os.path.getsize(dst) > 500:
                part = name
        d["pages"] = ("%d" % a) if a == b else ("%d-%d" % (a, b))
        if cv:
            d["cv_pages"] = ("%d" % cv[0]) if len(cv) == 1 else ("%d-%d" % (cv[0], cv[-1]))
        d["part"] = part
        out.append(d)
    if n_cv:
        log.append("split: %d công văn kèm vào %d yêu cầu" % (n_cv, len(out)))
    return out


def send_part(paths, name):
    """Tải file PDF đã tách (để lưu kèm từng yêu cầu)."""
    from flask import send_file, abort
    if not re.match(r"^part_\d+_\d+_\d+\.pdf$", name or ""):
        abort(404)
    p = os.path.join(_ascii_tmp(os.path.join(paths["uploads"], "tmp")), name)
    if not os.path.isfile(p):
        abort(404)
    return send_file(p, mimetype="application/pdf", download_name=name)


def _send(d, raw, log):
    d.update({"ok": True, "raw_text": raw[:3000], "debug": log})
    return jsonify(d)


def _rm(p):
    try:
        os.unlink(p)
    except OSError:
        pass


RUN_ERR = []


def _run(cmd, timeout=180, env=None):
    kw = {}
    if env:
        e = dict(os.environ); e.update(env); kw["env"] = e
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
    #    PDF scan (chỉ có ảnh, không có font) → bỏ qua ngay: quét regex trên ảnh
    #    nhiều MB rất chậm (trước đây mất 5–20 giây mỗi file).
    if b"/Font" not in data:
        return ""
    text = ""
    streams = []
    pos = 0
    while len(streams) < 400:
        a = data.find(b"stream", pos)
        if a < 0:
            break
        if data[a - 3:a] == b"end":
            pos = a + 6
            continue
        b_ = data.find(b"endstream", a + 6)
        if b_ < 0:
            break
        head = data[max(0, a - 400):a]
        pos = b_ + 9
        if b"/Image" in head[head.rfind(b"<<"):] or b_ - a > 3000000:
            continue                       # luồng ảnh → không có chữ
        st = data[a + 6:b_].lstrip(b"\r\n").rstrip(b"\r\n")
        streams.append(st)
    for st in streams:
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
def _mix_dir(tess_data, log):
    """uploads/tmp/tessmix = vie (best, kèm app) + eng + configs (bản đã cài)."""
    import shutil
    bd = _best_dir()
    if not bd or not tess_data or not TMP:
        return ""
    dst = os.path.join(TMP, "tessmix")
    try:
        os.makedirs(os.path.join(dst, "configs"), exist_ok=True)
        src_v = os.path.join(bd, "vie.traineddata")
        dv = os.path.join(dst, "vie.traineddata")
        if not os.path.isfile(dv) or os.path.getsize(dv) != os.path.getsize(src_v):
            shutil.copyfile(src_v, dv)
        for f in ("eng.traineddata", "osd.traineddata"):
            sf, df = os.path.join(tess_data, f), os.path.join(dst, f)
            if os.path.isfile(os.path.join(bd, f)):
                sf = os.path.join(bd, f)          # eng best kèm app (đọc số chính xác hơn)
            if os.path.isfile(sf) and (not os.path.isfile(df) or
                                       os.path.getsize(df) != os.path.getsize(sf)):
                shutil.copyfile(sf, df)
        cf = os.path.join(dst, "configs", "tsv")
        if not os.path.isfile(cf):
            with open(cf, "w") as fh:
                fh.write("tessedit_create_tsv 1\n")
        if not os.path.isfile(os.path.join(dst, "eng.traineddata")):
            return ""
        log.append("vie=best (kèm app)")
        return os.path.abspath(dst)
    except Exception as e:
        log.append("tessmix LỖI %s" % str(e)[:80])
        return ""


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

    if not tess_data:
        m = re.search(r'languages in "([^"]+)"', out)
        if m and os.path.isfile(os.path.join(m.group(1), "eng.traineddata")):
            tess_data = os.path.abspath(m.group(1))
    has_vie = "vie" in langs or bool(tess_data)
    lang = "vie" if has_vie else "eng"
    td_arg = ["--tessdata-dir", tess_data] if tess_data else []
    # Mô hình tiếng Việt chính xác cao (tessdata_best) đóng gói kèm app → đọc đúng hơn,
    # nhất là chữ in nghiêng. Ghép với eng + configs của bản Tesseract đã cài.
    mix = _mix_dir(tess_data, log)
    if mix:
        td_arg = ["--tessdata-dir", mix]
        lang = "vie"
        has_vie = True
    log.append("DÙNG lang=%s tdArg=%s" % (lang, td_arg[1] if td_arg else "không"))

    if ext == "pdf":
        gs = find_gs()
        if gs:
            raw, log = _ocr_pdf(gs, tess, tmp_in, uid, lang, td_arg, raw, log)
        else:
            log.append("Ghostscript KHÔNG có")

    # Ảnh jpg/png, hoặc PDF khi Ghostscript thất bại
    if len(raw.strip()) < 20:
        img = _prep_image(tmp_in, os.path.join(TMP, "scan_%s_img.png" % uid), log)
        raw = _ocr_page(tess, img, os.path.join(TMP, "scan_%s_i" % uid),
                        lang, td_arg, log, "img", None)
        if img != tmp_in:
            _rm(img)

    return raw, has_vie, log


# ══════════════════════════════════════════════════════════
#  OCR NHANH: các trang chạy song song, một lượt tesseract/trang (TSV)
# ══════════════════════════════════════════════════════════
def _workers():
    try:
        return max(1, min(4, (os.cpu_count() or 2)))
    except Exception:
        return 2


def _prep_image(src, dst, log):
    """Ảnh chụp/scan quá lớn → thu về cạnh dài ≤ 3300 px, xám. Nhanh hơn nhiều."""
    try:
        from PIL import Image
        im = Image.open(src)
        im.load()
        w, h = im.size
        scale = 3300.0 / max(w, h)
        if scale < 1 or im.mode not in ("L", "1"):
            im = im.convert("L")
            if scale < 1:
                im = im.resize((int(w * scale), int(h * scale)), Image.LANCZOS)
            im.save(dst)
            log.append("img %dx%d->%dx%d" % (w, h, im.size[0], im.size[1]))
            return dst
    except Exception as e:
        log.append("img_prep LỖI %s" % str(e)[:80])
    return src


def _ocr_pdf(gs, tess, tmp_in, uid, lang, td_arg, raw, log):
    pat = os.path.join(TMP, "scan_%s_p%%d.png" % uid)
    rc, _ = _run([gs, "-dNOPAUSE", "-dBATCH", "-dNOSAFER", "-dQUIET",
                  "-dNumRenderingThreads=%d" % _workers(),
                  "-sDEVICE=pnggray", "-r%d" % OCR_DPI, "-sOutputFile=" + pat, tmp_in])
    log.append("GS_render_all ret=%d" % rc)
    pngs = []
    pg = 1
    while os.path.exists(os.path.join(TMP, "scan_%s_p%d.png" % (uid, pg))):
        pngs.append(os.path.join(TMP, "scan_%s_p%d.png" % (uid, pg)))
        pg += 1
    log.append("pages=%d" % len(pngs))
    if not pngs:
        log.append("p1_no_png")
        return raw, log

    par = len(pngs) > 1
    env = {"OMP_THREAD_LIMIT": "1"} if par else None

    def one(i_png):
        i, png = i_png
        if os.path.getsize(png) < 2000:
            return i, ""
        return i, _ocr_page(tess, png, png[:-4], lang, td_arg, log, "p%d" % (i + 1), env)

    results = {}
    if par:
        from concurrent.futures import ThreadPoolExecutor
        with ThreadPoolExecutor(max_workers=_workers()) as ex:
            for i, t in ex.map(one, list(enumerate(pngs))):
                results[i] = t
    else:
        i, t = one((0, pngs[0]))
        results[i] = t
    for i in range(len(pngs)):
        t = results.get(i, "")
        if t.strip():
            raw += "\n\n--- TRANG %d ---\n%s" % (i + 1, t)
        else:
            log.append("p%d_NO_TXT" % (i + 1))
        _rm(pngs[i])
    return raw, log


def _read_tsv(path):
    """TSV của tesseract → danh sách dòng, mỗi dòng là list từ (text,l,t,w,h)."""
    rows = []
    try:
        with open(path, "r", encoding="utf-8", errors="replace") as fh:
            data = fh.read().splitlines()
    except Exception:
        return rows
    cur_key, cur = None, []
    for ln in data[1:]:
        c = ln.split("\t")
        if len(c) < 12 or c[0] != "5":
            continue
        txt = c[11].strip()
        if not txt:
            continue
        key = (int(c[2]), int(c[3]), int(c[4]))
        if key != cur_key:
            if cur:
                rows.append(cur)
            cur_key, cur = key, []
        try:
            conf = float(c[10])
        except Exception:
            conf = 0.0
        cur.append([txt, int(c[6]), int(c[7]), int(c[8]), int(c[9]), conf])
    if cur:
        rows.append(cur)
    return rows


def _line_text(words):
    out = ""
    prev = None
    for w in words:
        if prev is not None:
            gap = w[1] - (prev[1] + prev[3])
            out += "   " if gap > 2.2 * max(prev[4], w[4]) else " "
        out += w[0]
        prev = w
    return out


# ── Đọc lại các DÒNG THÔNG TIN (họ tên, loại ĐT, tính chất, đơn vị, ngày tháng...)
#    bằng mô hình tiếng Việt chính xác cao (tessdata_best, đóng gói kèm app),
#    cả bản thẳng lẫn bản nắn nghiêng → lấy bản tự tin nhất. Chữ in nghiêng đọc đúng hơn.
FIELD_RE = re.compile(
    r"[Hh][ọo]\s*(?:và\s*)?[Tt][êe]n|t[êe]n\s*g[oọ]i|n[ăa]m\s*s[iíỉ]nh|s[iíỉ]nh\s*ng[àa]y"
    r"|[Ll]o[ạa]i\s*đ|[Tt][íi]nh\s*ch[ấa]t|[ĐđD][ơo]n\s*v[ịi]|[Qq]u[êe]\s*qu[áa]n"
    r"|ng[àa]y\s*\d|\d\s*th[áa]ng|th[áa]ng\s*\d|n[ăa]m\s*\d{4}|\d{4}\s*$"
    r"|[Ll][ãa]nh\s*đ[ạa]o|[Cc][áa]n\s*b[ộo]|[Cc]h[ứu]c\s*v[ụu]|[Ss][ốo]\s*:|[Đđ]i[ệe]n\s*tho")
_BEST_DIR = None


def _best_dir():
    """Thư mục tessdata_best đóng gói kèm app (vie.traineddata ~12MB)."""
    global _BEST_DIR
    if _BEST_DIR is not None:
        return _BEST_DIR
    cands = []
    if getattr(sys, "_MEIPASS", None):
        cands.append(os.path.join(sys._MEIPASS, "tessbest"))
    here = os.path.dirname(os.path.abspath(__file__))
    cands += [os.path.join(here, "tessbest"), os.path.join(here, "..", "tessbest"),
              os.path.join(os.path.dirname(sys.executable), "tessbest")]
    _BEST_DIR = ""
    for c in cands:
        if os.path.isfile(os.path.join(c, "vie.traineddata")):
            _BEST_DIR = os.path.abspath(c)
            break
    return _BEST_DIR


def _sheet_ocr(im, lines, idxs, K, tess, base, lang, td_arg, env):
    """Cắt các dòng idxs, (nắn nghiêng K), ghép 1 ảnh, đọc 1 lượt → {i: words (toạ độ gốc)}."""
    from PIL import Image, ImageOps
    gap = 50
    parts = []
    for i in idxs:
        ws = lines[i]
        l = max(0, min(w[1] for w in ws) - 14)
        t = max(0, min(w[2] for w in ws) - 12)
        r_ = min(im.size[0], max(w[1] + w[3] for w in ws) + 14)
        b_ = min(im.size[1], max(w[2] + w[4] for w in ws) + 12)
        crop = im.crop((l, t, r_, b_))
        ch = crop.size[1]
        ext = int(K * ch) + 6
        c2 = ImageOps.expand(crop, border=(ext, 0, ext, 0), fill=255)
        if K:
            c2 = c2.transform(c2.size, Image.AFFINE, (1, K, -K * ch / 2.0, 0, 1, 0),
                              resample=Image.BICUBIC, fillcolor=255)
        parts.append((c2, i, l, t, ext, ch))
    if not parts:
        return {}
    Wd = max(p_[0].size[0] for p_ in parts) + 2 * gap
    Hd = sum(p_[0].size[1] for p_ in parts) + gap * (len(parts) + 1)
    sheet = Image.new("L", (Wd, Hd), 255)
    y = gap
    pos = []
    for c2, i, l, t, ext, ch in parts:
        sheet.paste(c2, (gap, y))
        pos.append((y, y + c2.size[1], i, l, t, ext, ch))
        y += c2.size[1] + gap
    sh = "%s_f%d.png" % (base, int(K * 100))
    sheet.save(sh)
    _run([tess, sh, sh[:-4], "-l", lang] + td_arg + ["--psm", "6", "--oem", "1", "tsv"],
         env=env)
    got_rows = _read_tsv(sh[:-4] + ".tsv")
    _rm(sh[:-4] + ".tsv")
    _rm(sh)
    got = {}
    for ws in got_rows:
        yc = sum(w[2] + w[4] / 2.0 for w in ws) / len(ws)
        for (y0, y1, i, l, t, ext, ch) in pos:
            if y0 <= yc <= y1:
                for w in ws:
                    yl = (w[2] + w[4] / 2.0) - y0
                    w[1] = int((w[1] - gap) + K * yl - K * ch / 2.0 - ext + l)
                    w[2] = int(w[2] - y0 + t)
                got.setdefault(i, []).extend(ws)
                break
    for i in got:
        got[i].sort(key=lambda w: w[1])
    return got


def _reread_fields(tess, png, base, lines, env, log, tag, td_arg=None):
    bd = _best_dir()
    if not bd:
        return 0
    idxs = []
    for i, ws in enumerate(lines):
        t = " ".join(w[0] for w in ws)
        prev = " ".join(w[0] for w in lines[i - 1]) if i else ""
        if FIELD_RE.search(t) or (prev.rstrip().endswith(":") and FIELD_RE.search(prev)):
            idxs.append(i)
    idxs = idxs[:40]
    if not idxs:
        return 0
    try:
        from PIL import Image
        im = Image.open(png).convert("L")
    except Exception:
        return 0
    from concurrent.futures import ThreadPoolExecutor
    td2 = td_arg or ["--tessdata-dir", bd]
    with ThreadPoolExecutor(2) as ex:
        f1 = ex.submit(_sheet_ocr, im, lines, idxs, ITALIC_K, tess, base + "_b1", "vie", td2, env)
        f2 = ex.submit(_sheet_ocr, im, lines, idxs, 0.1, tess, base + "_b2", "vie", td2, env)
        cands = [f1.result(), f2.result()]
    used = 0
    for i in idxs:
        ws = lines[i]
        n0 = len(" ".join(w[0] for w in ws))
        best, bc = None, _line_conf(ws)
        for c in cands:
            w2 = c.get(i)
            if not w2:
                continue
            n2 = len(" ".join(w[0] for w in w2))
            if n2 < 0.75 * n0 or n2 > 1.4 * n0 + 6:
                continue
            cf = _line_conf(w2)
            if cf > bc + 2:
                best, bc = w2, cf
        if best:
            lines[i] = best
            used += 1
    log.append("%s best_fields=%d/%d" % (tag, used, len(idxs)))
    return used


def _ocr_page(tess, png, base, lang, td_arg, log, tag, env):
    """Một lượt tesseract (psm 6) xuất TSV → chữ + vị trí; sửa riêng số điện thoại."""
    lines = _ocr_with_italic(tess, png, base, lang, td_arg, env, log, tag)
    text = "\n".join(_line_text(l) for l in lines)
    vc = len(VIET_RE.findall(text))
    if vc < 10:
        # ít chữ Việt → thử psm 4 (nhiều cột)
        _run([tess, png, base, "-l", lang] + td_arg + ["--psm", "4", "--oem", "1", "tsv"],
             env=env)
        l2 = _read_tsv(base + ".tsv")
        _rm(base + ".tsv")
        t2 = "\n".join(_line_text(l) for l in l2)
        if len(VIET_RE.findall(t2)) > vc:
            lines, text, vc = l2, t2, len(VIET_RE.findall(t2))
    try:
        if _fix_handwritten(tess, png, base, lines, td_arg, env, log, tag):
            text = "\n".join(_line_text(l) for l in lines)
    except Exception as e:
        log.append("%s ghi_tay LỖI %s" % (tag, str(e)[:80]))
    try:
        fixed = _fix_phone_lines(tess, png, base, lines, td_arg, env, log, tag)
        if fixed:
            text = "\n".join(_line_text(l) for l in lines)
    except Exception as e:
        log.append("%s sdt_fix LỖI %s" % (tag, str(e)[:80]))
    log.append("%s chars=%d viet=%d" % (tag, len(text.strip()), vc))
    return text


# ══════════════════════════════════════════════════════════
#  SỐ VĂN BẢN / NGÀY THÁNG GHI TAY ở đầu phiếu ("Số: 245 /PC02", "ngày 23 tháng 12 năm 2026")
#  Cắt đúng chỗ trống giữa "Số:" và "/PC02", giữa "ngày"–"tháng"–"năm", đọc riêng phần số
#  bằng nhiều cách xử lý ảnh rồi bỏ phiếu chọn kết quả xuất hiện nhiều nhất.
# ══════════════════════════════════════════════════════════
def _xcut(w, k):
    """Toạ độ x sau k ký tự đầu của word w (ước lượng theo tỉ lệ)."""
    n = max(1, len(w[0]))
    return w[1] + int(w[3] * min(k, n) / n)


def _gap_cut(im, x_lo, x_hi, top, bot):
    """Cột trắng (khe hở) xa nhất bên phải trong [x_lo, x_hi] trên dải dòng → điểm tách."""
    if im is None or x_hi - x_lo < 4:
        return None
    px = im.load()
    best = None
    run = 0
    for x in range(int(x_lo), int(x_hi)):
        blank = True
        for y in range(max(0, int(top)), min(im.size[1], int(bot))):
            if px[x, y] < 150:
                blank = False
                break
        run = run + 1 if blank else 0
        if run >= 2:
            best = x - run // 2
    return best


def _hw_targets(lines, im=None):
    """Tìm các vùng cần đọc lại: [(li, kind, x0, x1, top, bot, lo_idx, hi_idx)]."""
    out = []
    for li, ws in enumerate(lines[:18]):
        if not ws:
            continue
        hs = sorted(w[4] for w in ws)
        lh = hs[len(hs) // 2]
        top = min(w[2] for w in ws)
        bot = max(w[2] + w[4] for w in ws)
        T = [_strip_vn(w[0]).lower() for w in ws]
        ltxt = " ".join(T)
        # dòng số điện thoại / IMEI / CCCD / ngày sinh / ngày BK → không phải số & ngày văn bản
        if re.search(r"dien\s*thoai|thue\s*bao|\bsdt\b|imei|imsi|cccd|cmnd|can\s*cuoc|"
                     r"sinh|tu\s*ngay|den\s*ngay|\bbk\s*4|bien\s*phap", ltxt):
            continue
        # --- Số: ... /PC02
        si = next((k for k, t in enumerate(T) if re.match(r"^s[o0]\s*[:.]?", t) and
                   (len(t) <= 3 or re.match(r"^s[o0][:.]", t))), -1)
        if si >= 0 and si < 4:
            sl = next((k for k in range(si, len(ws))
                       if re.search(r"/\s*[A-Za-zĐđ]?[A-ZĐ][A-ZĐ0-9\-]", ws[k][0])), -1)
            if sl >= 0:
                t0 = T[si]
                x0 = _xcut(ws[si], 3) if si == sl or re.match(r"^s[o0][:.]\S", t0) else ws[si][1] + ws[si][3]
                x1 = _xcut(ws[sl], T[sl].index("/"))
                mid = ws[si + 1:sl] if sl > si else []
                digs = "".join(re.sub(r"\D", "", w[0]) for w in mid) + \
                    re.sub(r"\D", "", ws[sl][0].split("/")[0]) if sl != si else \
                    re.sub(r"\D", "", ws[si][0].split("/")[0])
                confs = [w[5] for w in mid] + [ws[sl][5]]
                if x1 - x0 > lh * 0.6:
                    out.append((li, "so", x0, x1, top - int(0.7 * lh), bot + int(0.7 * lh), si, sl, digs,
                                min(confs or [0]), 0, 0))
        # --- ngày .. tháng .. năm  (từ khoá có thể dính chữ/số: "Nai,ngày23tháng")
        def _kw(pat, start):
            for k in range(max(0, start), len(T)):
                m = re.search(pat, T[k])
                if m:
                    return k, m
            return -1, None
        # chỉ xét dòng ngày tháng thật: có "ngày" đứng riêng + "năm"/năm 4 số; bỏ dòng họ tên
        if re.search(r"h[o0]\s*(?:va\s*)?ten", ltxt) or not re.search(r"(?<![a-z])n[a-z]?m(?![a-z])|(?:19|20)\d\d", ltxt):
            ni, mn = -1, None
        else:
            ni, mn = _kw(r"(?<![a-z])ng[a-z]?y(?![a-z])", 0)
        ti, mt = _kw(r"th[a-z]{0,3}ng", ni) if ni >= 0 else (-1, None)
        if ni >= 0 and ti < 0:
            # chữ "tháng" bị số viết tay dính vào nên đọc sai ("váng", "thảng"…) → khớp gần đúng
            import difflib
            for k in range(ni + 1, len(T)):
                core = re.sub(r"[^a-z]", "", T[k])
                if 3 <= len(core) <= 7 and difflib.SequenceMatcher(None, core, "thang").ratio() >= 0.6:
                    m_ = re.search(re.escape(core[:2]), T[k]) if core else None
                    class _M:
                        pass
                    mt = _M()
                    st_ = T[k].find(core[0])
                    mt.start = (lambda v=st_: v)
                    mt.end = (lambda v=st_ + len(core): v)
                    mt.fuzzy = True
                    ti = k
                    break
        if ti == ni and ti >= 0 and mt.start() < mn.end():
            ti, mt = _kw(r"th[a-z]{0,3}ng", ni + 1)
        yi, my = _kw(r"n[a-z]?m(?![a-z])", ti) if ti >= 0 else (-1, None)
        if yi == ti and yi >= 0 and my.start() < mt.end():
            yi, my = _kw(r"n[a-z]?m(?![a-z])", ti + 1)
        if ni >= 0 and ti >= 0:
            for kind, (a_, ma), (b_, mb) in (("dd", (ni, mn), (ti, mt)), ("mm", (ti, mt), (yi, my))):
                if b_ < 0:
                    continue
                wa, wb = ws[a_], ws[b_]
                x0 = _xcut(wa, ma.end())
                x1 = _xcut(wb, mb.start()) if a_ != b_ else _xcut(wb, mb.start())
                # bề rộng 1 ký tự đánh máy (lấy trung vị các chữ đọc rõ trên dòng)
                _cws = sorted(w[3] / max(1, len(w[0])) for w in ws if w[5] >= 88 and len(w[0]) >= 3)
                cw_ = max(8, int(_cws[len(_cws) // 2])) if _cws else \
                    (max(8, int(ws[ni][3] / max(1, len(ws[ni][0])))) if ni >= 0 else lh // 2)
                # số viết tay hay dính vào ô chữ "ngày"/"tháng" làm ô chữ rộng ra:
                # tính lại mép theo bề rộng chữ đánh máy
                if ma.start() == 0 and a_ != b_ and wa[3] > (ma.end() + 1.2) * cw_:
                    x0 = wa[1] + int(ma.end() * cw_ * 1.05)
                if a_ != b_ and mb.start() == 0 and kind == "dd" and wb[3] > 5.6 * cw_ \
                        and not getattr(mb, "fuzzy", False):
                    est = wb[1] + wb[3] - int(5.2 * cw_)
                    g_ = _gap_cut(im, wb[1] + cw_ * 0.3, wb[1] + wb[3] - int(4.5 * cw_), wb[2], wb[2] + wb[4])
                    x1 = g_ if g_ else est
                if kind == "dd" and a_ != b_ and not (wb[3] > 5.6 * cw_):
                    # số viết tay có thể lấn sang đầu chữ "tháng" (OCR mất chữ "t") →
                    # tìm khe trắng giữa số và chữ ngay quanh mép trái ô chữ
                    g_ = _gap_cut(im, x0 + cw_, wb[1] + int(1.2 * cw_), wb[2], wb[2] + wb[4])
                    if g_ and g_ > x1:
                        x1 = g_
                if kind == "dd" and getattr(mb, "fuzzy", False) and wb[3] > 5.6 * cw_:
                    est = wb[1] + wb[3] - int(5.2 * cw_)
                    g_ = _gap_cut(im, wb[1] + cw_ * 0.3, wb[1] + wb[3] - int(4.5 * cw_), wb[2], wb[2] + wb[4])
                    x1 = g_ if g_ else est
                if kind == "mm" and getattr(ma, "fuzzy", False):
                    x0 = wa[1] + wa[3] if wa[3] <= 6.2 * cw_ else wa[1] + wa[3]
                if a_ == b_:
                    mid_txt = wa[0][ma.end():mb.start()]
                    confs = [wa[5]]
                else:
                    mid_txt = wa[0][ma.end():] + " ".join(w[0] for w in ws[a_ + 1:b_]) + wb[0][:mb.start()]
                    confs = [w[5] for w in ws[a_ + 1:b_]] + [wa[5]]
                digs = re.sub(r"\D", "", mid_txt)
                if x1 - x0 > lh * 0.5:
                    out.append((li, kind, x0, x1, top - int(0.7 * lh), bot + int(0.7 * lh), a_, b_, digs, min(confs),
                                ma.end(), mb.start()))
    return out


def _hw_read(im, targets, tess, base, td_arg, env):
    """Đọc phần số viết tay ở mỗi vùng với 4 biến thể ảnh → bỏ phiếu."""
    from PIL import Image, ImageOps, ImageFilter
    parts = []
    crops = {}
    for ti, (li, kind, x0, x1, t, b, *_r) in enumerate(targets):
        x0 = max(0, int(x0) + 2); x1 = min(im.size[0], int(x1) - 2)
        t = max(0, int(t)); b = min(im.size[1], int(b))
        if x1 - x0 < 8 or b - t < 8:
            continue
        cr = im.crop((x0, t, x1, b))
        # bỏ viền trắng
        bb = ImageOps.invert(cr).point(lambda v: 255 if v > 60 else 0).getbbox()
        if not bb:
            continue
        cr = cr.crop((max(0, bb[0] - 6), max(0, bb[1] - 6), min(cr.size[0], bb[2] + 6),
                      min(cr.size[1], bb[3] + 6)))
        crops[ti] = cr
        h = cr.size[1]
        sc = max(1.0, 70.0 / max(1, h))
        base_im = cr.resize((int(cr.size[0] * sc), int(h * sc)), Image.LANCZOS) if sc > 1.05 else cr
        bw = base_im.point(lambda v: 0 if v < 150 else 255)
        vars_ = [base_im, bw, bw.filter(ImageFilter.MinFilter(3)),
                 base_im.resize((int(base_im.size[0] * 1.6), int(base_im.size[1] * 1.6)), Image.LANCZOS)]
        for v in vars_:
            parts.append((ti, ImageOps.expand(v, border=20, fill=255)))
    if not parts:
        return {}
    gap = 50
    Wd = max(p_[1].size[0] for p_ in parts) + 2 * gap
    Hd = sum(p_[1].size[1] for p_ in parts) + gap * (len(parts) + 1)
    sheet = Image.new("L", (Wd, Hd), 255)
    pos, y = [], gap
    for ti, v in parts:
        sheet.paste(v, (gap, y))
        pos.append((y, y + v.size[1], ti))
        y += v.size[1] + gap
    fn = base + "_hw.png"
    sheet.save(fn)
    _run([tess, fn, base + "_hw", "-l", "eng"] + td_arg +
         ["--psm", "6", "--oem", "1", "-c", "tessedit_char_whitelist=0123456789", "tsv"], env=env)
    rows = _read_tsv(base + "_hw.tsv")
    _rm(base + "_hw.tsv")
    _rm(fn)
    votes = {}
    for ws in rows:
        yc = sum(w[2] + w[4] / 2.0 for w in ws) / len(ws)
        for y0, y1, ti in pos:
            if y0 <= yc <= y1:
                d = re.sub(r"\D", "", "".join(w[0] for w in ws))
                if d:
                    votes.setdefault(ti, []).append(d)
                break
    out = {}
    for ti in set(list(votes) + list(crops)):
        vs = votes.get(ti, [])
        ts = ""
        if vs:
            cnt = {}
            for v in vs:
                cnt[v] = cnt.get(v, 0) + 1
            ts = max(cnt.items(), key=lambda kv: (kv[1], len(kv[0])))[0]
        cs, ps = _hw_classify(crops[ti]) if ti in crops else ("", [])
        pm = min(ps) if ps else 0.0
        pmean = sum(ps) / len(ps) if ps else 0.0
        if cs and (cs == ts or pm >= 0.75):
            out[ti] = (cs, pm, cs == ts, pmean)
        elif cs and ts and len(cs) == len(ts):
            out[ti] = ("".join(c if p >= 0.6 else t for c, t, p in zip(cs, ts, ps)), pm, False, pmean)
        elif cs and pmean >= 0.75:
            out[ti] = (cs, pm, False, pmean)
        elif ts:
            out[ti] = (ts, 0.0, False, 0.0)
        elif cs and pmean >= 0.6:
            out[ti] = (cs, pm, False, pmean)
    return out


# ── Bộ nhận dạng CHỮ SỐ VIẾT TAY (mạng nơ-ron nhỏ huấn luyện trên chữ số viết tay MNIST
#    + chữ viết tay mô phỏng), chạy bằng Python thuần, không cần thư viện ngoài ──
_MLP = None


def _mlp():
    global _MLP
    if _MLP is None:
        _MLP = False
        try:
            import json
            p = os.path.join(_best_dir() or "", "digits_mlp.json")
            if os.path.isfile(p):
                with open(p, "r") as fh:
                    _MLP = json.load(fh)
        except Exception:
            _MLP = False
    return _MLP


def _digit_vec(gray):
    """Ảnh xám 1 chữ số (mực tối) → vector 20x20 giống lúc huấn luyện."""
    from PIL import Image, ImageOps
    inv = ImageOps.invert(gray)
    # bỏ nền xám (ảnh chụp / scan xám): nền → 0, nét mực đậm nhất → 255
    hist = inv.histogram()
    tot = sum(hist)
    acc, bg = 0, 0
    for i_, c_ in enumerate(hist):
        acc += c_
        if acc >= tot * 0.6:
            bg = i_
            break
    mx = max(i_ for i_, c_ in enumerate(hist) if c_) if tot else 255
    if mx - bg > 30:
        sc_ = 255.0 / (mx - bg)
        inv = inv.point(lambda v: 0 if v <= bg + 8 else min(255, int((v - bg) * sc_)))
    bb = inv.point(lambda v: 255 if v > 60 else 0).getbbox()
    if not bb:
        return None
    a = inv.crop(bb)
    w, h = a.size
    sc = 16.0 / max(w, h)
    a = a.resize((max(1, int(round(w * sc))), max(1, int(round(h * sc)))), Image.BILINEAR)
    out = Image.new("L", (20, 20), 0)
    out.paste(a, ((20 - a.size[0]) // 2, (20 - a.size[1]) // 2))
    return [v / 255.0 for v in out.getdata()]


def _mlp_predict(vec):
    import math
    m = _mlp()
    W1, b1, W2, b2 = m["W1"], m["b1"], m["W2"], m["b2"]
    nh = len(b1)
    h = list(b1)
    for i, x in enumerate(vec):
        if x:
            row = W1[i]
            for j in range(nh):
                h[j] += x * row[j]
    h = [v if v > 0 else 0.0 for v in h]
    o = list(b2)
    for j, hv in enumerate(h):
        if hv:
            row = W2[j]
            for k in range(10):
                o[k] += hv * row[k]
    mx = max(o)
    e = [math.exp(v - mx) for v in o]
    t = sum(e)
    p = [v / t for v in e]
    k = max(range(10), key=lambda i: p[i])
    return str(k), p[k]


def _deslant(cr):
    """Nắn thẳng chữ viết tay nghiêng: thử nhiều góc, chọn góc làm hình chiếu dọc 'nhọn' nhất."""
    from PIL import Image, ImageOps
    w, h = cr.size
    mn = min(cr.getdata())
    thr = max(100, min(185, (mn + 255) // 2))
    bw = cr.point(lambda v: 255 if v < thr else 0)          # mực = 255
    best, bk = None, 0.0
    for k in (0.2, 0.1, 0.0, -0.1, -0.2, -0.3, -0.4, -0.5, -0.6, -0.7):
        ext = int(abs(k) * h) + 4
        im = ImageOps.expand(bw, border=(ext, 0, ext, 0), fill=0)
        im = im.transform(im.size, Image.AFFINE, (1, k, -k * h / 2.0, 0, 1, 0), fillcolor=0)
        W = im.size[0]
        px = im.load()
        cols = [0] * W
        for x in range(W):
            c = 0
            for y in range(0, h, 2):
                if px[x, y]:
                    c += 1
            cols[x] = c
        sc = sum(c * c for c in cols)
        if best is None or sc > best:
            best, bk = sc, k
    ext = int(abs(bk) * h) + 4
    g = ImageOps.expand(cr, border=(ext, 0, ext, 0), fill=255)
    if bk:
        g = g.transform(g.size, Image.AFFINE, (1, bk, -bk * h / 2.0, 0, 1, 0),
                        resample=Image.BICUBIC, fillcolor=255)
    return g


def _clean_seg(sub, thr):
    """Xoá mẩu nét nhỏ bị cắt sang từ chữ số bên cạnh (chạm mép trái/phải đoạn cắt)."""
    w, h = sub.size
    px = sub.load()
    ink = [[px[x, y] < thr for x in range(w)] for y in range(h)]
    seen = [[False] * w for _ in range(h)]
    comps = []
    for y in range(h):
        for x in range(w):
            if ink[y][x] and not seen[y][x]:
                st = [(x, y)]; seen[y][x] = True; pts = []
                while st:
                    cx, cy = st.pop(); pts.append((cx, cy))
                    for dx in (-1, 0, 1):
                        for dy in (-1, 0, 1):
                            nx, ny = cx + dx, cy + dy
                            if 0 <= nx < w and 0 <= ny < h and ink[ny][nx] and not seen[ny][nx]:
                                seen[ny][nx] = True; st.append((nx, ny))
                comps.append(pts)
    if len(comps) <= 1:
        return sub
    big = max(len(c) for c in comps)
    out = sub.copy()
    op = out.load()
    for c in comps:
        if len(c) < 0.25 * big and any(x <= 1 or x >= w - 2 for x, _ in c):
            for x, y in c:
                op[x, y] = 255
    return out


def _hw_classify(cr):
    """Nắn nghiêng → tách từng chữ số (vùng mực liền nhau, tách tiếp nếu dính nhau)
    → nhận dạng. Trả về (chuỗi số, [độ tin cậy])."""
    if not _mlp():
        return "", []
    try:
        cr = _deslant(cr)
    except Exception:
        pass
    w, h = cr.size
    px = cr.load()
    mn = min(cr.getdata())
    thr = max(100, min(185, (mn + 255) // 2))
    ink = [[px[x, y] < thr for x in range(w)] for y in range(h)]
    seen = [[False] * w for _ in range(h)]
    comps = []
    for y in range(h):
        for x in range(w):
            if ink[y][x] and not seen[y][x]:
                st = [(x, y)]
                seen[y][x] = True
                x0 = x1 = x; y0 = y1 = y; n = 0
                while st:
                    cx, cy = st.pop()
                    n += 1
                    x0 = min(x0, cx); x1 = max(x1, cx); y0 = min(y0, cy); y1 = max(y1, cy)
                    for dx in (-1, 0, 1):
                        for dy in (-1, 0, 1):
                            nx, ny = cx + dx, cy + dy
                            if 0 <= nx < w and 0 <= ny < h and ink[ny][nx] and not seen[ny][nx]:
                                seen[ny][nx] = True
                                st.append((nx, ny))
                comps.append([x0, y0, x1, y1, n])
    if not comps:
        return "", []
    big = max(c[4] for c in comps)
    # bỏ chữ in của dòng trên/dưới lọt vào vùng cắt: mẩu chạm mép trên/dưới và thấp hơn hẳn
    mains = [c for c in comps if c[4] >= 0.3 * big]
    hmed = sorted(c[3] - c[1] + 1 for c in mains)[len(mains) // 2] if mains else 1
    comps = [c for c in comps if not ((c[1] <= 1 or c[3] >= h - 2) and (c[3] - c[1] + 1) < 0.7 * hmed)]
    if comps:
        L = max(comps, key=lambda c: (c[3] - c[1], c[4]))
        Lh = L[3] - L[1] + 1
        comps = [c for c in comps if not (c[3] < L[1] + 0.3 * Lh or c[1] > L[3] - 0.3 * Lh)
                 or (c[3] - c[1] + 1) >= 0.6 * Lh]
    if not comps:
        return "", []
    big = max(c[4] for c in comps)
    hmax = max(c[3] - c[1] + 1 for c in comps)
    comps = [c for c in comps if c[4] >= max(10, 0.05 * big) and (c[3] - c[1] + 1) >= 0.3 * hmax]
    comps.sort(key=lambda c: c[0])
    merged = []
    for c in comps:
        if merged:
            p = merged[-1]
            ov = min(p[2], c[2]) - max(p[0], c[0])
            if ov > 0.5 * min(p[2] - p[0] + 1, c[2] - c[0] + 1):
                merged[-1] = [min(p[0], c[0]), min(p[1], c[1]), max(p[2], c[2]), max(p[3], c[3]), p[4] + c[4]]
                continue
        merged.append(c)
    # bỏ nét "/" dính sát mép phải (thuộc "/PC02")
    while merged and merged[-1][2] >= w - 3 and \
            (merged[-1][2] - merged[-1][0] + 1) < 0.45 * (merged[-1][3] - merged[-1][1] + 1) and len(merged) > 1:
        merged.pop()
    if not merged:
        return "", []
    # chữ số viết dính nhau → thử các cách tách (tại cột ít mực), chọn cách mà bộ nhận
    # dạng tin cậy nhất; tách thêm phải "đáng" hơn hẳn mới chọn (tránh tách đôi 1 chữ số)
    import math
    hh = max(c[3] - c[1] + 1 for c in merged) if merged else 1

    def _score(x0, x1, y0=0, y1=None):
        y1 = h - 1 if y1 is None else y1
        sub = _clean_seg(cr.crop((x0, max(0, y0 - 3), x1 + 1, min(h, y1 + 4))), thr)
        v = _digit_vec(sub)
        if v is None:
            return None
        return _mlp_predict(v)

    boxes = []
    for c in merged:
        cw = c[2] - c[0] + 1
        if cw <= 0.75 * hh:
            boxes.append((c[0], c[1], c[2], c[3]))
            continue
        colc = [sum(1 for y in range(c[1], c[3] + 1) if ink[y][x]) for x in range(c[0], c[2] + 1)]
        mxc = max(colc) or 1
        cand = [x for x in range(int(0.22 * hh), cw - int(0.22 * hh))
                if colc[x] <= 0.45 * mxc and colc[x] <= min(colc[max(0, x - 3):x + 4])]
        # gộp các điểm cắt sát nhau
        cc = []
        for x in cand:
            if not cc or x - cc[-1] > 0.18 * hh:
                cc.append(x)
        cand = cc[:6]
        best_seg, best_sc = [(0, cw - 1)], None
        segs = [[(0, cw - 1)]]
        for i in cand:
            segs.append([(0, i), (i + 1, cw - 1)])
        for i in range(len(cand)):
            for j in range(i + 1, len(cand)):
                segs.append([(0, cand[i]), (cand[i] + 1, cand[j]), (cand[j] + 1, cw - 1)])
        for sg in segs:
            if any((b2 - a2 + 1) < 0.2 * hh or (b2 - a2 + 1) > 1.5 * hh for a2, b2 in sg):
                continue
            tot, okk = 0.0, True
            for a2, b2 in sg:
                r_ = _score(c[0] + a2, c[0] + b2, c[1], c[3])
                if not r_:
                    okk = False
                    break
                tot += math.log(max(1e-6, r_[1]))
            if not okk:
                continue
            sc = tot - 0.6 * (len(sg) - 1)
            if best_sc is None or sc > best_sc:
                best_sc, best_seg = sc, sg
        for a2, b2 in best_seg:
            boxes.append((c[0] + a2, c[1], c[0] + b2, c[3]))
    s_, ps = "", []
    for (x0, y0, x1, y1) in boxes:
        sub = _clean_seg(cr.crop((x0, max(0, y0 - 3), x1 + 1, min(h, y1 + 4))), thr)
        v = _digit_vec(sub)
        if v is None:
            continue
        d, p = _mlp_predict(v)
        s_ += d
        ps.append(p)
    return s_, ps


def _fix_handwritten(tess, png, base, lines, td_arg, env, log, tag):
    try:
        from PIL import Image
        im = Image.open(png).convert("L")
    except Exception:
        return 0
    targets = _hw_targets(lines, im)
    if not targets:
        return 0
    res = _hw_read(im, targets, tess, base, td_arg, env)
    done = 0
    # áp dụng từ phải sang trái trong mỗi dòng để chỉ số word không lệch
    for ti in sorted(res, key=lambda k: (targets[k][0], -targets[k][6])):
        li, kind, x0, x1, t, b, a_, b_, old, oconf, ea, sb = targets[ti]
        val, pm, agree, pmean = res[ti]
        if old and old == val:
            continue
        # đã có số (thường là số đánh máy): chỉ thay khi 2 cách đọc riêng cùng ra 1 kết quả
        # và chắc chắn, hoặc số cũ rõ ràng sai (quá dài / ngày tháng không hợp lệ)
        old_bad = (kind == "so" and len(old) > 5) or \
                  (kind == "dd" and old and not (len(old) <= 2 and 1 <= int(old) <= 31)) or \
                  (kind == "mm" and old and not (len(old) <= 2 and 1 <= int(old) <= 12))
        # số dính liền "/PC02" (vd "245/PC02") gần như chắc là số đánh máy → xét chặt;
        # số đứng tách riêng hoặc ngày tháng đọc kém tin cậy → có thể là chữ viết tay
        typed = (kind == "so" and bool(re.match(r"^\d+/", lines[li][b_][0] if b_ < len(lines[li]) else ""))) \
            or (kind != "so" and oconf >= 90)
        if old and not old_bad:
            if typed and not (agree and pm >= 0.9 and oconf < 92):
                continue
            # đã đọc ra số hợp lệ → chỉ thay khi 2 cách đọc cùng ra 1 kết quả,
            # hoặc bộ nhận dạng chữ viết tay rất chắc mà số cũ đọc kém tin cậy
            # số cũ đọc kém (chữ viết tay bị đọc thành ký tự lạ) và bộ nhận dạng ra nhiều chữ số hơn
            weak_old = oconf < 75 and len(val) > len(old) and pmean >= 0.75
            if not typed and not (agree or (pm >= 0.95 and oconf < 70) or weak_old):
                continue
        ok = (kind == "so" and 1 <= len(val) <= 5) or \
             (kind == "dd" and len(val) <= 2 and 1 <= int(val) <= 31) or \
             (kind == "mm" and len(val) <= 2 and 1 <= int(val) <= 12)
        if not ok:
            continue
        ws = lines[li]
        if kind == "so":
            sw = ws[b_]
            tail = sw[0][sw[0].index("/"):].upper()
            if a_ == b_:
                new = [list(sw)]
                new[0][0] = "Số: " + val + tail
                lines[li] = ws[:a_] + new + ws[b_ + 1:]
            else:
                nw = list(sw); nw[0] = val + tail
                hd = list(ws[a_]); hd[0] = re.match(r"^\D*", hd[0]).group(0) or "Số:"
                lines[li] = ws[:a_] + [hd, nw] + ws[b_ + 1:]
        else:
            wa, wb = list(ws[a_]), list(ws[b_])
            if a_ == b_:
                wa[0] = wa[0][:ea] + " " + val + " " + wa[0][sb:]
                lines[li] = ws[:a_] + [wa] + ws[a_ + 1:]
            else:
                wa[0] = wa[0][:ea]
                wb[0] = wb[0][sb:]
                mid = [wa if wa[0] else None, [val, int(x0), wa[2], max(1, int(x1 - x0)), wa[4], 90.0], wb]
                lines[li] = ws[:a_] + [m for m in mid if m] + ws[b_ + 1:]
        done += 1
        log.append("%s ghi_tay %s=%s" % (tag, kind, val))
    return done


# ── Chữ in nghiêng: đọc thêm 1 lượt trên ảnh đã nắn thẳng, lấy dòng tự tin hơn ──
OCR_DPI = int(os.environ.get("QLYC_OCR_DPI", "300"))
ITALIC_K = 0.2                     # tan(~11°), độ nghiêng thường gặp của chữ in nghiêng


def _line_conf(words):
    n = sum(len(w[0]) for w in words)
    return (sum(w[5] * len(w[0]) for w in words) / n) if n else 0.0


LOWCONF = 82                       # dòng có độ tin cậy dưới mức này → đọc lại bản nắn nghiêng


def _ocr_with_italic(tess, png, base, lang, td_arg, env, log, tag):
    """Lượt chính cả trang; chỉ những dòng đọc KÉM TỰ TIN mới được cắt ra, nắn thẳng
    chữ nghiêng, ghép thành 1 ảnh nhỏ và đọc lại 1 lượt → lấy bản tự tin hơn."""
    _run([tess, png, base, "-l", lang] + td_arg + ["--psm", "6", "--oem", "1", "tsv"],
         env=env)
    main = _read_tsv(base + ".tsv")
    _rm(base + ".tsv")
    # dòng kém tin cậy + LUÔN đọc lại các dòng họ tên / năm sinh / số điện thoại
    # (hay gõ in nghiêng, đọc sai mà Tesseract vẫn "tự tin")
    _FLD = re.compile(r"[Hh][ọoỌO]\s*(?:và\s*)?[Tt][êeÊE]n|HỌ\s*(?:VÀ\s*)?TÊN|n[ăa]m\s*s[iíỉ]nh|"
                      r"s[iíỉ]nh\s*ng[àa]y|\bSN\b|[Đđ]i[ệe]n\s*tho|S[ĐD]T|thu[êe]\s*bao|IM[EES]I", re.I)
    weak = [i for i, ws in enumerate(main)
            if len("".join(w[0] for w in ws)) >= 3 and
            (_line_conf(ws) < LOWCONF or
             (_line_conf(ws) < 93 and _FLD.search(" ".join(w[0] for w in ws))))]
    if not weak:
        log.append("%s italic_lines=0/0" % tag)
        return main
    try:
        from PIL import Image, ImageOps
        im = Image.open(png).convert("L")
    except Exception as e:
        log.append("%s italic LỖI %s" % (tag, str(e)[:60]))
        return main
    K = ITALIC_K
    gap = 50
    parts = []                      # (ảnh, i dòng, trái, trên gốc, ext, ch)
    for i in weak:
        ws = main[i]
        l = max(0, min(w[1] for w in ws) - 12)
        t = max(0, min(w[2] for w in ws) - 10)
        r_ = min(im.size[0], max(w[1] + w[3] for w in ws) + 12)
        b_ = min(im.size[1], max(w[2] + w[4] for w in ws) + 10)
        crop = im.crop((l, t, r_, b_))
        cw, ch = crop.size
        ext = int(K * ch) + 6
        c2 = ImageOps.expand(crop, border=(ext, 0, ext, 0), fill=255)
        c2 = c2.transform(c2.size, Image.AFFINE, (1, K, -K * ch / 2.0, 0, 1, 0),
                          resample=Image.BICUBIC, fillcolor=255)
        parts.append((c2, i, l, t, ext, ch))
    Wd = max(p_[0].size[0] for p_ in parts) + 2 * gap
    Hd = sum(p_[0].size[1] for p_ in parts) + gap * (len(parts) + 1)
    sheet = Image.new("L", (Wd, Hd), 255)
    y = gap
    pos = []
    for c2, i, l, t, ext, ch in parts:
        sheet.paste(c2, (gap, y))
        pos.append((y, y + c2.size[1], i, l, t, ext, ch))
        y += c2.size[1] + gap
    sh = base + "_it.png"
    sheet.save(sh)
    _run([tess, sh, base + "_it", "-l", lang] + td_arg + ["--psm", "6", "--oem", "1", "tsv"],
         env=env)
    ital = _read_tsv(base + "_it.tsv")
    _rm(base + "_it.tsv")
    _rm(sh)
    # gom các dòng của lượt nghiêng về đúng dòng gốc, đổi toạ độ về ảnh gốc
    got = {}
    for ws in ital:
        yc = sum(w[2] + w[4] / 2.0 for w in ws) / len(ws)
        for (y0, y1, i, l, t, ext, ch) in pos:
            if y0 <= yc <= y1:
                for w in ws:
                    yl = (w[2] + w[4] / 2.0) - y0
                    xs = (w[1] - gap) + K * yl - K * ch / 2.0 - ext
                    w[1] = int(xs + l)
                    w[2] = int(w[2] - y0 + t)
                got.setdefault(i, []).extend(ws)
                break
    used = 0
    for i, ws2 in got.items():
        ws2.sort(key=lambda w: w[1])
        ws = main[i]
        t1 = " ".join(w[0] for w in ws)
        t2 = " ".join(w[0] for w in ws2)
        if _line_conf(ws2) > _line_conf(ws) + 6 and abs(len(t2) - len(t1)) < 0.4 * max(8, len(t1)):
            main[i] = ws2
            used += 1
    log.append("%s italic_lines=%d/%d" % (tag, used, len(weak)))
    return main


def _vote_digits(cands):
    """Bỏ phiếu từng chữ số (số bất kỳ: năm sinh, ngày...) giữa các lần đọc."""
    vals = [c for c in cands if c]
    if not vals:
        return ""
    lens = {}
    for v in vals:
        lens[len(v)] = lens.get(len(v), 0) + 1
    L = max(lens, key=lambda k: (lens[k], -abs(k - len(vals[-1]))))
    same = [v for v in vals if len(v) == L]
    out = ""
    for i in range(L):
        cnt = {}
        for v in same:
            cnt[v[i]] = cnt.get(v[i], 0) + 1
        best = max(cnt.values())
        if cnt.get("1", 0) >= 2 and "7" in cnt:
            out += "1"
            continue
        for v in same:
            if cnt[v[i]] == best:
                out += v[i]
                break
    return out


def _put_digits(text, digits):
    """Thay lần lượt các chữ số trong text bằng digits (giữ dấu / . -)."""
    if sum(ch.isdigit() for ch in text) != len(digits):
        return digits
    it = iter(digits)
    return "".join(next(it) if ch.isdigit() else ch for ch in text)


BIRTH_LABEL = (r"(?:n[ăaắâãằ]m|ng[àaáả]y)[,\s]*(?:th[áa]ng[,\s]*)?(?:n[ăaắâã]m[,\s]*)?s[iíìỉĩ]nh"
               r"|s[iíìỉĩ]nh\s*(?:ng[àaáả]y|n[ăaắâã]m)|\bSN\b")


# ── Đọc lại riêng vùng số điện thoại / IMEI / IMSI, bỏ phiếu từng chữ số ──
_NUMCH = set("0123456789.,;-()+/OoQDIl|!SBZg")


def _numeric_word(t):
    t2 = t.strip(":")
    if not t2:
        return False
    d = sum(ch.isdigit() for ch in t2)
    ok = sum(ch in _NUMCH for ch in t2)
    return d >= 1 and ok >= 0.7 * len(t2)


def _vote(cands):
    """Bỏ phiếu theo từng chữ số giữa các lần đọc cùng độ dài."""
    vals = []
    for c in cands:
        if not c:
            continue
        n, ok = _norm_phone(c)
        if ok:
            vals.append(n)
    if not vals:
        return ""
    lens = {}
    for v in vals:
        lens[len(v)] = lens.get(len(v), 0) + 1
    L = max(lens, key=lambda k: (lens[k], k in (10, 15)))
    same = [v for v in vals if len(v) == L]
    out = ""
    for i in range(L):
        cnt = {}
        for v in same:
            cnt[v[i]] = cnt.get(v[i], 0) + 1
        best = max(cnt.values())
        if cnt.get("1", 0) >= 2 and "7" in cnt:
            out += "1"
            continue
        # hoà phiếu → ưu tiên lần đọc riêng vùng số (góc 0°), rồi góc nghiêng, rồi lần đọc chính
        for v in same:
            if cnt[v[i]] == best:
                out += v[i]
                break
    return out


_SHEARS = (0.0, 0.15, 0.3)     # giữ nguyên + nắn nghiêng ~8,5° và ~17° (chữ in nghiêng)


def _batch_reads(tess, png, boxes, base, td_arg, env):
    """Cắt mọi vùng số, phóng to 1,5 lần, nắn nghiêng; ghép thành MỘT ảnh cho mỗi góc
    → mỗi trang chỉ thêm 2 lượt tesseract nhỏ. Trả về reads[i] = [đọc_góc1, đọc_góc2]."""
    from PIL import Image, ImageOps
    im = Image.open(png).convert("L")
    crops = []
    for (l, t, w, h) in boxes:
        pad = max(6, h // 3)
        c = im.crop((max(0, l - pad), max(0, t - pad),
                     min(im.size[0], l + w + pad), min(im.size[1], t + h + pad)))
        crops.append(c.resize((int(c.size[0] * 1.5), int(c.size[1] * 1.5)), Image.LANCZOS))
    reads = [[] for _ in boxes]
    for k in _SHEARS:
        parts = []
        for c in crops:
            cw, ch = c.size
            ext = int(k * ch) + 4
            c2 = ImageOps.expand(c, border=(ext, 0, ext, 0), fill=255)
            if k:
                c2 = c2.transform(c2.size, Image.AFFINE, (1, k, -k * ch / 2.0, 0, 1, 0),
                                  resample=Image.BICUBIC, fillcolor=255)
            parts.append(c2)
        gap = 60
        W = max(p.size[0] for p in parts) + 2 * gap
        H = sum(p.size[1] for p in parts) + gap * (len(parts) + 1)
        sheet = Image.new("L", (W, H), 255)
        y = gap
        for p_ in parts:
            sheet.paste(p_, (gap, y))
            y += p_.size[1] + gap
        fn = "%s_n%d.png" % (base, int(k * 100))
        sheet.save(fn)
        _, out = _run([tess, fn, "stdout", "-l", "eng"] + td_arg +
                      ["--psm", "6", "--oem", "1",
                       "-c", "tessedit_char_whitelist=0123456789.,;-()+/ "],
                      env=env, timeout=60)
        _rm(fn)
        got = [re.sub(r"\D", "", ln) for ln in out.splitlines()]
        got = [g for g in got if len(g) >= 4]
        if len(got) == len(boxes):
            for i, g in enumerate(got):
                reads[i].append(g)
    return reads


def _fix_phone_lines(tess, png, base, lines, td_arg, env, log, tag):
    todo = []                        # (dòng, nhóm chỉ số từ, số đọc lần đầu, loại)
    prev_birth = False
    for li, words in enumerate(lines):
        lt = " ".join(w[0] for w in words)
        is_birth = bool(re.search(BIRTH_LABEL, lt, re.I)) or prev_birth
        prev_birth = bool(re.search(BIRTH_LABEL, lt, re.I)) and not re.search(r"\d", lt)
        if not is_birth and not re.search(PHONE_LABEL + r"|li[êe]n\s*h[êệe]", lt, re.I) \
           and not any(re.fullmatch(r"[\d.\s]{9,}", w[0]) for w in words):
            continue
        groups, cur = [], []
        for idx, w in enumerate(words):
            if _numeric_word(w[0]):
                cur.append(idx)
            else:
                if cur:
                    groups.append(cur)
                cur = []
        if cur:
            groups.append(cur)
        for g in groups:
            main = re.sub(r"\D", "", "".join(words[i][0] for i in g).translate(_OCR_DIGIT))
            if len(main) >= 8:
                todo.append((li, g, main, "sdt"))
            elif is_birth and len(main) >= 4:
                todo.append((li, g, main, "ns"))
    if not todo:
        return False
    boxes = []
    for li, g, main, kind in todo:
        ws = lines[li]
        l = min(ws[i][1] for i in g)
        t = min(ws[i][2] for i in g)
        r_ = max(ws[i][1] + ws[i][3] for i in g)
        b_ = max(ws[i][2] + ws[i][4] for i in g)
        boxes.append((l, t, r_ - l, b_ - t))
    reads = _batch_reads(tess, png, boxes, base, td_arg, env)
    for (li, g, main, kind), rd in zip(todo, reads):
        ws = lines[li]
        if kind == "ns":
            best = _vote_digits(rd + [main])
            if not best:
                continue
            orig = "".join(ws[i][0] for i in g)
            if best != main:
                log.append("%s namsinh %s->%s" % (tag, main, best))
            ws[g[0]][0] = _put_digits(orig.translate(_OCR_DIGIT), best)
            for i in g[1:]:
                ws[i][0] = ""
            continue
        best = _vote(rd + [main])
        if not best:
            continue
        n_main, _ = _norm_phone(main)
        if best != n_main:
            log.append("%s sdt %s->%s" % (tag, n_main, best))
        ws[g[0]][0] = best
        for i in g[1:]:
            ws[i][0] = ""
    for ws in lines:
        ws[:] = [w for w in ws if w[0]]
    return True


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


# Ký tự hay bị đọc nhầm khi gõ IN NGHIÊNG (mã loại đối tượng: CA, HN, ST, TX, TN, TT...)
_DT_CODES = ["CA", "HN", "ST", "TX", "TN", "TT", "QLNV", "KTNV", "LQANQG"]
_DT_CONF = {
    "T": set("71IJLF|!†"), "X": set("YK×%*V"), "N": set("HWMИ"), "H": set("NMK#"),
    "S": set("58$§"), "A": set("4R@Λ"), "C": set("(GOE€{"), "Q": set("O0D"),
    "L": set("I1|"), "V": set("YU"), "K": set("XR"), "G": set("C6"),
}


def _dt_code(t):
    """"7x", "Ty", "T×", "1N", "(A", "5T", "QLNY" → mã loại đối tượng đúng."""
    tok = re.split(r"[\s,;:.\-–()/]+", _strip_vn(t or "").strip())
    tok = [x for x in tok if x]
    if not tok:
        return ""
    w = tok[0].upper()
    if len(w) > 6 or (len(tok) > 1 and len(tok[1]) > 3 and not re.match(r"[A-Z]", tok[1])):
        pass
    best, bs, tie = "", 0.0, False
    for c in _DT_CODES:
        if len(c) != len(w):
            continue
        sc, miss = 0.0, 0
        for a_, b_ in zip(w, c):
            if a_ == b_:
                sc += 1
            elif a_ in _DT_CONF.get(b_, ()):
                sc += 0.8
            else:
                miss += 1
        if miss > (1 if len(c) >= 4 else 0):
            continue
        if sc > bs:
            best, bs, tie = c, sc, False
        elif sc == bs:
            tie = True
    need = 1.6 if len(best) == 2 else len(best) - 1.2
    return best if best and not tie and bs >= need else ""


def match_doituong(t):
    l = (t or "").lower()
    m = re.match(r"^\s*(ca|hn|st|tx|tt|tn|qlnv|ktnv|lqanqg)\b", l)
    if m and len(l.strip()) <= 8:
        return m.group(1).upper()
    if len(l.strip()) <= 10:
        c = _dt_code(t)
        if c:
            return c
    for k, vs in (("Chuyên án", ["chuyên án"]), ("Hiềm nghi", ["hiềm nghi"]),
                  ("Sưu tra", ["sưu tra"]), ("Truy nã", ["truy nã", "truy na"]),
                  ("Truy tìm", ["truy tìm", "truy tim"]),
                  ("Truy xét", ["truy xét", "truy xet"]),
                  ("QLNV", ["qlnv"]), ("KTNV", ["ktnv"]), ("LQANQG", ["lqanqg"]),
                  ("Khiếu kiện", ["khiếu kiện"]), ("Vụ án", ["vụ án"])):
        for v in vs:
            if v in l:
                return k
    return _fuzzy(t, ["Chuyên án", "Hiềm nghi", "Sưu tra", "Truy nã", "Truy tìm",
                      "Truy xét", "Khiếu kiện", "Vụ án"], 0.72)


def _fuzzy(t, choices, cut):
    """Khớp gần đúng (bỏ dấu, bỏ khoảng trắng): "hem nghĩ", "hiezm nghi" → "Hiềm nghi"."""
    import difflib
    a = re.sub(r"[^a-z]", "", _strip_vn(t or "").lower())
    if len(a) < 4:
        return ""
    best, bs = "", 0.0
    for c in choices:
        b = re.sub(r"[^a-z]", "", _strip_vn(c).lower())
        sc = difflib.SequenceMatcher(None, a, b).ratio()
        if sc > bs:
            best, bs = c, sc
    return best if bs >= cut else ""


def match_tinhchat(t):
    l = (t or "").lower()
    for k, vs in (("Hình sự", ["hình sự"]), ("Ma túy", ["ma túy", "ma tuy"]),
                  ("Kinh tế", ["kinh tế"]), ("An ninh", ["an ninh"]),
                  ("Phản động", ["phản động"]), ("Gián điệp", ["gián điệp"]),
                  ("Môi trường", ["môi trường"])):
        for v in vs:
            if v in l:
                return k
    return _fuzzy(t, ["Hình sự", "Ma túy", "Kinh tế", "An ninh", "Phản động",
                      "Gián điệp", "Môi trường"], 0.8)


# "Họ và tên lãnh đạo ...:", "Lãnh đạo phòng yêu cầu:", "Lãnh đạo đơn vị yêu cầu:"
LD_LABEL = r"(?:[Hh]ọ\s+(?:và\s+)?[Tt]ên\s+)?[Ll]ãnh\s*đạo[^:\n]{0,40}:"
CB_LABEL = r"(?:[Hh]ọ\s+(?:và\s+)?[Tt]ên\s+)?[Cc]án\s*bộ\s+(?:phối\s*hợp|th[ựu]c\s*hi[ệe]n|tr[ựu]c\s*ti[ếe]p)[^:\n]{0,30}:"


def find_namsinh(lines):
    """Năm sinh: "Năm sinh: 1987", "Sinh ngày 12/3/1990", "sinh ngày 12 tháng 3
    năm 1990", "Ngày, tháng, năm sinh", "SN:"; chịu lỗi OCR (ã, ỉ, O→0, l→1)."""
    lab = re.compile(r"(?:n[ăaắâãằ]m|ng[àaáả]y)[,\s]*(?:th[áa]ng[,\s]*)?(?:n[ăaắâã]m[,\s]*)?"
                     r"s[iíìỉĩ]nh|s[iíìỉĩ]nh\s*(?:ng[àaáả]y|n[ăaắâã]m)|\bSN\b|\bs[iíìỉĩ]nh\s*:",
                     re.I)
    for k, ln in enumerate(lines):
        m = lab.search(ln)
        if not m or re.search(r"n[ơo]i\s*s[iíì]nh|s[iíì]nh\s*s[ốo]ng|h[ọo]c\s*s[iíì]nh",
                                ln[max(0, m.start() - 6):m.end() + 6], re.I):
            continue
        tail = ln[m.end():m.end() + 60]
        if not re.search(r"\d", tail) and k + 1 < len(lines):
            tail = lines[k + 1][:60]
        t2 = re.sub(r"(?<=\d)[OoQD]|[OoQD](?=\d)", "0", tail)
        t2 = re.sub(r"(?<=\d)[Il|]|[Il|](?=\d)", "1", t2)
        t2 = re.sub(r"(?<=\d)\s+(?=\d)", "", t2)
        md = re.search(r"(\d{1,2})\s*[/\-.]\s*(\d{1,2})\s*[/\-.]\s*((?:19|20)\d{2})", t2)
        if md:
            return "%d/%d/%s" % (int(md.group(1)), int(md.group(2)), md.group(3))
        md = re.search(r"(\d{1,2})\s*th[áa]ng\s*(\d{1,2})\s*n[ăaắâã]m\s*((?:19|20)\d{2})", t2, re.I)
        if md:
            return "%d/%d/%s" % (int(md.group(1)), int(md.group(2)), md.group(3))
        my = re.search(r"((?:19|20)\d{2})", t2)
        if my:
            return my.group(1)
    return ""


_YEAR_FIX = str.maketrans({"O": "0", "o": "0", "D": "0", "Q": "0", "I": "1", "l": "1",
                           "|": "1", "!": "1", "S": "5", "B": "8", "g": "9", "Z": "2"})


def _find_year(txt):
    """Tìm năm sinh (hoặc ngày sinh) trong chuỗi giá trị, chịu lỗi OCR chữ↔số."""
    t = re.sub(r"\b[0-9OoDQIl|!SBZg]{4}\b",
               lambda m: m.group(0).translate(_YEAR_FIX)
               if sum(c.isdigit() for c in m.group(0)) >= 2 else m.group(0), txt)
    t = re.sub(r"(?<=\d)\s(?=\d)", "", t)
    md = re.search(r"(\d{1,2})\s*[/\-.]\s*(\d{1,2})\s*[/\-.]\s*((?:19|20)\d{2})", t)
    if md:
        return "%d/%d/%s" % (int(md.group(1)), int(md.group(2)), md.group(3))
    my = re.search(r"(?<!\d)((?:19[2-9]|20[0-2])\d)(?!\d)", t)
    return my.group(1) if my else ""


_ID_LABEL = re.compile(r"[Hh][ọo]\s*(?:và\s*)?[Tt][êe]n(?P<rest>[^:\n]{0,90}?)\s*:\s*(?P<val>.*)$")


def parse_identity(lines):
    """Nhãn gộp: "Họ và tên, tên gọi khác, năm sinh, nam/nữ: Phạm Văn A, Tý, 1983, Nam"
    (nhãn có thể xuống dòng; giá trị có thể nằm ở dòng dưới). Trả về (họ tên, năm sinh)."""
    n = len(lines)
    for k in range(n):
        ln = lines[k]
        if not re.search(r"[Hh][ọo]\s*(?:và\s*)?[Tt][êe]n", ln) \
           or re.search(r"lãnh\s*đạo|cán\s*bộ", ln, re.I):
            continue
        txt, used = ln, 1
        if ":" not in ln and k + 1 < n:            # nhãn bị xuống dòng
            txt, used = ln + " " + lines[k + 1], 2
        m = _ID_LABEL.search(txt)
        if not m:
            continue
        rest = m.group("rest")
        if not re.search(r"t[êe]n\s*g[oọ]i|n[ăa]m\s*s[iíỉ]nh|s[iíỉ]nh|nam\s*/\s*n[ữu]|gi[ớo]i",
                         rest, re.I):
            return "", ""                           # nhãn thường → để logic cũ xử lý
        labs = ["ten"]
        for part in re.split(r"[,;/]|\bvà\b", rest):
            pl = part.strip().lower()
            if not pl:
                continue
            if re.search(r"g[oọ]i", pl):
                labs.append("khac")
            elif re.search(r"s[iíỉ]nh", pl):
                labs.append("ns")
            elif re.search(r"nam|n[ữu]|gi[ớo]i", pl):
                if "gt" not in labs:
                    labs.append("gt")
        val = m.group("val").strip()
        j = k + used
        while j < n and len(val) < 120 and not re.search(r"(?:19|20)\d\d|[A-Za-zÀ-ỹ]{2}.*[,;]", val):
            if re.match(r"^\s*(?:\d{1,2}[.)]|[-–•+])\s", lines[j]) or ":" in lines[j]:
                break
            val = (val + " " + lines[j]).strip()
            j += 1
        if not val and j < n:
            val = lines[j].strip()
        parts = [x.strip(" \t.:-") for x in re.split(r"[;,]", val)]
        parts = [x for x in parts if x]
        ten = parts[0] if parts else ""
        ten = re.split(r"\s*\(|\s+(?:19|20)\d\d|\s+(?:Nam|Nữ)\b|\s{3,}", ten)[0].strip(" .,-")
        ns = ""
        if "ns" in labs and len(parts) >= len(labs):
            ns = _find_year(parts[labs.index("ns")])
        if not ns:
            ns = _find_year(val)
        return ten, ns
    return "", ""


_DV_CODE = re.compile(r"(?<![A-Za-z0-9])P[\s.]*([AC])[\s.]*([0-9OoDQ]{2})(?![0-9])", re.I)
_DV_LABEL = re.compile(r"^[\s\-–•+*]*(?:\d{1,2}\s*[.)]\s*)?[ĐđD][ơoớờ]n\s*v[ịiì]"
                       r"(?P<yc>\s*(?:y[êe]u\s*c[ầa]u|đ[ềe]\s*ngh[ịi]|y\s*/\s*c|ch[ủu]\s*tr[ìi]))?"
                       r"[^:\n]{0,12}?:\s*(?P<v>.*)$", re.I)


def _dv_code(txt):
    m = _DV_CODE.search(txt or "")
    if not m:
        return ""
    d = m.group(2).translate(str.maketrans({"O": "0", "o": "0", "D": "0", "Q": "0"}))
    return "P" + m.group(1).upper() + d


def find_donvi(lines, kyhieu=""):
    """Đơn vị yêu cầu: cấp phòng → mã (PC02, PA05...); cấp phường/xã → nguyên tên."""
    best = None                      # (ưu tiên, giá trị)
    for ln in lines:
        m = _DV_LABEL.match(ln)
        if not m:
            continue
        v = m.group("v")
        v = re.split(r"\s{3,}|;|\s[-–]\s*(?:[Ss][ốo]\s*)?(?:[Đđ]i[ệe]n\s*tho|S[ĐD]T|ĐT)"
                     r"|\s(?:[Ss][ốo]\s*)?(?:[Đđ]i[ệe]n\s*tho[aạ]i|S[ĐD]T)\b", v)[0]
        v = v.strip(" \t.,:;-–")
        if len(v) < 2:
            continue
        pr = 0 if m.group("yc") else 1
        if best is None or pr < best[0]:
            best = (pr, v)
        if pr == 0:
            break
    if best:
        v = best[1]
        code = _dv_code(v)
        if code:
            return code
        v = re.sub(r"^(?:[Pp]hòng)\s+(?=[Cc]ông\s*an)", "", v)
        if re.match(r"[Pp]h[òo]ng\b", v) and _dv_code(kyhieu):
            return _dv_code(kyhieu)          # cấp phòng ghi tên đầy đủ → lấy mã theo số VB
        return v
    code = _dv_code(kyhieu)
    if code:
        return code
    # Tiêu đề góc trái: "CÔNG AN PHƯỜNG TRẢNG DÀI", "CÔNG AN XÃ ..."
    for ln in lines[:10]:
        m = re.search(r"(C[ÔO]NG\s*AN\s+(?:PH[ƯU][ỜO]NG|X[ÃA]|TH[ỊI]\s*TR[ẤA]N|ĐẶC\s*KHU)\s+[^\d,;:]{2,40})",
                      ln, re.I)
        if m:
            t = re.split(r"\s{3,}|C[ỘO]NG\s+H[ÒO]A", m.group(1))[0].strip(" .,-")
            t = _title(t).replace("Công An", "Công an")
            return re.sub(r"\s(Phường|Xã|Thị Trấn|Đặc Khu)\s", lambda m: " " + m.group(1).lower() + " ", t)
    return ""


def _strip_vn(t):
    import unicodedata
    t = unicodedata.normalize("NFD", t or "")
    t = "".join(c for c in t if unicodedata.category(c) != "Mn")
    return t.replace("đ", "d").replace("Đ", "D")


_DATE_DIG = str.maketrans({"O": "0", "o": "0", "D": "0", "Q": "0", "I": "1", "l": "1",
                           "|": "1", "!": "1", "S": "5", "B": "8", "Z": "2"})


def _ok_date(d, m, y):
    try:
        d, m, y = int(d), int(m), int(y)
    except Exception:
        return ""
    if 1 <= d <= 31 and 1 <= m <= 12 and 2000 <= y <= 2099:
        return "%d/%d/%d" % (d, m, y)
    return ""


def find_vb_date(lines):
    """Ngày ban hành dưới dòng "Độc lập - Tự do - Hạnh phúc":
    "Đồng Nai, ngày 23tháng 12 năm2026" → 23/12/2026 (số có thể dính liền chữ)."""
    n = len(lines)
    start = 0
    for i in range(min(n, 20)):
        if re.search(r"[Đđ][ộo]c\s*l[ậa]p|[Hh][ạa]nh\s*ph[úu]c", lines[i]):
            start = i
            break
    order = list(range(start, min(n, start + 6))) + list(range(0, min(n, 20)))
    seen = set()
    for i in order:
        if i in seen:
            continue
        seen.add(i)
        t = _strip_vn(lines[i]).lower()
        if re.search(r"\btu\s*ngay|\bden\s*ngay|\bbk\s*4|sinh\s*ngay|ngay\s*sinh", t):
            continue                  # ngày của biện pháp / ngày sinh, không phải ngày văn bản
        # sửa chữ↔số trong cụm số
        t = re.sub(r"(?<=\d)[oOlIi|!](?=\d)|(?<=\d)[oOlIi|!]\b|\b[oOlI|](?=\d)",
                   lambda m: m.group(0).translate(_DATE_DIG), t)
        # 1) ngày .. tháng .. năm .. (không cần khoảng trắng)
        m = re.search(r"ng[a-z]{0,3}y?\s*(\d{1,2})\s*[,.]?\s*th[a-z]{0,4}\s*(\d{1,2})\s*[,.]?\s*"
                      r"n[a-z]{0,2}m?\s*(\d{4})", t)
        if m and _ok_date(*m.groups()):
            return _ok_date(*m.groups())
        m = re.search(r"(\d{1,2})\s*th[a-z]{0,4}\s*(\d{1,2})\s*n[a-z]{0,2}m?\s*(\d{4})", t)
        if m and _ok_date(*m.groups()):
            return _ok_date(*m.groups())
        # 2) ngày 23/12/2026
        m = re.search(r"ng[a-z]{0,3}y?\s*(\d{1,2})\s*[/.\-]\s*(\d{1,2})\s*[/.\-]\s*(\d{4})", t)
        if m and _ok_date(*m.groups()):
            return _ok_date(*m.groups())
        # 3) dòng có "ngày" + "tháng"/"năm" → lọc lấy số theo thứ tự
        if re.search(r"ng[a-z]{0,2}y", t) and re.search(r"th[a-z]{0,3}ng|n[a-z]?m", t):
            nums = re.findall(r"\d+", t)
            for k in range(len(nums) - 2):
                d = _ok_date(nums[k], nums[k + 1], nums[k + 2])
                if d:
                    return d
    return ""


# Họ phổ biến: chữ IN HOA hay bị mất dấu ngã/huyền ("NGUYỄN" → "NGUYÊN") → sửa lại họ
_SURNAME = {"NGUYEN": "Nguyễn", "TRAN": "Trần", "LE": "Lê", "PHAM": "Phạm", "HOANG": "Hoàng",
            "HUYNH": "Huỳnh", "PHAN": "Phan", "VU": "Vũ", "VO": "Võ", "DANG": "Đặng", "BUI": "Bùi",
            "DO": "Đỗ", "HO": "Hồ", "NGO": "Ngô", "DUONG": "Dương", "LY": "Lý", "TRUONG": "Trương",
            "DINH": "Đinh", "LAM": "Lâm", "TRINH": "Trịnh", "DOAN": "Đoàn", "LUONG": "Lương",
            "HA": "Hà", "TO": "Tô", "LUU": "Lưu", "CHAU": "Châu", "THAI": "Thái", "QUACH": "Quách",
            "TONG": "Tống", "VUONG": "Vương", "TA": "Tạ", "CAO": "Cao", "MAI": "Mai", "TRIEU": "Triệu",
            "HUA": "Hứa", "KIEU": "Kiều", "LAI": "Lại", "NONG": "Nông", "THACH": "Thạch", "DAO": "Đào"}
_SURNAME_OK = set(_SURNAME.values()) | {"La", "Lã", "Lò", "Đàm", "Mạc", "Âu", "Ninh", "Bạch",
                                         "Giang", "Khúc", "Kim", "Đồng", "Phùng", "Tăng", "Văn",
                                         "Hầu", "Doãn", "Diệp", "Lục", "Mã", "Từ", "Ông", "Thân", "Hàn"}


def _fix_surname(name):
    t = (name or "").strip()
    if not t:
        return t
    parts = t.split()
    first = parts[0]
    cap = first[:1].upper() + first[1:].lower()
    if cap in _SURNAME_OK:
        if first.isupper() and len(parts) > 1 and all(p.isupper() for p in parts):
            return t
        return t
    key = _strip_vn(first).upper()
    if key in _SURNAME:
        fixed = _SURNAME[key]
        parts[0] = fixed.upper() if first.isupper() else fixed
        return " ".join(parts)
    return t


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
    # "Tr ần" → "Trần" ; nhưng giữ "các đối", "trên địa" (âm tiết đã trọn)
    raw = re.sub(r"(?<![A-Za-zÀ-ỹđĐ])([A-Za-zđĐ]*?(?:[bdgklqrsvxz]|(?<![cn])h|(?<!n)g))\s+([" + VIET + "])",
                 r"\1\2", raw)

    lines = [l.strip() for l in raw.split("\n")]
    lines = [l for l in lines if l != ""]
    n_l = len(lines)

    r = {"kyhieu": "", "hoten": "", "doituong": "", "tinhchat": "",
         "noidung": "", "sdt": "", "ngaynhan": "", "ngayxong": "", "phoihop": "",
         "namsinh": "", "donvi": ""}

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

    ngay = find_vb_date(lines)

    if so_vb and ngay:
        r["kyhieu"] = so_vb + ", ngày " + ngay
    elif so_vb:
        r["kyhieu"] = so_vb
    elif ngay:
        r["kyhieu"] = ngay

    # ══ 2. HỌ VÀ TÊN ══ (tránh nhầm "Họ và tên lãnh đạo / cán bộ")
    i_ht = -1
    for k in range(n_l):
        if re.search(r"[Hh][ọo]\s+(?:và\s+)?[Tt]ên", lines[k]) \
           and not re.search(r"lãnh\s*đạo|cán\s*bộ", lines[k], re.I):
            i_ht = k
            break
    i = -1
    for k in range(n_l):
        if re.search(r"[Hh]ọ\s+(?:và\s+)?[Tt]ên\s*:", lines[k]) \
           and not re.search(r"lãnh\s*đạo|cán\s*bộ", lines[k]):
            i = k
            break
    if i >= 0:
        m = re.search(r"[Hh]ọ\s+(?:và\s+)?[Tt]ên\s*:\s*(.+)$", lines[i])
        if m:
            val = re.split(r"\s+[Tt]ên\s+g[oọ]i|\s+[Nn]ăm\s+sinh|\s+[Gg]i[ớo]i\s+t[íi]nh"
                           r"|[,;]?\s+[Ss]inh\s+(?:ngày|năm)|\s{3,}"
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
        val = re.split(r"[Tt]h[ôo]ng\s+tin\s+kh[áa]c", val)[0]
        for k in range(i + 1, n_l):
            nx = lines[k]
            # nội dung dài sang trang sau: bỏ dòng đánh dấu trang, số trang
            if re.match(r"^-{2,}\s*TRANG\s+\d+\s*-{2,}$", nx) \
               or re.match(r"^[-–\s]*(?:[Tt]rang\s*)?\d{1,2}(?:\s*/\s*\d{1,2})?[-–\s]*$", nx) \
               or re.match(r"^[\W_]{1,4}$", nx):
                continue
            # dừng trước gạch đầu dòng mục mới (vd "- Điện thoại:", "- Quê quán:")
            if re.match(r"^\s*[-–—•+]\s*[^:]{1,45}:", nx):
                break
            if re.search(r"[Tt]h[ôo]ng\s+tin\s+kh[áa]c", nx):
                pre = re.split(r"[-–—•]?\s*[Tt]h[ôo]ng\s+tin\s+kh[áa]c", nx)[0].strip()
                if pre:
                    val += " " + pre
                break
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
        if re.search(LD_LABEL + "|" + CB_LABEL, lines[k]):
            for j in range(k, min(k + 6, n_l)):
                if j > k and re.search(r"[Hh]ọ\s+(?:và\s+)?[Tt]ên(?!\s+(?:lãnh|cán))", lines[j]):
                    break
                skip.add(j)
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
    id_ten, id_ns = parse_identity(lines)
    if id_ten and not r["hoten"]:
        r["hoten"] = id_ten
    r["hoten"] = _fix_surname(r.get("hoten", ""))
    r["namsinh"] = id_ns or find_namsinh(lines)
    if not r["namsinh"] and i_ht >= 0:
        # dự phòng: năm đứng riêng trong dòng họ tên / 2 dòng sau
        r["namsinh"] = _find_year(" ".join(lines[i_ht:i_ht + 3]))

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
    # BK có trong phiếu: có ngày → chỉ tính BK có ngày; không BK nào ghi ngày → BK được nêu tên
    keys = set(bk) if bk else {m.group(1) for l in lines for m in re.finditer(BK_RE, l)}
    if tab == "gs":
        # Phiếu chỉ có BK4.2/BK4.3 (xác minh), không có BK4.1 → KHÔNG thêm vào tab Giám sát
        r["khong_bk41"] = bool(keys) and "1" not in keys
        if r["khong_bk41"]:
            r["bk_skip"] = "Không có BK4.1 (chỉ BK4.2/4.3) → không thêm vào Giám sát"
    if tab == "xm":
        # Loại yêu cầu: BK4.2 = Định vị, BK4.3 = CCDL.
        r["loaiyc"] = ", ".join(t for k, t in (("2", "Định vị"), ("3", "CCDL")) if k in keys)
        # Phiếu chỉ có BK4.1 (giám sát), không có BK4.2/BK4.3 → KHÔNG thêm vào tab Xác minh
        r["chi_bk41"] = bool(keys) and not (keys & {"2", "3"})
        if r["chi_bk41"]:
            r["bk_skip"] = "Chỉ có BK4.1 → không thêm vào Xác minh"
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
            # Có cả BK4.2 và BK4.3 → ghi riêng từng khoảng, cách nhau "; "
            #   "25/12/2026-01/01/2027; 01/12/2026-25/12/2026" (BK4.2 trước, BK4.3 sau)
            if bk.get("2") and bk.get("3"):
                def _p(x):
                    try:
                        dd, mm, yy = x.split("/")
                        return "%02d/%02d/%s" % (int(dd), int(mm), yy)
                    except Exception:
                        return x or ""
                def _span(ab):
                    a2, b2 = ab
                    return (_p(a2) + "-" + _p(b2)) if (a2 and b2) else _p(a2 or b2)
                s2, s3 = _span(bk["2"]), _span(bk["3"])
                if s2 and s3 and s2 != s3:
                    r["ngayxong"] = s2 + "; " + s3
        else:
            bd, kt = r["ngaynhan"], r["ngayxong"]
            if bd and kt and "-" not in kt:
                r["ngayxong"] = bd + " - " + kt
        # Ngày Đến = ngày thêm yêu cầu, KHÔNG lấy ngày trong BK / thời hạn
        from helpers import hom_nay
        r["ngaynhan"] = hom_nay()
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
        mm = re.search(label_re + r"\s*(.*)$", lines[idx])
        ten = mm.group(1) if mm else after_colon(lines[idx])
        ten = re.split(r"\s+[Cc]hức\s*vụ|\s+[Đđ]ơn\s*vị|\s{3,}", ten)[0].strip(" \t.,;:-")
        ten = re.split(r"\s*[-–,;]?\s*(?:[Ss][ốo]\s*)?(?:[Đđ]i[ệe]n\s*tho[aạ]i|S[ĐD]T|ĐT)\b", ten)[0]
        ten = re.sub(r"[\d.\s]{9,}$", "", ten).strip(" \t.,;:-")
        sdt = ""
        for k in range(idx, min(idx + 6, n_l)):
            if k > idx and (re.search(r"[Hh]ọ\s+(?:và\s+)?[Tt]ên", lines[k])
                            or re.search(r"(?:[Ll]ãnh\s*đạo|[Cc]án\s*bộ)[^:]{0,40}:", lines[k])
                            or re.match(r"^\s*(\d+|[IVX]+)\.\s", lines[k])):
                break
            m = re.search(r"[Đđ]i[ệe]n\s*tho[aạ]i|S[ĐD]T|\bĐT\b", lines[k])
            seg = lines[k][m.end():] if m else (lines[k] if k == idx else "")
            for c in _phone_runs(seg):
                num, ok = _norm_phone(c)
                if ok and len(num) <= 11:
                    sdt = num
                    break
            if sdt:
                break
        return (prefix + " " + ten + ("-" + sdt if sdt else "")) if ten else ""

    try:
        import import_reader as _ir
        r["donvi"] = find_donvi(lines, r.get("kyhieu", ""))
        r["lucluong"] = _ir.detect_lucluong(r["donvi"], "", r["tinhchat"], r["doituong"])
    except Exception:
        r["lucluong"] = ""

    part_ld = person(LD_LABEL, "LĐ")
    part_cb = person(CB_LABEL, "CB")
    if part_ld and part_cb:
        r["phoihop"] = part_ld + "/(" + part_cb + ")"
    elif part_ld:
        r["phoihop"] = part_ld
    elif part_cb:
        r["phoihop"] = part_cb

    return r
