"""KN3 - Chuẩn bị buổi tiếp công dân: kiểm câu trích, đọc ngày và số văn bản, dựng dòng thời gian, tìm vấn đề.

LLM chỉ chọn câu trích và viết mô tả ngắn. Ngày, số văn bản, số lần gửi đơn, số ngày giải quyết do code đọc và tính.
"""
import hashlib
import json
import re
from datetime import date, datetime

from app import verifier
from app.skills.tiep_cong_dan.rules import HAN_GIAI_QUYET, RULE_NOTE

TRUONG = {"nguoi_dung_don": "Người đứng đơn", "dia_chi": "Địa chỉ", "loai_don": "Loại đơn",
          "noi_dung_yeu_cau": "Nội dung yêu cầu", "ket_qua_giai_quyet": "Kết quả đã giải quyết"}
LOAI_DON = ("khiếu nại", "tố cáo", "kiến nghị", "phản ánh")
LOAI_SU_KIEN = ("don", "thu_ly", "tra_loi", "khac")
# Code đếm số lần gửi đơn, tính hạn từ loai: loai phải khớp nội dung, không thì đếm sai (vd. ngày xây tường bị tính là đơn).
LOAI_KW = {"don": re.compile(r"(?i)\bđơn\b"), "thu_ly": re.compile(r"(?i)thụ lý"),
           "tra_loi": re.compile(r"(?i)trả lời|giải quyết|quyết định")}
LOAI_TEN = {"don": "việc gửi đơn", "thu_ly": "thụ lý", "tra_loi": "trả lời/giải quyết"}
STATUS = {"ok": "Đã đối chiếu", "chua_co": "Chưa có", "can_xac_minh": "Cần xác minh", "da_sua": "Cán bộ đã sửa",
          "ghi_chep": "Theo ghi chép"}
MUC_BB = {"thoi_gian": "Thời gian", "dia_diem": "Địa điểm", "nguoi_tiep": "Người tiếp", "cong_dan": "Công dân",
          "dia_chi": "Địa chỉ", "trinh_bay": "Nội dung công dân trình bày", "tai_lieu": "Tài liệu công dân cung cấp",
          "y_kien": "Ý kiến của người tiếp"}
# Kết luận pháp lý trong biên bản: chỉ ghi khi chính ghi chép có câu đó.
OPINION_BB_RE = re.compile(r"(?i)đúng quy định|sai quy định|đúng pháp luật|trái pháp luật|có căn cứ|không có căn cứ|"
                           r"vô lý|hợp lý|chính đáng|cố tình|gây rối|thiếu thiện chí")

DATE_RES = [re.compile(r"(?<![\d/])(\d{1,2})/(\d{1,2})/(\d{4})(?!\d)"),
            re.compile(r"(?i)ngày\s+(\d{1,2})\s+tháng\s+(\d{1,2})\s+năm\s+(\d{4})")]
SO_VB_RE = re.compile(r"(?i)\bsố[:\s]+(\d+/[\w-]*\w)")
ID_RE = re.compile(r"(?<!\d)(?<!\d[.,])\d{9,12}(?!\d|[.,]\d)")  # CMND/CCCD/số điện thoại


def dates_in(text):
    """Các ngày ghi trong câu, theo thứ tự xuất hiện: '05/8/2026', 'ngày 12 tháng 8 năm 2026'."""
    found = []
    for rx in DATE_RES:
        for m in rx.finditer(str(text)):
            d, mo, y = map(int, m.groups())
            try:
                found.append((m.start(), date(y, mo, d)))
            except ValueError:
                pass
    return [d for _, d in sorted(found)]


def fmt(d):
    return d.strftime("%d/%m/%Y")


def to_date(s):
    return datetime.strptime(s, "%d/%m/%Y").date()


def so_van_ban(text):
    return list(dict.fromkeys(SO_VB_RE.findall(str(text))))


def mask(text):
    """Che CCCD/CMND/số điện thoại khi in ra: 027068001234 -> 0270xxxxxx34 (không dùng * vì markdown biến thành chữ đậm)."""
    return ID_RE.sub(lambda m: m.group()[:4] + "x" * (len(m.group()) - 6) + m.group()[-2:], str(text))


def _nums(text):
    return {n.lstrip("0") or "0" for n in verifier.numbers_in(str(text))}


def status_of(chunk):
    meta = chunk.get("meta") or {}
    return "can_xac_minh" if meta.get("cstt") or meta.get("ocr") else "ok"


def candidates(chunks):
    return [{"ma_doan": c["id"], "nguon": c["locator"], "ngay": [fmt(d) for d in dates_in(c["text"])],
             "so_van_ban": so_van_ban(c["text"]), "doan": c["text"]} for c in chunks]


def _quoted(by_id, errs, where, p):
    """Đoạn ma_doan có thật và câu trích nằm trong đoạn đó -> (chunk, quote); không thì ghi lỗi."""
    c = by_id.get(p.get("ma_doan"))
    if c is None:
        errs.append(f"{where}: ma_doan {p.get('ma_doan')!r} không có trong danh sách đoạn (biên bản: chỉ dùng ma_doan do lệnh ghi_chep in ra)")
        return None
    q = str(p.get("quote") or "").strip()
    why = verifier.quote_ok(q, c["text"])
    if why:
        errs.append(f"{where}: {why} (ma_doan {c['id']})")
        return None
    return c, q


# Chữ viết hoa được phép thêm khi viết lại ghi chép thành văn biên bản (chức danh, cơ quan); tên người, địa danh thì không.
TITLE_WORDS = {"ông", "bà", "anh", "chị", "phó", "chủ", "tịch", "công", "chức", "địa", "chính", "xây", "dựng", "văn",
               "phòng", "ubnd", "hđnd", "ủy", "ban", "nhân", "dân", "xã", "thôn", "trưởng", "tổ", "cán", "bộ", "đảng",
               "ủy", "bí", "thư", "mặt", "trận", "tư", "pháp", "hộ", "tịch", "công", "an", "đại", "lai"}
CAP_RE = re.compile(r"(?<![.!?:;]\s)(?<!^)\b([A-ZÀ-Ỹ][\wÀ-ỹ]*)")


def new_names(text, quote):
    """Tên riêng (chữ viết hoa giữa câu) trong lời LLM viết mà câu trích không có: dấu hiệu lấy thông tin từ chỗ khác."""
    q = quote.lower()
    return sorted({w for w in CAP_RE.findall(text) if w[0].isupper() and not w.isupper() and w.lower() not in TITLE_WORDS and w.lower() not in q})


def _text_ok(errs, where, field, text, quote, hint="", source=None, names=False):
    """Lời LLM viết: không rỗng, không có số không nằm trong câu trích, không có lời đánh giá mà nguồn không có.
    names=True (biên bản): không thêm tên người, địa danh mà câu trích không có."""
    if not text:
        errs.append(f"{where}: thiếu {field}")
        return False
    nn = new_names(text, quote if source is None else source) if names else []
    if nn:
        errs.append(f"{where}: {field} có tên không có trong dòng nguồn ({', '.join(nn)}). Chỉ dùng chữ trong ghi chép; "
                    "Công dân, Địa chỉ ghi chép không ghi đủ thì BỎ HẲN mục đó khỏi 'muc' (không ghi chữ giữ chỗ), code lấy từ hồ sơ.")
        return False
    extra = _nums(text) - _nums(quote)
    if extra:
        errs.append(f"{where}: {field} có số/ngày không có trong câu trích ({', '.join(sorted(extra))}). {hint}".strip())
        return False
    op = verifier.opinions(text, quote if source is None else source, OPINION_BB_RE)
    if op:
        errs.append(f"{where}: {field} có lời đánh giá mà ghi chép/hồ sơ không có ({', '.join(op)}). Chỉ ghi điều đã nói.")
        return False
    return True


def build(chunks, picks):
    """picks: {"ho_so": [{truong, ma_doan, quote}], "su_kien": [{loai, ma_doan, quote, mo_ta, ngay?}],
    "van_de": [{ma_doan, quote, mo_ta}]} -> state. Có lỗi thì ValueError(danh sách lỗi), không lưu gì."""
    by_id = {c["id"]: c for c in chunks}
    errs = []

    def check(where, p, desc):
        r = _quoted(by_id, errs, where, p)
        if not r:
            return None
        c, q = r
        m = str(p.get("mo_ta") or "").strip()
        if desc and not _text_ok(errs, where, "mo_ta", m, q,
                                 "Không ghi ngày, số văn bản vào mo_ta: code tự đọc từ câu trích."):
            return None
        return c, q, m

    ho_so = {}
    for i, p in enumerate(picks.get("ho_so") or []):
        t, where = p.get("truong"), f"ho_so[{i}]"
        if t not in TRUONG:
            errs.append(f"{where}: truong phải là một trong {', '.join(TRUONG)}")
            continue
        if t in ho_so:
            errs.append(f"{where}: trường {t} đã chọn ở mục trước")
            continue
        r = check(where, p, False)
        if not r:
            continue
        c, q, _ = r
        val = q
        if t == "loai_don":
            val = next((k for k in LOAI_DON if k in q.lower()), None)
            if not val:
                errs.append(f"{where}: câu trích không có chữ {', '.join(LOAI_DON)}")
                continue
        ho_so[t] = {"truong": t, "gia_tri": val, "quote": q, "chunk_id": c["id"], "nguon": c["locator"],
                    "status": status_of(c), "note": ""}
    rows_hs = []
    for n, (t, ten) in enumerate(TRUONG.items(), 1):
        r = ho_so.get(t) or {"truong": t, "gia_tri": "Chưa có", "quote": None, "chunk_id": None, "nguon": "",
                             "status": "chua_co", "note": "Không tìm thấy trong hồ sơ"}
        rows_hs.append({"id": f"H{n}", "ten": ten, **r})

    events, seen = [], set()
    for i, p in enumerate(picks.get("su_kien") or []):
        where, loai = f"su_kien[{i}]", p.get("loai") or "khac"
        if loai not in LOAI_SU_KIEN:
            errs.append(f"{where}: loai phải là một trong {', '.join(LOAI_SU_KIEN)}")
            continue
        r = check(where, p, True)
        if not r:
            continue
        c, q, m = r
        kw = LOAI_KW.get(loai)
        if kw and not kw.search(m) and not kw.search(q):
            errs.append(f"{where}: loai '{loai}' nhưng mo_ta/câu trích không nói về {LOAI_TEN[loai]}. "
                        "Sự việc khác (xây tường, đo đạc, hòa giải...) dùng loai 'khac'.")
            continue
        if loai in ("thu_ly", "tra_loi") and not so_van_ban(q):
            # Ngày thụ lý/trả lời là ngày ban hành văn bản: câu "ngày 05/8 nhận được đơn" trong thông báo thụ lý là ngày khác.
            errs.append(f"{where}: loai '{loai}' phải trích dòng có số và ngày ban hành văn bản "
                        "(vd 'Số: 45/TB-UBND, Đại Lai, ngày 12 tháng 8 năm 2026'). Văn bản không có số: dùng loai 'khac'.")
            continue
        ds = list(dict.fromkeys(dates_in(q)))
        if p.get("ngay"):
            want = dates_in(str(p["ngay"]))
            if len(want) != 1 or want[0] not in ds:
                errs.append(f"{where}: ngay {p['ngay']!r} không nằm trong câu trích (ngày trong câu: {', '.join(map(fmt, ds)) or 'không có'})")
                continue
            d = want[0]
        elif len(ds) == 1:
            d = ds[0]
        elif not ds:
            errs.append(f"{where}: câu trích không có ngày; trích cả phần ghi ngày của sự kiện")
            continue
        else:
            errs.append(f"{where}: câu trích có nhiều ngày ({', '.join(map(fmt, ds))}); thêm \"ngay\" là ngày của sự kiện")
            continue
        if (d, c["id"], loai) in seen:
            continue
        seen.add((d, c["id"], loai))
        events.append({"ngay": fmt(d), "loai": loai, "mo_ta": m, "so_vb": ", ".join(so_van_ban(q)), "quote": q,
                       "chunk_id": c["id"], "nguon": c["locator"], "status": status_of(c), "note": ""})
    events.sort(key=lambda e: to_date(e["ngay"]))
    for n, e in enumerate(events, 1):
        e["id"] = f"S{n}"

    van_de = []
    for i, p in enumerate(picks.get("van_de") or []):
        r = check(f"van_de[{i}]", p, True)
        if r:
            c, q, m = r
            van_de.append({"gia_tri": m, "quote": q, "chunk_id": c["id"], "nguon": c["locator"], "status": "can_xac_minh",
                           "note": "Trợ lý nêu từ câu trích; cán bộ xem nguồn"})
    if errs:
        raise ValueError(errs)
    return {"ho_so": rows_hs, "su_kien": events, "van_de": van_de}


def _issue(text, evs, note):
    # Câu trích = câu trích của các sự kiện code dùng để tính, để "nguồn dòng V.." có cái để chép nguyên văn.
    quote = " | ".join(dict.fromkeys(f'{e["nguon"]}: «{e["quote"]}»' for e in evs))
    return {"gia_tri": text, "quote": quote, "chunk_id": None, "nguon": "; ".join(dict.fromkeys(e["nguon"] for e in evs)),
            "status": "can_xac_minh", "note": note}


def code_issues(state):
    """Vấn đề code tự tính từ dòng thời gian: gửi đơn nhiều lần, có thể quá hạn, đơn chưa thấy trả lời."""
    loai = next((r["gia_tri"] for r in state["ho_so"] if r["truong"] == "loai_don" and r["status"] != "chua_co"), None)
    han = HAN_GIAI_QUYET.get(loai)
    ev = sorted(state["su_kien"], key=lambda e: to_date(e["ngay"]))
    dons = [e for e in ev if e["loai"] == "don"]
    tinh = "Code đếm từ dòng thời gian"
    out = []
    if len(dons) >= 2:
        out.append(_issue(f"Công dân đã gửi {len(dons)} đơn (ngày {', '.join(e['ngay'] for e in dons)})", dons, tinh))
    for k, d in enumerate(dons):
        stop = to_date(dons[k + 1]["ngay"]) if k + 1 < len(dons) else None
        win = [e for e in ev if to_date(e["ngay"]) >= to_date(d["ngay"]) and (stop is None or to_date(e["ngay"]) < stop)]
        start = next((e for e in win if e["loai"] == "thu_ly"), d)
        end = next((e for e in win if e["loai"] == "tra_loi" and to_date(e["ngay"]) >= to_date(start["ngay"])), None)
        if end is None:
            out.append(_issue(f"Đơn ngày {d['ngay']} chưa thấy văn bản trả lời hoặc giải quyết trong hồ sơ", [d], tinh))
            continue
        days = (to_date(end["ngay"]) - to_date(start["ngay"])).days
        tu = "thụ lý" if start is not d else "nhận đơn"
        if han is None:
            out.append(_issue(f"Từ {tu} ngày {start['ngay']} đến trả lời ngày {end['ngay']}: {days} ngày", [start, end],
                              "Chưa có quy tắc thời hạn (thiếu Loại đơn)"))
        elif days > han:
            out.append(_issue(f"Có thể quá hạn: từ {tu} ngày {start['ngay']} đến trả lời ngày {end['ngay']} là {days} ngày, "
                              f"hạn {han} ngày", [start, end], RULE_NOTE))
    return out


def view(state):
    """Ba bảng để in và xuất. Vấn đề: code tính trước, trợ lý nêu sau; mã V1.. đánh lại mỗi lần."""
    vd = code_issues(state) + state["van_de"]
    for n, r in enumerate(vd, 1):
        r["id"] = f"V{n}"
    return {"ho_so": state["ho_so"], "su_kien": sorted(state["su_kien"], key=lambda e: to_date(e["ngay"])), "van_de": vd}


def find_row(state, dong):
    for r in state["ho_so"] + state["su_kien"]:
        if r["id"].lower() == str(dong).strip().lower():
            return r
    raise KeyError(dong)


def apply_edit(state, dong, value, loi_can_bo):
    """Cán bộ sửa một dòng Hồ sơ (H..) hoặc ngày của một sự kiện (S..). Giá trị phải có nguyên văn trong lời cán bộ."""
    norm = lambda s: re.sub(r"\s+", " ", str(s)).strip().lower()
    r = find_row(state, dong)
    if not norm(value) or norm(value) not in norm(loi_can_bo):
        raise ValueError(f"--loi-can-bo phải là nguyên văn câu người dùng có chứa {value!r}. Trợ lý KHÔNG tự sửa.")
    if r["id"].startswith("S"):
        ds = dates_in(value)
        if len(ds) != 1:
            raise ValueError("Sự kiện chỉ sửa ngày: --value dạng dd/mm/yyyy.")
        r["ngay"] = fmt(ds[0])
    else:
        if r["truong"] == "loai_don" and norm(value) not in LOAI_DON:
            raise ValueError(f"Loại đơn phải là một trong {', '.join(LOAI_DON)}.")
        r["gia_tri"] = norm(value) if r["truong"] == "loai_don" else value.strip()
    r["status"] = "da_sua"
    r["note"] = f"Cán bộ đã sửa theo: «{loi_can_bo.strip()[:120]}»."
    return state


def stamp(v):
    key = [[r["id"], r.get("gia_tri"), r.get("ngay"), r.get("mo_ta"), r["nguon"], r["status"]]
           for k in ("ho_so", "su_kien", "van_de") for r in v[k]]
    code = hashlib.sha256(json.dumps(key, ensure_ascii=False).encode()).hexdigest()[:8].upper()
    return f"Dấu KN3: {code} · {len(v['su_kien'])} sự kiện · {len(v['van_de'])} vấn đề"


# ---- Giai đoạn 2: sau buổi tiếp (biên bản, việc sau tiếp) ----

def read_notes(text, name="Ghi chép"):
    """Ghi chép cán bộ (nguyên văn) -> chunk mỗi dòng không rỗng."""
    lines = [s.strip() for s in str(text).splitlines() if s.strip()]
    return [{"locator": f"{name} · dòng {n}", "kind": "para", "text": s, "meta": {"file": name, "ghi_chep": True}}
            for n, s in enumerate(lines, 1)]


def _src_status(c):
    return "ghi_chep" if (c.get("meta") or {}).get("ghi_chep") else status_of(c)


def build_bien_ban(chunks, picks, state=None):
    """picks: {"muc": [{truong, ma_doan, quote, noi_dung}], "viec_sau_tiep": [{ma_doan, quote, viec, nguoi, han?}]}.
    state: kết quả giai đoạn 1 (nếu có) để lấy Công dân, Địa chỉ khi ghi chép không ghi. Lỗi -> ValueError(list)."""
    # Biên bản chỉ trích từ ghi chép buổi tiếp, không trích hồ sơ cũ.
    by_id = {c["id"]: c for c in chunks if (c.get("meta") or {}).get("ghi_chep")}
    if not by_id:
        raise ValueError(["Chưa nạp ghi chép buổi tiếp. Ghi NGUYÊN VĂN ghi chép của cán bộ vào ghi_chep.txt rồi chạy lệnh "
                          "ghi_chep --file ghi_chep.txt TRƯỚC; dùng ma_doan do lệnh đó in ra."])
    errs, muc = [], {}
    for i, p in enumerate(picks.get("muc") or []):
        t, where = p.get("truong"), f"muc[{i}]"
        if t not in MUC_BB:
            errs.append(f"{where}: truong phải là một trong {', '.join(MUC_BB)}")
            continue
        if t in muc:
            errs.append(f"{where}: mục {t} đã có ở trên; gộp vào một mục (quote dài hơn hoặc nhiều câu trong cùng dòng)")
            continue
        nd = str(p.get("noi_dung") or "").strip()
        if not nd and t in ("cong_dan", "dia_chi"):
            continue  # trợ lý để trống = bỏ mục: code lấy từ hồ sơ hoặc ghi "[Cần bổ sung]"
        if "[" in nd or "]" in nd:
            errs.append(f"{where}: noi_dung không được có chữ trong ngoặc vuông ({nd[:40]}). Ghi chép không có thông tin "
                        "này thì BỎ HẲN mục này khỏi \"muc\"; code tự ghi \"[Cần bổ sung]\" hoặc lấy từ hồ sơ.")
            continue
        r = _quoted(by_id, errs, where, p)
        if not r:
            continue
        c, q = r
        if not _text_ok(errs, where, "noi_dung", nd, q, source=c["text"], names=True):
            continue
        if t == "thoi_gian" and not dates_in(q):
            errs.append(f"{where}: câu trích Thời gian không có ngày; trích cả phần ghi ngày")
            continue
        muc[t] = {"truong": t, "gia_tri": nd, "quote": q, "chunk_id": c["id"], "nguon": c["locator"],
                  "status": _src_status(c), "note": ""}
    if state:  # công dân, địa chỉ lấy từ hồ sơ giai đoạn 1 nếu ghi chép không có
        for t, hs in (("cong_dan", "nguoi_dung_don"), ("dia_chi", "dia_chi")):
            h = next((r for r in state["ho_so"] if r["truong"] == hs and r["status"] != "chua_co"), None)
            if t not in muc and h:
                muc[t] = {**{k: h[k] for k in ("gia_tri", "quote", "chunk_id", "nguon", "status")}, "truong": t,
                          "note": "Lấy từ hồ sơ (giai đoạn chuẩn bị)"}
    rows = []
    for n, (t, ten) in enumerate(MUC_BB.items(), 1):
        r = muc.get(t) or {"truong": t, "gia_tri": f"[Cần bổ sung: {ten}]", "quote": None, "chunk_id": None,
                           "nguon": "", "status": "chua_co", "note": "Ghi chép không có"}
        rows.append({"id": f"B{n}", "ten": ten, **r})

    viec = []
    for i, p in enumerate(picks.get("viec_sau_tiep") or []):
        where = f"viec_sau_tiep[{i}]"
        r = _quoted(by_id, errs, where, p)
        if not r:
            continue
        c, q = r
        v, ng = str(p.get("viec") or "").strip(), str(p.get("nguoi") or "").strip()
        if not _text_ok(errs, where, "viec", v, q, source=c["text"], names=True) or (ng and not _text_ok(errs, where, "nguoi", ng, q, source=c["text"], names=True)):
            continue
        ds = list(dict.fromkeys(dates_in(q)))
        han = None
        if p.get("han"):
            want = dates_in(str(p["han"]))
            if len(want) != 1 or want[0] not in ds:
                errs.append(f"{where}: han {p['han']!r} không nằm trong câu trích (ngày trong câu: {', '.join(map(fmt, ds)) or 'không có'})")
                continue
            han = want[0]
        elif len(ds) == 1:
            han = ds[0]
        elif len(ds) > 1:
            errs.append(f"{where}: câu trích có nhiều ngày ({', '.join(map(fmt, ds))}); thêm \"han\" là hạn của việc này")
            continue
        viec.append({"id": f"C{len(viec) + 1}", "viec": v, "nguoi": ng or "Chưa có", "han": fmt(han) if han else "Chưa có",
                     "quote": q, "chunk_id": c["id"], "nguon": c["locator"], "status": _src_status(c),
                     "note": "" if han and ng else "Ghi chép chưa ghi " + " và ".join(x for x, ok in (("người thực hiện", ng), ("hạn", han)) if not ok)})
    if errs:
        raise ValueError(errs)
    return {"muc": rows, "viec": viec}


def stamp_bien_ban(bb):
    key = [[r["id"], r.get("gia_tri"), r.get("viec"), r.get("nguoi"), r.get("han"), r["nguon"], r["status"]]
           for r in bb["muc"] + bb["viec"]]
    code = hashlib.sha256(json.dumps(key, ensure_ascii=False).encode()).hexdigest()[:8].upper()
    return f"Dấu KN3: {code} · biên bản {sum(r['status'] != 'chua_co' for r in bb['muc'])}/{len(bb['muc'])} mục · {len(bb['viec'])} việc sau tiếp"
