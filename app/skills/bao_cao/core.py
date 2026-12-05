"""Lõi xác định của KN1: không gọi LLM, không đụng DB. Dùng chung cho app và gói skill."""
import re
from pathlib import Path

from ... import verifier
from . import math_verifier as mv
from .candidates import filter_candidates, prev_period
from .rules import BY_MA

HERE = Path(__file__).parent
OUTLINE_RE = re.compile(r"de[_ ]?cuong|đề[_ ]?cương", re.I)
OCR_NOTE = "Số đọc từ bản scan bằng mô hình AI, cần đối chiếu bản gốc."
NO_RULE_NOTE = "Chưa có quy tắc: cán bộ xác nhận nguồn, đơn vị và cách tính."
NO_RULE_EMPTY = "Chưa có quy tắc và không tìm thấy số liệu phù hợp; nếu là chỉ tiêu định tính, cán bộ tự viết nội dung."


def outline_text(chunks):
    text = [c["text"] for c in chunks if OUTLINE_RE.search(c["meta"].get("file", ""))]
    if not text:
        raise ValueError("Không tìm thấy tệp đề cương (tên tệp cần chứa 'De_cuong').")
    return "\n".join(text)


def expand(targets):
    """Thêm chỉ tiêu phụ cần cho phép tính tỷ lệ."""
    need = {t.ma for t in targets if t.ma in BY_MA}
    for ma in list(need):
        r = BY_MA[ma]
        if r["cach_tinh"] == "ty_le":
            need |= {r["tu_so"], r["mau_so"]}
    return need


def adhoc_rules(targets):
    """Chỉ tiêu trong đề cương chưa có quy tắc: vẫn tìm theo tên gốc, nhưng không tính toán."""
    return {f"moi_{i}": {"ma": f"moi_{i}", "ten": t.ten_goc, "dong_nghia": [], "bo_phan": "", "don_vi": "",
                         "cach_tinh": "lay_1_gia_tri", "adhoc": True}
            for i, t in enumerate(targets, 1) if t.ma not in BY_MA}


def plan(targets, chunks, thang):
    """Tạo yêu cầu chọn nguồn. Chỉ tiêu tỷ lệ kỳ này do code tính nên không cần chọn ô."""
    rules = {**BY_MA, **adhoc_rules(targets)}
    reqs, cands = [], {}
    prev = prev_period(thang)
    parts = set()  # chỉ tiêu phụ cần cả kỳ trước để tính tỷ lệ
    for ma in sorted(expand(targets), key=lambda m: (rules[m]["cach_tinh"] != "ty_le", m)) + [k for k in rules if k not in BY_MA]:
        rule = rules[ma]
        for ky, month in (("nay", thang), ("truoc", prev)):
            if rule["cach_tinh"] == "ty_le" and ky == "nay":
                continue
            if rule.get("an") and ky == "truoc" and ma not in parts:
                continue
            found = filter_candidates(rule, chunks, month)
            if rule["cach_tinh"] == "ty_le":
                # Chỉ nhận số ghi rõ là tỷ lệ; không có thì code tự tính kỳ trước từ tử số/mẫu số.
                found = [c for c in found if _is_pct(c)]
                if not found:
                    parts |= {rule["tu_so"], rule["mau_so"]}
            cands[(ma, ky)] = {c["locator"]: c for c in found}
            if found:
                reqs.append({"ma": ma, "ky": ky, "chi_tieu": rule["ten"], "don_vi": rule["don_vi"] or "chưa xác định",
                             "thang": month, "co_quy_tac": not rule.get("adhoc"),
                             "ung_vien": [{"ma_o": c["locator"], "loai": c["kind"], "noi_dung": c["text"]} for c in found]})
    return reqs, cands


def _is_pct(c):
    if c["kind"] != "cell":
        return "%" in c["text"] or "phần trăm" in c["text"].lower()
    m = c["meta"]
    return "%" in f'{m.get("raw", "")}{m.get("unit", "")}{m.get("col_label", "")}{m.get("row_label", "")}'


def validate_picks(picks, cands):
    """Trả về danh sách lỗi: chọn ngoài ứng viên, câu trích hoặc giá trị không khớp nguồn."""
    errors = []
    for c in picks:
        if c.ma_o is None:
            continue
        chunk = cands.get((c.ma, c.ky), {}).get(c.ma_o)
        if chunk is None:
            errors.append(f"{c.ma}/{c.ky}: ma_o '{c.ma_o}' không nằm trong danh sách ứng viên")
        elif chunk["kind"] != "cell":
            reason = verifier.quote_ok(c.quote or "", chunk["text"])
            if reason:
                errors.append(f"{c.ma}/{c.ky}: {reason}")
            elif not c.gia_tri or not verifier.value_in_quote(c.gia_tri, c.quote):
                errors.append(f"{c.ma}/{c.ky}: gia_tri phải xuất hiện đúng trong quote")
    return errors


def _resolve(pick, cands):
    """Từ lựa chọn của LLM, code lấy số thật và nguồn. Trả (số, chunk, quote)."""
    if pick is None or pick.ma_o is None:
        return None, None, None
    chunk = cands.get(pick.ma_o)
    if chunk is None:
        return None, None, None
    if chunk["kind"] == "cell":
        return mv.parse_vn_number(chunk["meta"]["raw"]), chunk, None
    if verifier.quote_ok(pick.quote or "", chunk["text"]) or not verifier.value_in_quote(pick.gia_tri or "", pick.quote):
        return None, None, None
    return mv.parse_vn_number(pick.gia_tri), chunk, pick.quote


def _conflict(value, chunk, cands):
    """Có ô khác cùng tên hàng nhưng số khác thì không được tự coi là đúng."""
    if chunk is None or chunk["kind"] != "cell":
        return False
    # Cột khác của CÙNG một hàng (Dự toán, Lũy kế...) là đại lượng khác, không phải nguồn mâu thuẫn.
    row = lambda c: re.sub(r"!([A-Z]+)(\d+)$", r"!\2", re.sub(r", Cột \d+", "", c["locator"]))
    for other in cands.values():
        if other["kind"] == "cell" and other is not chunk and other["meta"]["row_label"] == chunk["meta"]["row_label"] \
                and row(other) != row(chunk):
            if mv.parse_vn_number(other["meta"]["raw"]) != value:
                return True
    return False


def _has_explanation(chunk):
    return bool(chunk and re.search(r"nguyên nhân|lý do", chunk["text"], re.I))


def _adhoc_item(key, ten, pick_map, get):
    """Chỉ tiêu chưa có quy tắc: chép nguyên giá trị và đơn vị từ nguồn, không tính, luôn cần xác minh."""
    def show(ky):
        value, chunk, quote = get(key, ky)
        if chunk is None:
            return None, None, None, ""
        if chunk["kind"] == "cell":
            # Ô ghi chữ ('trên 99%') thì chép nguyên văn, không để mất 'trên'.
            shown = mv.fmt_vn(value) if value is not None else str(chunk["meta"]["raw"]).strip()
            return shown, chunk, None, chunk["meta"].get("unit", "")
        raw = pick_map[(key, ky)].gia_tri.strip()
        return raw, chunk, quote, verifier.unit_after(raw, quote)

    now, chunk, quote, unit = show("nay")
    prev = show("truoc")[0]
    return {"kind": "chi_tieu", "status": "can_xac_minh", "note": NO_RULE_NOTE if chunk else NO_RULE_EMPTY,
            "quote": quote, "chunk_id": chunk["id"] if chunk else None,
            "data": {"ma": key, "ten": ten, "don_vi": unit, "ky_truoc": prev or "—", "ky_nay": now or "Chưa có",
                     "gia_tri": None, "gia_tri_truoc": None, "so_sanh": "—",
                     "nguon": chunk["locator"] if chunk else "Chưa có quy tắc"}}


def build_items(targets, picks, cands_by_key, files):
    """Tạo dòng bảng tổng hợp. Toàn bộ quyết định số liệu và cờ nằm ở đây."""
    pick_map = {(p.ma, p.ky): p for p in picks}
    scanned = ", ".join(f["name"] for f in files)
    get = lambda ma, ky: _resolve(pick_map.get((ma, ky)), cands_by_key.get((ma, ky), {}))
    items = []
    for i, t in enumerate(targets, 1):
        rule = BY_MA.get(t.ma)
        if rule is None:
            items.append(_adhoc_item(f"moi_{i}", t.ten_goc, pick_map, get))
            continue
        if rule.get("an"):
            continue
        is_pct = rule["don_vi"] == "%"
        prev, _, _ = get(rule["ma"], "truoc")
        if rule["cach_tinh"] == "ty_le" and prev is None:
            prev = mv.ty_le(get(rule["tu_so"], "truoc")[0], get(rule["mau_so"], "truoc")[0])
        note, status, chunk, quote, nguon = None, "ok", None, None, None
        if rule["cach_tinh"] == "ty_le":
            tu, tu_chunk, _ = get(rule["tu_so"], "nay")
            mau, mau_chunk, _ = get(rule["mau_so"], "nay")
            now = mv.ty_le(tu, mau)
            chunk = tu_chunk
            if now is not None:
                nguon = f"Tính {mv.fmt_vn(tu)}/{mv.fmt_vn(mau)} · {tu_chunk['locator']}; {mau_chunk['locator']}"
        else:
            now, chunk, quote = get(rule["ma"], "nay")
            if now is not None:
                nguon = chunk["locator"]
            if _conflict(now, chunk, cands_by_key.get((rule["ma"], "nay"), {})):
                status, note = "can_xac_minh", "Có nguồn khác cùng tên chỉ tiêu nhưng số khác nhau."
        raw = pick_map[(rule["ma"], "nay")].gia_tri if quote else None
        if now is None:
            status, note = "chua_co", f"Không tìm thấy số liệu trong các tệp đã tải: {scanned}."
        elif quote and not verifier.unit_follows(raw, rule["don_vi"], quote):
            status = "can_xac_minh"
            note = f"Đơn vị trong câu trích không khớp đơn vị của chỉ tiêu ({rule['don_vi']}); có thể lấy nhầm đại lượng."
        elif mv.tang_bat_thuong(now, prev, rule.get("nguong_tang")) and not _has_explanation(chunk):
            status = "can_xac_minh"
            note = f"Tăng từ {mv.fmt_vn(prev)} lên {mv.fmt_vn(now)}, tài liệu nguồn chưa nêu nguyên nhân."
        elif status == "ok" and quote and verifier.is_approx(raw, quote):
            status, note = "can_xac_minh", "Nguồn ghi số ước lượng hoặc theo ngưỡng (ước, trên, khoảng...), không phải số chính xác."
        elif status == "ok" and chunk["meta"].get("ocr"):
            status, note = "can_xac_minh", OCR_NOTE
        fmt = lambda v: "—" if v is None else mv.fmt_vn(v) + ("%" if is_pct else "")
        items.append({
            "kind": "chi_tieu", "status": status, "note": note, "quote": quote,
            "chunk_id": chunk["id"] if chunk else None,
            "data": {"ma": rule["ma"], "ten": t.ten_goc or rule["ten"], "don_vi": rule["don_vi"],
                     "ky_truoc": fmt(prev), "ky_nay": "Chưa có" if now is None else fmt(now),
                     "gia_tri": now, "gia_tri_truoc": prev,
                     "so_sanh": mv.so_ky_truoc(now, prev, is_pct),
                     "nguon": nguon or "Thiếu dữ liệu"},
        })
    return check_sums(items)


def check_sums(items):
    """Biểu có mục con (43 = 43.1 + 43.2): đủ số mà tổng không khớp thì không được coi là đúng."""
    by = {i["data"]["ma"]: i for i in items}
    for it in items:
        kids = [by[k] for k in BY_MA.get(it["data"]["ma"], {}).get("con", []) if k in by]
        if not kids or it["data"]["gia_tri"] is None or any(k["data"]["gia_tri"] is None for k in kids):
            continue
        total = sum(k["data"]["gia_tri"] for k in kids)
        if abs(total - it["data"]["gia_tri"]) > 1e-9:
            ms = lambda i: BY_MA[i["data"]["ma"]].get("ms") or i["data"]["ma"]
            note = (f"MS {ms(it)} = {mv.fmt_vn(it['data']['gia_tri'])} nhưng tổng các mục con "
                    f"({' + '.join(ms(k) for k in kids)}) = {mv.fmt_vn(total)}: số liệu nguồn không khớp nhau.")
            for x in [it, *kids]:
                x["status"] = "can_xac_minh" if x["status"] == "ok" else x["status"]
                x["note"] = " ".join(filter(None, [x["note"], note]))
    return items


def allowed_numbers(items):
    allowed = set()
    for it in items:
        for key in ("ky_nay", "ky_truoc", "so_sanh", "ten"):  # 'ten': số trong tên chỉ tiêu, ví dụ 'NVQS 2027'
            allowed |= verifier.numbers_in(str(it["data"].get(key, "")))
    return allowed


def draft_unknown_numbers(muc, items):
    """Số trong bản nháp mà không có trong bảng đã kiểm."""
    allowed = allowed_numbers(items)
    return sorted({n for m in muc for n in verifier.unknown_numbers(m["noi_dung"], allowed)})


def number_context(muc, n):
    """Câu chứa số n trong bản nháp, để thông báo lỗi chỉ đúng chỗ cần sửa."""
    for m in muc:
        for sent in re.split(r"(?<=[.;!?])\s+|\n+", m["noi_dung"]):
            if re.search(rf"(?<![\d.,]){re.escape(n)}(?![\d]|[.,]\d)", sent):
                return sent.strip()[:100]
    return ""


_STOP = {"số", "các", "của", "trong", "tháng", "xã", "được", "tại", "và", "đã", "đang", "cho", "theo", "trên", "địa", "bàn"}
HEDGE_RE = re.compile(r"(?i)\s*(trên|dưới|khoảng|ước|hơn|gần|xấp xỉ)\s+\d")
_DIR_RE = re.compile(r"(?i)\b(tăng|giảm)\s+(?:thêm\s+|là\s+)?(\d+(?:[.,]\d+)*)")


def _words(s):
    return {w for w in re.findall(r"\w+", s.lower()) if not w.isdigit() and w not in _STOP}


def draft_opinions(muc, source_text):
    """Cụm đánh giá trong bản nháp mà tài liệu nguồn không có."""
    return verifier.opinions(" ".join(m["tieu_de"] + " " + m["noi_dung"] for m in muc), source_text)


def draft_misplaced(muc, items):
    """Số đúng bảng nhưng đặt sai chỗ: không cùng câu với tên chỉ tiêu nào có số đó, ghi tăng/giảm ngược dấu,
    hoặc nêu số 'Cần xác minh' mà không gắn [Cần xác minh]."""
    rows = [(i["data"], {k: verifier.numbers_in(str(i["data"].get(k) or "")) for k in ("ky_nay", "ky_truoc", "so_sanh")}, i["status"])
            for i in items]
    errs = []
    for m in muc:
        for sent in re.split(r"(?<=[.;!?])\s+|\n+", m["noi_dung"]):
            words = _words(sent)
            named = [(d, nums) for d, nums, _ in rows
                     if (w := _words(d["ten"])) and len(w & words) >= max(1, (len(w) + 1) // 2)]
            found = verifier.unknown_numbers(sent, set())  # mọi số liệu trong câu (đã bỏ ngày tháng)
            for n in found:
                if any(n in nums[k] for d, nums, _ in rows for k in nums) and not any(n in s for _, nums in named for s in nums.values()):
                    errs.append(f"'{n}' trong câu \"{sent.strip()[:80]}\" không phải số của chỉ tiêu nào được nêu tên trong câu")
            if "[Cần xác minh]" not in sent:
                unsure = [d["ten"] for d, nums, st in rows if st == "can_xac_minh" and (d, nums) in named
                          and any(n in s for n in found for s in nums.values())]
                errs += [f"câu nêu số của '{t}' (Cần xác minh) thiếu nhãn [Cần xác minh]" for t in unsure]
            for d, nums in named:  # ô bảng ghi 'trên 99%': câu phải giữ chữ 'trên', không biến số ước lượng thành số chính xác
                for k in ("ky_nay", "ky_truoc"):
                    h = HEDGE_RE.match(str(d.get(k) or ""))
                    for n in nums[k] & set(found) if h else ():
                        if not re.search(rf"(?i){h.group(1)}\s+(?:đạt\s+)?{re.escape(n)}(?!\d)", sent):
                            errs.append(f"bảng ghi '{d[k]}' cho '{d['ten']}', câu \"{sent.strip()[:80]}\" phải giữ chữ '{h.group(1)}'")
            for word, n in _DIR_RE.findall(sent):
                signs = {str(d["so_sanh"]).strip()[:1] for d, nums in named if n in nums["so_sanh"]}
                if signs and ("+" if word.lower() == "tăng" else "-") not in signs:
                    errs.append(f"\"{word} {n}\" ngược chiều cột So sánh trong bảng")
    return errs


def apply_edit(data, value, ky="nay"):
    """Cán bộ sửa giá trị một kỳ; cột so sánh do code tính lại (chỉ dòng có quy tắc)."""
    col, num = ("ky_nay", "gia_tri") if ky == "nay" else ("ky_truoc", "gia_tri_truoc")
    d = {**data, col: value, num: mv.parse_vn_number(value),
         "nguon": f"{data.get('nguon') or ''} · {'kỳ này' if ky == 'nay' else 'kỳ trước'}: cán bộ nhập".lstrip(" ·")}
    if data.get("ma") in BY_MA:
        d["so_sanh"] = mv.so_ky_truoc(d["gia_tri"], d["gia_tri_truoc"], data.get("don_vi") == "%")
    return d


def bieu_pctn(rows):
    """Thứ tự dòng của Biểu 01/PCTN như bản gốc: ('nhom1', tên) / ('nhom2', tên) / ('ct', MS, dòng).
    Dòng tên nhóm không có MS, ĐVT và không điền số (ghi chú của biểu)."""
    out, last = [], (None, None)
    for r in rows:
        rule = BY_MA.get(r["ma"], {})
        if rule.get("loai") != "pctn":
            continue
        cha, nhom = rule.get("nhom_cha", ""), rule.get("nhom", "")
        if cha != last[0] and cha:
            out.append(("nhom1", cha))
        if nhom != last[1] and nhom and nhom != cha:
            out.append(("nhom2", nhom))
        last = (cha, nhom)
        out.append(("ct", rule.get("ms", ""), {**r, "ten": rule["ten"]}))  # biểu giữ nguyên văn tên tiêu chí
    return out


def export_rows(items):
    return [{**i["data"], "status": i["status"], "note": i["note"], "trich": i.get("trich", ""),
             "bg": "FDEBDC" if i["status"] in ("chua_co", "can_xac_minh") else "FFFFFF"} for i in items]
