#!/usr/bin/env python3
"""KN1 - Tổng hợp báo cáo: các bước xác định (đọc tệp, lọc ứng viên, kiểm nguồn, tính, xuất).

Trợ lý AI chỉ đọc đề cương, chọn nguồn và viết lời; mọi con số do script này đọc và tính.
"""
import argparse
import hashlib
import json
import os
import re
import sys
from pathlib import Path
from types import SimpleNamespace

sys.path.insert(0, str(Path(__file__).resolve().parent))

from app import readers, verifier, word  # noqa: E402
from app.skills.bao_cao import math_verifier as mv  # noqa: E402
from app.skills.bao_cao import bao_cao_docx, core, excel_appendix  # noqa: E402
from app.skills.bao_cao.rules import BY_MA, CHI_TIEU, PCTN  # noqa: E402
from app.skills.bao_cao.candidates import is_year, period_col_re, period_label, prev_period  # noqa: E402

WORK = Path(os.environ.get("KN1_WORK_DIR", ".kn1"))
EXTS = (".docx", ".xlsx", ".pdf")
STATUS = {"ok": "Đã đối chiếu", "chua_co": "Chưa có", "can_xac_minh": "Cần xác minh", "da_sua": "Cán bộ đã sửa"}


FULL_CMD = '"$WEKNORA_SKILL_DIR/.venv/bin/python" "$WEKNORA_SKILL_DIR/scripts/kn1.py"'
CMD_NOTE = f"(Trong thông báo này, 'kn1 <lệnh>' nghĩa là gõ đủ: {FULL_CMD} <lệnh>. Không có lệnh 'kn1' trong PATH.)"


def fail(msg, code=1):
    print(f"LỖI: {msg}\n{CMD_NOTE}", file=sys.stderr)
    sys.exit(code)


def load(name):
    path = WORK / name
    if not path.exists():
        fail(f"Thiếu {path}. Hãy chạy các bước trước theo đúng thứ tự.")
    return json.loads(path.read_text(encoding="utf-8"))


def save(name, data):
    WORK.mkdir(parents=True, exist_ok=True)
    (WORK / name).write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")


def read_json_arg(path):
    try:
        return json.loads(Path(path).read_text(encoding="utf-8"))
    except (OSError, ValueError) as e:
        fail(f"Không đọc được JSON {path}: {e}")


def out(data):
    print(json.dumps(data, ensure_ascii=False, indent=1))


def period(targets):
    """Kỳ báo cáo: 'thang' (1-12, báo cáo tháng) hoặc 'nam' (vd. 2026, báo cáo năm như PCTN)."""
    return targets.get("thang") or targets.get("nam")


def is_pctn(targets):
    return str(targets.get("loai") or "").lower() == "pctn"


def check_targets(targets):
    if not isinstance(targets, dict) or not targets.get("ky_bao_cao") or not isinstance(period(targets), int):
        fail("targets cần có ky_bao_cao (chuỗi) và thang (số nguyên, báo cáo tháng) hoặc nam (số nguyên, báo cáo năm).")
    if is_pctn(targets):
        # Biểu 01/PCTN là danh mục cố định của cấp trên: code tự lập danh sách chỉ tiêu, không để trợ lý gõ lại 123 dòng.
        if not targets.get("nam"):
            fail('Báo cáo PCTN cần "nam" (năm báo cáo, vd. 2026 cho kỳ 01/11/2025-31/10/2026).')
        targets["chi_tieu"] = [{"ten_goc": r["ten_day_du"], "ma": r["ma"]} for r in PCTN]
    elif not isinstance(targets.get("chi_tieu"), list):
        fail("targets cần chi_tieu (danh sách).")


def targets_ns(targets):
    return [SimpleNamespace(ten_goc=c["ten_goc"], ma=c.get("ma")) for c in targets["chi_tieu"]]


def short_src(s):
    """'Bao_cao_Nong_nghiep_Thang_10.docx · đoạn 4' -> 'Nong_nghiep · đ.4' để bảng vừa khung chat."""
    s = re.sub(r"Bao_cao_|_Thang_\d+|_Nam_\d{4}|\.(docx|xlsx|pdf)", "", str(s), flags=re.I)
    return re.sub(r"đoạn\s*", "đ.", s)


PCTN_EMPTY = "Chưa có số liệu nguồn: cán bộ bổ sung, hoặc xác nhận 0 (kn1 edit) nếu trong kỳ không phát sinh."


def ms_of(item):
    return BY_MA.get(item["data"]["ma"], {}).get("ms")


def is_pctn_items(items):
    return any(BY_MA.get(i["data"]["ma"], {}).get("loai") == "pctn" for i in items)


def table(items):
    if is_pctn_items(items):
        return table_pctn(items)
    rows = [i["data"] for i in items]
    # Bỏ cột mà mọi dòng đều trống ("—"/rỗng), ví dụ chưa có số kỳ trước.
    cols = [c for c in ("ky_truoc", "so_sanh") if any(str(d.get(c) or "—").strip() not in ("—", "-", "") for d in rows)]
    spec = [("Chỉ tiêu", "ten"), ("Đơn vị", "don_vi"), ("Kỳ trước", "ky_truoc"), ("Kỳ này", "ky_nay"), ("So sánh", "so_sanh")]
    spec = [(h, k) for h, k in spec if k not in ("ky_truoc", "so_sanh") or k in cols]
    # Bảng ngắn để trợ lý chép nguyên văn được; câu trích từng dòng xem bằng `kn1 source --ma <STT>` và trong phụ lục Excel.
    head = ["STT"] + [h for h, _ in spec] + ["Nguồn", "Trạng thái", "Ghi chú"]
    cell = lambda v: str(v if v is not None else "").replace("|", "\\|").replace("\n", " ")
    lines = ["| " + " | ".join(head) + " |", "|" + "---|" * len(head)]
    for n, (i, d) in enumerate(zip(items, rows), 1):
        note = (i["note"] or "").replace(CSTT_NOTE, "").replace(core.NO_RULE_NOTE, "").strip()  # ghi một lần dưới bảng
        r = [n] + [d[k] for _, k in spec] + [short_src(d["nguon"]), STATUS[i["status"]], note]
        lines.append("| " + " | ".join(map(cell, r)) + " |")
    return "\n".join(lines)


def table_pctn(items):
    """Biểu 01/PCTN có 123 dòng, phần lớn xã không phát sinh: chỉ hiện dòng có số hoặc có cờ (MS thay STT); dòng 'Chưa có'
    gom thành danh sách MS. Đủ 123 dòng có trong Biểu 01 khi xuất Excel/Word."""
    cell = lambda v: str(v if v is not None else "").replace("|", "\\|").replace("\n", " ")
    head = ["MS", "Chỉ tiêu", "ĐVT", "Năm trước", "Năm nay", "So sánh", "Nguồn", "Trạng thái", "Ghi chú"]
    lines = ["| " + " | ".join(head) + " |", "|" + "---|" * len(head)]
    empty, zero = [], []
    for i in items:
        d = i["data"]
        if i["status"] == "chua_co" and (i["note"] or "") == PCTN_EMPTY:
            empty.append(ms_of(i) or d["ten"][:30])
            continue
        note = (i["note"] or "").replace(CSTT_NOTE, "").replace(PCTN_EMPTY, "").strip()
        if d["gia_tri"] == 0 and d["gia_tri_truoc"] in (0, None) and not note and i["status"] != "ok" and not i.get("ra_soat", {}).get("nay") == "lech":
            zero.append(ms_of(i) or d["ten"][:30])  # bằng 0 cả hai năm, không cờ nào: gom một dòng cho bảng ngắn
            continue
        r = [ms_of(i) or "—", d["ten"][:90], d["don_vi"], d["ky_truoc"], d["ky_nay"], d["so_sanh"], short_src(d["nguon"]),
             STATUS[i["status"]], note]
        lines.append("| " + " | ".join(map(cell, r)) + " |")
    if zero:
        lines += ["", f"**Bằng 0 cả hai năm theo nguồn ({len(zero)} dòng, MS, Cần xác minh):** " + ", ".join(zero) +
                  ". Xem nguồn từng dòng: hỏi \"nguồn dòng <MS>\"."]
    if empty:
        lines += ["", f"**Chưa có số liệu nguồn ({len(empty)} dòng, MS):** " + ", ".join(empty) + f". {PCTN_EMPTY}"]
    return "\n".join(lines)


def stamp(items):
    """Dấu KN1: mã kiểm tính từ số liệu đã qua code. Bảng tự lập (không qua kn1) không có hoặc không khớp mã này."""
    key = [[i["data"].get(k) for k in ("ma", "ky_nay", "ky_truoc", "so_sanh", "nguon")] + [i["status"]] for i in items]
    code = hashlib.sha256(json.dumps(key, ensure_ascii=False).encode()).hexdigest()[:8].upper()
    # Số đếm trạng thái đi liền mã: trợ lý sửa trạng thái khi chép bảng thì lệch với dòng này.
    count = " · ".join(f"{STATUS[k]} {n}" for k in STATUS if (n := sum(i["status"] == k for i in items)))
    return f"Dấu KN1: {code} · {len(items)} chỉ tiêu ({count})"


BEGIN = "<<<HIEN_THI_NGUYEN_VAN"
END = "HIEN_THI_NGUYEN_VAN>>>"


def final_block(items, muc=None):
    """Khối trình bày cuối cùng: trợ lý chép nguyên văn, không tự dựng lại bảng."""
    count = {k: sum(i["status"] == k for i in items) for k in STATUS}
    parts = ["TRỢ LÝ: trả lời người dùng bằng cách CHÉP NGUYÊN VĂN mọi dòng giữa hai dòng đánh dấu dưới đây (giữ đủ cột Trạng thái, "
             "Ghi chú và dòng Dấu KN1). KHÔNG dựng lại bảng, KHÔNG nhóm, KHÔNG đổi cột, KHÔNG sửa số, KHÔNG đổi chữ ở cột Trạng thái "
             "(chỉ có: Đã đối chiếu, Cần xác minh, Cán bộ đã sửa, Chưa có). "
             "Sau khối KHÔNG viết thêm gì ngoài một câu hỏi theo dòng 'Bước tiếp theo'; KHÔNG viết nhận xét, tăng/giảm, đánh giá. "
             "Nếu cán bộ đính kèm tệp gốc hoặc muốn đối chiếu: chạy kn1 doi_chieu (code tự mở tệp, tự so), KHÔNG tự đọc tệp để so.",
             BEGIN, "### Bảng tổng hợp chỉ tiêu", "", table(items), "",
             "**Tóm tắt trạng thái:** " + " · ".join(f"{STATUS[k]}: {n}" for k, n in count.items() if n) + f" (tổng {len(items)} chỉ tiêu).",
             "GOVEXA không tự điền số còn thiếu. Xem câu trích nguyên văn một dòng: hỏi \"nguồn dòng <STT hoặc MS>\". Phụ lục Excel khi xuất có câu trích mọi dòng."]
    rs = [x for i in items for x in (i.get("ra_soat") or {}).values()]
    if rs:
        parts.append("**Rà soát toàn văn:** " + " · ".join(f"{REVIEW[k]}: {rs.count(k)}" for k in REVIEW if rs.count(k)) + " (số ô).")
        lech = [i["data"]["ten"] for i in items if "lech" in (i.get("ra_soat") or {}).values()]
        if lech:
            parts.append("**CẢNH BÁO:** rà soát lần hai cho số khác ở: " + "; ".join(lech) + ". Xem cột Ghi chú, cán bộ mở tệp gốc kiểm trước khi dùng.")
    dc = [x for i in items for x in (i.get("doi_chieu") or {}).values()]
    if dc:
        parts.append("**Đối chiếu tệp gốc:** " + " · ".join(f"{DC[k]}: {dc.count(k)}" for k in DC if dc.count(k)) + " (số ô).")
    if any(core.NO_RULE_NOTE in (i["note"] or "") for i in items):
        parts.append(f"**Chỉ tiêu chưa có quy tắc** (cột Đơn vị trống hoặc So sánh '—'): {core.NO_RULE_NOTE}")
    if any(CSTT_NOTE in (i["note"] or "") for i in items):
        parts.append(f"**Lưu ý:** {CSTT_NOTE}")
    parts.append(f"**{stamp(items)}** (bảng không có dấu này, hoặc có mã khác với tệp xuất, là bảng KHÔNG qua kiểm tra KN1)")
    if muc:
        parts += ["", "### Dự thảo thuyết minh", ""] + [f"**{m['tieu_de']}**\n\n{m['noi_dung']}\n" for m in muc]
    if any("lech" in (i.get("ra_soat") or {}).values() for i in items):
        nxt = "cán bộ mở tệp gốc các ô LỆCH và cho biết số đúng; chưa soạn thuyết minh được khi còn ô LỆCH."
    elif muc:
        nxt = "cán bộ đọc dự thảo; nói \"duyệt\" để xuất Word và phụ lục Excel, hoặc nêu chỗ cần sửa."
    else:
        nxt = ("cán bộ có thể (1) gửi tệp gốc của bộ phận để code đối chiếu từng số (tối đa 5 tệp mỗi tin nhắn); "
               "(2) hỏi \"nguồn dòng <STT hoặc MS>\"; (3) yêu cầu soạn dự thảo thuyết minh. Xuất tệp chỉ sau khi có thuyết minh và cán bộ duyệt.")
    parts.append(f"**Bước tiếp theo:** {nxt}")
    parts.append(END)
    return "\n".join(parts)


def cmd_extract(a):
    src = Path(a.input or os.environ.get("WEKNORA_SESSION_INPUT_DIR") or "input")
    if not src.is_dir():
        fail(f"Không thấy thư mục tệp đầu vào: {src}")
    files = [{"name": p.name, "path": str(p)} for p in sorted(src.rglob("*"), key=lambda p: p.name) if p.suffix.lower() in EXTS]
    if not files:
        fail(f"Không có tệp .docx/.xlsx/.pdf trong {src}")
    pending = []

    def ocr(png, name):
        stem = name.replace("#", "_p")
        text = WORK / "ocr" / f"{stem}.txt"
        if text.exists():
            return text.read_text(encoding="utf-8")
        image = WORK / "pages" / f"{stem}.png"
        image.parent.mkdir(parents=True, exist_ok=True)
        text.parent.mkdir(parents=True, exist_ok=True)
        image.write_bytes(png)
        pending.append({"anh": str(image), "ghi_ban_chep_vao": str(text)})
        return ""

    chunks = readers.read_all(files, ocr)
    for i, c in enumerate(chunks):
        c["id"] = i
    save("chunks.json", chunks)
    save("files.json", files)
    try:
        outline = core.outline_text(chunks)
    except ValueError as e:
        fail(str(e))
    out({"tep": [f["name"] for f in files], "so_o_va_doan": len(chunks), "de_cuong": outline,
         "danh_muc": [{"ma": r["ma"], "ten": r["ten"], "don_vi": r["don_vi"]} for r in CHI_TIEU if not r.get("an")],
         "trang_scan_can_chep": pending})


def cmd_ingest(a):
    """Chế độ Cơ sở tri thức: nhận đoạn trợ lý dán nguyên văn từ kết quả tìm kiếm, cộng dồn vào chunks."""
    raw = read_json_arg(a.cstt)
    if not isinstance(raw, list) or not all(isinstance(d, dict) and str(d.get("tep") or "").strip()
                                            and str(d.get("doan") or "").strip() for d in raw):
        fail('--cstt cần danh sách [{"tep": "<tên tệp trong CSTT>", "doan": "<nguyên văn đoạn tìm được>"}].')
    old = json.loads((WORK / "chunks.json").read_text(encoding="utf-8")) if (WORK / "chunks.json").exists() and not a.reset else []
    known = {(c["meta"]["file"], c["text"]) for c in old}
    new = [c for c in readers.read_cstt(raw) if (c["meta"]["file"], c["text"]) not in known]
    chunks = old + new
    for i, c in enumerate(chunks):
        c["id"] = i
    seen_loc = {}
    for c in chunks:  # locator không trùng sau khi cộng dồn nhiều lần
        n = seen_loc[c["locator"]] = seen_loc.get(c["locator"], 0) + 1
        if n > 1 and not c["locator"].endswith(f"({n})"):
            c["locator"] = f'{c["locator"]} ({n})'
    save("chunks.json", chunks)
    save("files.json", [{"name": n, "path": None} for n in sorted({c["meta"]["file"] for c in chunks})])
    try:
        outline = core.outline_text(chunks)
    except ValueError:
        outline = None
    out({"doan_moi": len(new), "tong_o_va_doan": len(chunks), "tep": sorted({c["meta"]["file"] for c in chunks}),
         "de_cuong": outline or "CHƯA CÓ: tìm đề cương trong Cơ sở tri thức rồi ingest tiếp.",
         "danh_muc": [{"ma": r["ma"], "ten": r["ten"], "don_vi": r["don_vi"]} for r in CHI_TIEU if not r.get("an")]})


def cmd_candidates(a):
    targets = read_json_arg(a.targets)
    check_targets(targets)
    for c in targets["chi_tieu"]:
        if not c.get("ten_goc"):
            fail("Mỗi chỉ tiêu cần ten_goc.")
        if c.get("ma") and (c["ma"] not in BY_MA or BY_MA[c["ma"]].get("an")):
            fail(f"Mã '{c['ma']}' không có trong danh_muc. Dùng đúng mã hoặc để null.")
    chunks = load("chunks.json")
    try:
        extra = [] if is_pctn(targets) else outline_extra(core.outline_text(chunks), targets["chi_tieu"])
    except ValueError:
        extra = []
    if extra:
        fail(f"targets.json có {len(extra)} mục KHÔNG có trong đề cương: " + "; ".join(extra) +
             ". Xóa các mục này (chỉ lấy đúng các dòng của đề cương) rồi chạy lại.")
    save("targets.json", targets)
    reqs, cands = core.plan(targets_ns(targets), chunks, period(targets))
    for r in reqs:  # chỉ tiêu phụ không có trong đề cương nhưng code cần để tự tính tỷ lệ: trợ lý hay bỏ sót
        if BY_MA.get(r["ma"], {}).get("an"):
            r["ghi_chu"] = ("BẮT BUỘC chọn ô này: code dùng nó để tự tính tỷ lệ trong đề cương. Bỏ sót thì tỷ lệ ra 'Chưa có'. "
                            "Trợ lý KHÔNG tự tính tỷ lệ.")
    res = {"yeu_cau": reqs}
    if any(c["meta"].get("cstt") for c in chunks):
        res["can_tim_them"] = cstt_missing(targets, cands)
    out(res)


def cstt_missing(targets, cands):
    """Chế độ CSTT: từng (chỉ tiêu, tháng) chưa có đoạn nào, kèm câu tìm hẹp cho trợ lý."""
    names = {**{k: r["ten"] for k, r in BY_MA.items()}, **{k: r["ten"] for k, r in core.adhoc_rules(targets_ns(targets)).items()}}
    p = period(targets)
    return [{"ma": ma, "ky": ky, "cau_tim": f"{names.get(ma, ma)} {period_label(p if ky == 'nay' else prev_period(p))}"}
            for (ma, ky), found in cands.items() if not found]


CSTT_NOTE = "Số do trợ lý chép từ Cơ sở tri thức, chưa đối chiếu tự động với tệp gốc; cán bộ mở tệp nguồn để kiểm."
SAME_NOTE = "Kỳ trước và kỳ này lấy từ cùng một đoạn nguồn; có thể đã lấy nhầm số của kỳ khác."


def parts(ma, src):
    """Ô nguồn của chỉ tiêu phụ (tử số, mẫu số) mà code dùng để tính tỷ lệ."""
    r = BY_MA.get(ma, {})
    if r.get("cach_tinh") != "ty_le":
        return []
    return [src.get((m, ky)) for m in (r["tu_so"], r["mau_so"]) for ky in ("nay", "truoc")]


def cstt_flags(items, picks, chunks):
    """Số đến từ đoạn trợ lý dán (CSTT) không bao giờ được ghi 'Đã đối chiếu'."""
    by_loc = {c["locator"]: c for c in chunks}
    src = {(p.ma, p.ky): p.ma_o for p in picks if p.ma_o}
    for it in items:
        ma = it["data"]["ma"]
        now, prev = src.get((ma, "nay")), src.get((ma, "truoc"))
        a, b = by_loc.get(now, {}), by_loc.get(prev, {})
        same_file = a.get("meta", {}).get("file") == b.get("meta", {}).get("file")
        # Hai tệp T9/T10 có dòng chữ giống hệt (vd. 'trên 99%') là hai nguồn khác nhau, không phải lấy nhầm kỳ.
        if now and prev and (now == prev or (same_file and a.get("text") == b.get("text"))):
            it["status"], it["note"] = "can_xac_minh", SAME_NOTE
        elif it["status"] == "ok" and any(by_loc.get(x, {}).get("meta", {}).get("cstt") for x in (now, prev, *parts(ma, src))):
            it["status"], it["note"] = "can_xac_minh", CSTT_NOTE
        elif it["status"] == "can_xac_minh" and by_loc.get(now, {}).get("meta", {}).get("cstt"):
            it["note"] = f"{it['note']} {CSTT_NOTE}"
    return items


def add_evidence(items, picks, chunks):
    """Mỗi dòng mang nguyên văn đoạn nguồn của kỳ này và kỳ trước (kèm tệp) để cán bộ đối chiếu không cần mở tệp."""
    by_loc = {c["locator"]: c for c in chunks}
    src = {(p.ma, p.ky): p for p in picks if p.ma_o}
    for it in items:
        parts = []
        for ky, label in (("nay", "Kỳ này"), ("truoc", "Kỳ trước")):
            p = src.get((it["data"]["ma"], ky))
            c = by_loc.get(p.ma_o) if p else None
            if c:
                text = c["meta"].get("nguyen_van") or p.quote or c["text"]
                parts.append(f'{label} ({c["meta"]["file"]}): {text}')
        it["trich"] = " · ".join(parts)
    return items


def cmd_build(a):
    doc = read_json_arg(a.picks)
    raw = doc.get("chon", doc) if isinstance(doc, dict) else doc
    declared = {(d.get("ma"), d.get("ky")) for d in (doc.get("da_tim_khong_thay") or [] if isinstance(doc, dict) else [])
                if isinstance(d, dict)}
    try:
        picks = [SimpleNamespace(ma=p["ma"], ky=p["ky"], ma_o=p.get("ma_o"), quote=p.get("quote"), gia_tri=p.get("gia_tri")) for p in raw]
    except (KeyError, TypeError):
        fail("picks phải là danh sách các mục có ma và ky.")
    targets, chunks = load("targets.json"), load("chunks.json")
    tns = targets_ns(targets)
    _, cands = core.plan(tns, chunks, period(targets))
    missing = cstt_missing(targets, cands) if any(c["meta"].get("cstt") for c in chunks) else []
    todo = [m for m in missing if (m["ma"], m["ky"]) not in declared]
    if todo:
        # Không cho bỏ qua vòng tìm thêm: mỗi mục phải được tìm, hoặc khai rõ đã tìm mà không thấy.
        fail("Còn chỉ tiêu chưa có đoạn nguồn. Với MỖI mục: tìm Cơ sở tri thức đúng câu cau_tim, ingest, chạy lại candidates. "
             "Nếu đã tìm mà không có, thêm mục đó vào \"da_tim_khong_thay\" trong picks.json:\n"
             + json.dumps(todo, ensure_ascii=False))
    errors = core.validate_picks(picks, cands)
    if errors:
        fail("Lựa chọn không hợp lệ, hãy sửa picks rồi chạy lại:\n- " + "\n- ".join(errors))
    items = add_evidence(cstt_flags(core.build_items(tns, picks, cands, load("files.json")), picks, chunks), picks, chunks)
    searched = {(m["ma"], m["ky"]): m["cau_tim"] for m in missing}
    for it in items:
        q = searched.get((it["data"]["ma"], "nay"))
        if it["status"] == "chua_co" and q:
            it["note"] = f"Đã tìm Cơ sở tri thức với câu \"{q}\" nhưng không thấy số liệu."
    save("picks.json", [{k: getattr(p, k) for k in ("ma", "ky", "ma_o", "quote", "gia_tri")} for p in picks])
    save("items.json", items)
    print(final_block(items))


SKIP_NUM = re.compile(r"(tháng|năm|ngày|thôn|mục|quý|kỳ)\s*$", re.I)


def options(rule, found):
    """Phương án cho một (chỉ tiêu, kỳ): mỗi ô bảng là một phương án; mỗi con số trong đoạn văn là một phương án
    (kèm câu chứa nó). Trợ lý chỉ cần trả lời số thứ tự, code tự lấy ma_o, câu trích, giá trị."""
    from app.skills.bao_cao.candidates import _score
    opts = []
    for c in found:
        if c["kind"] == "cell":
            label = c["meta"]["row_label"]
            opts.append({"ma_o": c["locator"], "label": label, "val": mv.parse_vn_number(c["meta"]["raw"]) or c["meta"]["raw"],
                         "col": c["meta"]["col_label"] or "",
                         "hien": f'{label} | {c["meta"]["col_label"]} | {c["meta"]["raw"]} {c["meta"].get("unit", "")}'.strip(),
                         "file": c["meta"]["file"], "blind": c["meta"].get("khong_ro_cot", False)})
            continue
        for sent in re.split(r"(?<=[.;!?])\s+", c["text"]):
            for m in verifier.NUMBER_RE.finditer(sent):
                num = m.group(0).rstrip(".,")
                before = sent[:m.start()]
                after = sent[m.end():m.end() + 2]
                if SKIP_NUM.search(before) or re.match(r"/\d", after) or (not before.strip() and re.match(r"\\?\.", after)):
                    continue  # ngày tháng, số thôn, số thứ tự mục: không phải số liệu
                opts.append({"ma_o": c["locator"], "label": sent.strip(), "val": mv.parse_vn_number(num), "quote": sent.strip(),
                             "gia_tri": num, "hien": f"[số {num}] {sent.strip()}", "file": c["meta"]["file"]})
    opts.sort(key=lambda o: -_score(rule, o["label"]))
    return opts


NOT_PERIOD_COL = re.compile(r"lũy kế|luỹ kế|cộng dồn|dự toán|kế hoạch|cùng kỳ|so sánh|%", re.I)


def auto_pick(rule, opts, month):
    """Chỉ tự chọn khi chắc chắn; còn lại trả None để hỏi trợ lý.
    Chắc chắn = các phương án khớp NGUYÊN cụm tên chỉ tiêu (tên nằm trong nhãn, hoặc nhãn >= 3 từ nằm trong tên) đều cùng
    một giá trị; hoặc trong các ô khớp tên, đúng một cột 'Tháng <kỳ>' không phải lũy kế/dự toán.
    Chỉ còn 1 phương án mà tên không khớp thì KHÔNG tự chọn ('8 hộ gia đình' không phải 'số hộ nghèo')."""
    from app.skills.bao_cao.candidates import norm
    if any(o.get("blind") for o in opts):
        return None  # đoạn mất tiêu đề cột: không biết số nào của tháng nào
    names = [norm(n) for n in [rule["ten"], *rule.get("dong_nghia", [])] if norm(n)]

    def match(o):
        label = norm(o["label"])
        return any(f" {n} " in f" {label} " or (len(label.split()) >= 3 and f" {label} " in f" {n} ") for n in names)

    hits = [o for o in opts if match(o)]
    if o_cells := [o for o in hits if "quote" not in o]:
        hits = o_cells  # có ô bảng khớp tên thì ưu tiên ô bảng
    if hits and len({o["val"] for o in hits}) == 1 and (len(hits) == 1 or "quote" not in hits[0]):
        return hits[0]
    col = [o for o in hits if "quote" not in o and re.search(period_col_re(month), o["col"], re.I)
           and not NOT_PERIOD_COL.search(o["col"])]
    if col and len({o["val"] for o in col}) == 1:
        return col[0]
    return None


REVIEW = {"khop": "khớp", "lech": "LỆCH", "chua_chac": "còn phương án khác", "khong_thay": "không thấy lại số này",
          "khong_doc": "chưa đọc được toàn văn", "bo_sung": "bổ sung từ toàn văn", "goi_y": "chưa điền, có gợi ý"}


def review(picks, asked, relook, rules, kiem_paths, need, thang, tim_lai=()):
    """Rà soát trên TOÀN VĂN tệp nguồn (read_document, đủ tiêu đề cột).
    - Ô code tự chọn: code tự chọn lại độc lập trên toàn văn; khác số đã chọn -> 'LỆCH', kèm số trong toàn văn.
    - Ô trợ lý chọn: trợ lý chọn lại trên danh sách đã đảo thứ tự; khác lần đầu -> 'LỆCH', kèm cả hai.
    Cán bộ quyết định; code không sửa số."""
    from app.skills.bao_cao.candidates import filter_candidates
    kiem = []
    for path in kiem_paths:
        raw = read_json_arg(path)
        if not isinstance(raw, list):
            fail(f"{path}: cần danh sách [{{\"tep\", \"doan\"}}].")
        kiem += [d for d in raw if isinstance(d, dict)]
    done = {str(d.get("cho") or "").strip() for d in kiem}
    kiem = [d for d in kiem if str(d.get("tep") or "").strip()]
    unread = {d["tep"].strip() for d in kiem if d.get("khong_doc_duoc")}
    missing = [f for f in need if f not in {d["tep"].strip() for d in kiem}]
    if missing:
        fail("Chưa rà soát toàn văn các tệp: " + ", ".join(missing) + ". Đọc bằng read_document, thêm vào tệp --kiem rồi chạy lại.")
    lazy = [k for k in tim_lai if k not in done]
    if lazy:
        fail("Chưa tìm lại các mục tim_lai: " + ", ".join(lazy) + ". Với mỗi mục: search_knowledge đúng câu cau_tim, chép nguyên văn "
             "kết quả vào toan_van.json kèm \"cho\": \"<chon>\"; không thấy thì {\"cho\": \"<chon>\", \"khong_tim_thay\": true}.")
    kchunks = readers.read_cstt([d for d in kiem if str(d.get("doan") or "").strip() and not d.get("khong_doc_duoc")])
    prev = prev_period(thang)
    res = {}
    for k, q in asked.items():
        n, second = len(q["opts"]), relook.get(k)
        second = n - second + 1 if isinstance(second, int) and 1 <= second <= n else 0  # quy về thứ tự gốc
        first = q["ans"] if 1 <= q["ans"] <= n else 0
        show = lambda i: q["opts"][i - 1]["hien"][:120] if i else "không phương án nào"
        val = lambda i: q["opts"][i - 1]["val"] if i else None
        same = val(first) == val(second)  # hai phương án cùng một số thì không coi là lệch
        res[(q["ma"], q["ky"])] = {"ket_qua": "khop" if same else "lech",
                                   "ghi": "trợ lý chọn lại trên toàn văn: cùng số với lần đầu" if same else
                                   f"LỆCH, trợ lý chọn lần 1: {show(first)}; lần 2: {show(second)}"}
    for p in picks:
        if f"{p.ma}/{p.ky}" in asked:
            continue
        file, month, rule = p.opt["file"], thang if p.ky == "nay" else prev, rules[p.ma]
        if file in unread:
            res[(p.ma, p.ky)] = {"ket_qua": "khong_doc", "ghi": REVIEW["khong_doc"]}
            continue
        opts = options(rule, [c for c in filter_candidates(rule, kchunks, month) if c["meta"]["file"] == file])
        ref = auto_pick(rule, opts, month)
        if ref is not None:
            kq = "khop" if ref["val"] == p.opt["val"] else "lech"
        else:
            kq = "chua_chac" if any(o["val"] == p.opt["val"] for o in opts) else "khong_thay"
        ghi = REVIEW[kq] + (f' (toàn văn {file}: {ref["hien"][:150]})' if kq == "lech" else "")
        res[(p.ma, p.ky)] = {"ket_qua": kq, "ghi": ghi}
    return res, kchunks


def sibling(file, month):
    """'X_Thang_10.xlsx' -> 'X_Thang_09.xlsx' ('X_Nam_2026' -> 'X_Nam_2025'): tệp cùng bộ phận của kỳ kia."""
    if is_year(month):
        return re.sub(r"(?<![\d])(20\d\d)(?=\D|$)", str(month), file)
    return re.sub(r"(Thang[_ ]?)(\d{1,2})(?=\D|$)", lambda m: f"{m.group(1)}{month:0{len(m.group(2))}d}", file, flags=re.I)


def fill_from_full(absent, rules, kchunks, chunks, cands, picks, thang):
    """Ô còn trống (trợ lý không tìm, hoặc trả lời 'không có'): code tự tìm trong toàn văn đã đọc ở bước rà soát.
    Chỉ điền khi CHẮC CHẮN (auto_pick); số vẫn lấy từ đoạn nguồn, có ghi chú 'bổ sung từ toàn văn'."""
    from app.skills.bao_cao.candidates import filter_candidates
    out = {}
    for ma, ky in absent:
        month = thang if ky == "nay" else prev_period(thang)
        opts = options(rules[ma], filter_candidates(rules[ma], kchunks, month))
        ref = auto_pick(rules[ma], opts, month)
        if ref is None:
            if opts:  # không chắc: không điền số, chỉ gợi ý câu nguồn để cán bộ xem
                out[(ma, ky)] = {"ket_qua": "goi_y", "ghi": f'toàn văn có thể có: {opts[0]["hien"][:140]} [{opts[0]["file"]}]'}
            continue
        src = next(c for c in kchunks if c["locator"] == ref["ma_o"])
        c = {**src, "locator": f'TV · {src["locator"]}', "id": len(chunks)}
        chunks.append(c)
        cands.setdefault((ma, ky), {})[c["locator"]] = c
        picks.append(SimpleNamespace(ma=ma, ky=ky, ma_o=c["locator"], quote=ref.get("quote"), gia_tri=ref.get("gia_tri"),
                                     opt={**ref, "ma_o": c["locator"]}))
        out[(ma, ky)] = {"ket_qua": "bo_sung", "ghi": f'{REVIEW["bo_sung"]} {src["meta"]["file"]}'}
    return out


def same_quantity(rule, ten_goc):
    """Trợ lý chỉ được gán mã khi tên đề cương chứa NGUYÊN cụm tên/đồng nghĩa của quy tắc
    ('Tổng lượt khám chữa bệnh' không phải 'lượt khám BHYT'; 'Hồ sơ đúng hạn' không phải 'tỷ lệ đúng hạn')."""
    from app.skills.bao_cao.candidates import norm
    goc = f" {norm(ten_goc)} "
    return any(f" {norm(n)} " in goc for n in [rule["ten"], *rule.get("dong_nghia", [])] if norm(n))


# Mục đánh số '1.' hoặc '1\.' (markdown CSTT); read_cstt có thể đã nối các dòng nên tách theo số mục kế tiếp.
ITEM_RE = re.compile(r"(?:^|(?<=\s))\d{1,2}\\?[.)]\s+(.+?)\s*(?=\s\d{1,2}\\?[.)]\s|\n|$)")


def outline_missing(outline, chi_tieu):
    """Dòng đánh số 1., 2., ... trong đề cương mà targets không có mục nào trùng tên (trợ lý hay bỏ sót chỉ tiêu)."""
    have = [core._words(str(c.get("ten_goc") or "")) for c in chi_tieu]
    out = []
    for line in ITEM_RE.findall(outline):
        name = re.sub(r"\s*\(.*$", "", line).strip() or line  # bỏ '(đơn vị)' và chữ dính sau nó (dòng đã bị nối)
        w = core._words(name)
        if w and not any(len(w & h) >= (len(w) + 1) // 2 for h in have):
            out.append(name)
    return out


def outline_extra(outline, chi_tieu):
    """Mục targets không trùng dòng đánh số nào của đề cương (trợ lý tự thêm chỉ tiêu từ tài liệu khác)."""
    items = [core._words(re.sub(r"\s*\(.*$", "", x).strip() or x) for x in ITEM_RE.findall(outline)]
    items = [w for w in items if w]
    if not items:  # không nhận ra danh sách đánh số: không chặn
        return []
    out = []
    for c in chi_tieu:
        h = core._words(str(c.get("ten_goc") or ""))
        if h and not any(len(w & h) >= (len(w) + 1) // 2 for w in items):
            out.append(str(c.get("ten_goc")))
    return out


def keys_clean(d):
    """Trợ lý hay chép nguyên mẫu '<moi_2/nay>' hoặc ghi số dạng chuỗi: chuẩn hoá thay vì bắt chạy lại."""
    if not isinstance(d, dict):
        fail('Tệp lựa chọn cần dạng {"moi_2/nay": 1, "moi_2/truoc": 0}.')
    out = {}
    for k, v in d.items():
        v = int(v) if isinstance(v, str) and v.strip().isdigit() else v
        out[str(k).strip().strip("<>\"' ")] = v
    return out


def cmd_run(a):
    """Một lệnh cho chế độ Cơ sở tri thức: nạp đoạn, lọc đúng kỳ, tự chọn chỗ chắc chắn, hỏi chỗ mơ hồ, dựng bảng."""
    doan = []
    for path in a.cstt:
        raw = read_json_arg(path)
        if not isinstance(raw, list):
            fail(f"{path}: cần danh sách [{{\"tep\", \"doan\"}}].")
        doan += [d for d in raw if isinstance(d, dict) and str(d.get("tep") or "").strip() and str(d.get("doan") or "").strip()]
    chunks = readers.read_cstt(doan)
    for i, c in enumerate(chunks):
        c["id"] = i
    save("chunks.json", chunks)
    save("files.json", [{"name": n, "path": None} for n in sorted({c["meta"]["file"] for c in chunks})])
    try:
        outline = core.outline_text(chunks)
    except ValueError:
        fail("Chưa có đoạn đề cương. Tìm đề cương trong Cơ sở tri thức, thêm vào doan.json rồi chạy lại.")
    targets = read_json_arg(a.targets)
    check_targets(targets)
    pctn = is_pctn(targets)
    # PCTN: danh sách chỉ tiêu là Biểu 01 cố định (code lập); đề cương chỉ là dàn ý thuyết minh, không đối chiếu từng dòng.
    missing = [] if pctn else outline_missing(outline, targets["chi_tieu"])
    if missing:
        fail(f"targets.json thiếu {len(missing)} chỉ tiêu có trong đề cương: " + "; ".join(missing) +
             ". Thêm MỖI dòng này thành một mục chi_tieu (giữ nguyên tên) rồi chạy lại.")
    extra = [] if pctn else outline_extra(outline, targets["chi_tieu"])
    if extra:
        fail(f"targets.json có {len(extra)} mục KHÔNG có trong đề cương: " + "; ".join(extra) +
             ". Xóa các mục này (chỉ lấy đúng các dòng của đề cương) rồi chạy lại.")
    for c in targets["chi_tieu"]:
        if c.get("ma") and (c["ma"] not in BY_MA or BY_MA[c["ma"]].get("an")):
            c["ma"] = None  # mã không có trong danh mục: coi như chưa có quy tắc, không bắt trợ lý sửa
        elif c.get("ma") and not same_quantity(BY_MA[c["ma"]], c["ten_goc"]):
            c["ma"] = None  # tên trong đề cương không chứa tên quy tắc: có thể khác đại lượng, coi như chưa có quy tắc
    used = {c.get("ma") for c in targets["chi_tieu"]}
    for c in targets["chi_tieu"]:  # trợ lý hay để null: code tự gán khi tên chứa nguyên cụm tên của ĐÚNG MỘT quy tắc
        hits = [r["ma"] for r in CHI_TIEU if not r.get("an") and same_quantity(r, c["ten_goc"])]
        if not c.get("ma") and len(hits) == 1 and hits[0] not in used:
            c["ma"] = hits[0]
            used.add(hits[0])
    save("targets.json", targets)
    tns = targets_ns(targets)
    rules = {**BY_MA, **core.adhoc_rules(tns)}
    _, cands = core.plan(tns, chunks, period(targets))
    answers = keys_clean(read_json_arg(a.chon)) if a.chon else {}
    prev_m = prev_period(period(targets))
    picks, questions, missing, asked = [], [], [], {}
    for (ma, ky), found in cands.items():
        key, month = f"{ma}/{ky}", period(targets) if ky == "nay" else prev_m
        opts = options(rules[ma], list(found.values()))
        ans = answers.get(key)
        if not opts:
            if rules[ma]["cach_tinh"] == "ty_le":
                continue  # không có ô ghi sẵn tỷ lệ: code tính từ tử số/mẫu số cùng kỳ
            if ans != 0 and not pctn:  # PCTN: 123 dòng, phần lớn xã không phát sinh -> để "Chưa có", cán bộ bổ sung/xác nhận 0
                missing.append({"chon": key, "cau_tim": f"{rules[ma]['ten']} {period_label(month)}"})
            continue
        o = opts[ans - 1] if isinstance(ans, int) and 1 <= ans <= len(opts) else None if ans == 0 else auto_pick(rules[ma], opts, month)
        if isinstance(ans, int):
            asked[key] = {"ma": ma, "ky": ky, "opts": opts, "ans": ans, "ten": f"{rules[ma]['ten']} · {period_label(month)}"}
        if o is None and ans != 0:
            questions.append({"chon": key, "chi_tieu": f"{rules[ma]['ten']} · {period_label(month)}",
                              "phuong_an": [f"{i}) {x['hien'][:150]} [{x['file']}]" for i, x in enumerate(opts, 1)]})
        elif o is not None:
            picks.append(SimpleNamespace(ma=ma, ky=ky, ma_o=o["ma_o"], quote=o.get("quote"), gia_tri=o.get("gia_tri"), opt=o))
    if missing or questions:
        out({"TRANG_THAI": "CAN_TRA_LOI",
             "huong_dan": "1) Với mỗi mục can_tim: tìm Cơ sở tri thức đúng câu cau_tim, thêm đoạn vào doan.json; nếu tìm mà không có, "
                          "ghi giá trị chon của mục đó với số 0 vào chon.json, ví dụ {\"moi_19/nay\": 0}. 2) Với mỗi mục can_chon: ghi {\"<giá trị chon>\": <số phương án>} ví dụ {\"moi_2/nay\": 1} (0 nếu không phương án nào đúng). "
                          "3) Chạy lại kn1 run với --chon chon.json.",
             "can_tim": missing, "can_chon": questions, "da_tu_chon": len(picks)})
        sys.exit(3)
    errors = core.validate_picks(picks, cands)
    if errors:
        fail("Lỗi nội bộ khi dựng lựa chọn:\n- " + "\n- ".join(errors))
    by_loc = {c["locator"]: c for c in chunks}
    # Rà soát: tệp nguồn của mọi số đã chọn và mọi phương án đã hỏi.
    need = {by_loc[p.ma_o]["meta"]["file"] for p in picks} | {o["file"] for q in asked.values() for o in q["opts"]}
    # Ô còn trống: đọc thêm tệp cùng bộ phận của kỳ đó (vd. có T10 mà thiếu T9 -> đọc X_Thang_09).
    have = {(p.ma, p.ky): by_loc[p.ma_o]["meta"]["file"] for p in picks}
    absent = [(ma, ky) for ma, ky in cands if (ma, ky) not in have and rules[ma]["cach_tinh"] != "ty_le"]
    for ma, ky in absent:
        other = have.get((ma, "truoc" if ky == "nay" else "nay"))
        if other and sibling(other, period(targets) if ky == "nay" else prev_m) != other:
            need.add(sibling(other, period(targets) if ky == "nay" else prev_m))
    need = sorted(need)
    relook = keys_clean(read_json_arg(a.chon_lai)) if a.chon_lai else {}
    again = [{"chon": k, "chi_tieu": q["ten"], "phuong_an": [f"{i}) {x['hien'][:150]} [{x['file']}]"
                                                             for i, x in enumerate(reversed(q["opts"]), 1)]}
             for k, q in asked.items() if not isinstance(relook.get(k), int)]
    # Chỉ tiêu trống cả hai kỳ (không có tệp kỳ kia để đọc): bắt tìm lại đúng câu tìm, dán cả kết quả rỗng.
    tim_lai = [{"chon": f"{ma}/{ky}", "cau_tim": f"{rules[ma]['ten']} {period_label(period(targets) if ky == 'nay' else prev_m)}"}
               for ma, ky in absent if not have.get((ma, "truoc" if ky == "nay" else "nay")) and not pctn]
    if (need or tim_lai) and (not a.kiem or again):
        out({"TRANG_THAI": "CAN_TRA_LOI", "buoc": "RA_SOAT", "can_doc": need, "chon_lai": again, "tim_lai": tim_lai,
             "da_tu_chon": len(picks),
             "huong_dan": "Rà soát trước khi trình bảng. 1) Với MỖI tệp trong can_doc: gọi read_document đọc HẾT tệp (hơn 20 đoạn thì "
                          "đọc tiếp bằng offset đến hết), chép NGUYÊN VĂN toàn bộ kết quả vào toan_van.json dạng [{\"tep\": \"<tên tệp>\", "
                          "\"doan\": \"<nguyên văn>\"}]; tệp không có trong Cơ sở tri thức hoặc không đọc được thì {\"tep\": \"<tên tệp>\", \"khong_doc_duoc\": true}. "
                          "2) Với MỖI mục chon_lai: dựa vào toàn văn vừa đọc, chọn LẠI phương án đúng đại lượng và đúng tháng. Thứ tự "
                          "phương án đã đổi, đọc kỹ từng phương án, không chép số của lần trước. Ghi chon_lai.json ví dụ {\"moi_2/nay\": 3} (0 nếu "
                          "không phương án nào đúng). 3) Với MỖI mục tim_lai: search_knowledge đúng câu cau_tim, chép NGUYÊN VĂN mọi đoạn tìm được "
                          "vào toan_van.json, mỗi đoạn thêm \"cho\": \"<chon>\"; không thấy thì {\"cho\": \"<chon>\", \"khong_tim_thay\": true}. "
                          "4) Chạy lại đúng lệnh kn1 run trước, thêm --kiem toan_van.json --chon-lai chon_lai.json."})
        sys.exit(3)
    verdicts, kchunks = review(picks, asked, relook, rules, a.kiem or [], need, period(targets), [t["chon"] for t in tim_lai])         if need or tim_lai else ({}, [])
    for k, v in fill_from_full(absent, rules, kchunks, chunks, cands, picks, period(targets)).items():
        if pctn and v["ket_qua"] == "goi_y":
            continue  # PCTN: gợi ý theo tên dễ trỏ nhầm dòng cha ('Trong đó...' -> MS 52); dòng trống để cán bộ bổ sung
        if verdicts.get(k, {}).get("ket_qua") == "lech":  # giữ LỆCH (trợ lý trả lời khác nhau), thêm gợi ý
            verdicts[k]["ghi"] += f'; {v["ghi"]}'
        else:
            verdicts[k] = v
    save("chunks.json", chunks)
    searched ={f"{m}/{k}" for m, k in cands} - {f"{p.ma}/{p.ky}" for p in picks}
    items = add_evidence(cstt_flags(core.build_items(tns, picks, cands, load("files.json")), picks, chunks), picks, chunks)
    for it in items:
        if it["status"] == "chua_co" and pctn:
            it["note"] = PCTN_EMPTY
        elif it["status"] == "chua_co" and f'{it["data"]["ma"]}/nay' in searched:
            it["note"] = "Đã tìm Cơ sở tri thức nhưng không thấy số liệu."
        v = [(ky, verdicts[(it["data"]["ma"], ky)]) for ky in ("nay", "truoc") if (it["data"]["ma"], ky) in verdicts]
        if v:
            it["ra_soat"] = {ky: x["ket_qua"] for ky, x in v}
            bad = [(ky, x) for ky, x in v if x["ket_qua"] != "khop"]  # dòng khớp chỉ đếm ở dòng tóm tắt, không ghi chú
            if bad:
                it["note"] = " ".join(filter(None, [it["note"], "Rà soát: " + "; ".join(
                    f'{"kỳ này" if ky == "nay" else "kỳ trước"} {x["ghi"].rstrip(".")}' for ky, x in bad) + "."]))
    save("picks.json", [{k: getattr(p, k) for k in ("ma", "ky", "ma_o", "quote", "gia_tri")} for p in picks])
    save("items.json", items)
    if original_files(None):  # cán bộ đã đính kèm tệp gốc: đối chiếu luôn trong lượt này (sandbox có thể mất dữ liệu giữa các lượt)
        cmd_doi_chieu(SimpleNamespace(input=None))
        return
    print(final_block(items))


COL_RE = re.compile(r"Cột (\d+)")
XLSX_RE = re.compile(r"!([A-Z]+)\d+$")


def _col_index(c):
    """Cột (1, 2, ...) của ô: 'Cột 5' (bảng markdown/Word) hoặc 'Sheet!E5' (Excel)."""
    if m := XLSX_RE.search(c["locator"]):
        return sum((ord(ch) - 64) * 26 ** k for k, ch in enumerate(reversed(m.group(1))))
    return int(m.group(1)) if (m := COL_RE.search(c["locator"])) else None


def match_original(c, p, orig, names):
    """So một số đã chọn (từ đoạn CSTT) với tệp gốc. Trả (kết quả, ghi chú)."""
    from app.skills.bao_cao.candidates import norm
    file = c["meta"]["file"]
    if file not in names:
        return "thieu_tep", f"chưa đính kèm {file}"
    mine = [x for x in orig if x["meta"]["file"] == file]
    if not mine:
        return "scan", f"{file} là bản scan, không có lớp chữ để đối chiếu"
    if c["kind"] == "cell":
        val = mv.parse_vn_number(str(c["meta"]["raw"]))
        if val is None:
            return "khong_thay", f"ô ghi chữ \"{c['meta']['raw']}\", code chỉ đối chiếu được ô số"
        rows = [x for x in mine if x["kind"] == "cell" and norm(x["meta"]["row_label"]) == norm(c["meta"]["row_label"])]
        same_col = [x for x in rows if _col_index(x) == _col_index(c)]
        hit = next((x for x in same_col or rows if mv.parse_vn_number(str(x["meta"]["raw"])) == val), None)
        if hit:
            return "khop", hit["locator"]
        if same_col:
            return "lech", f'{same_col[0]["locator"]} ghi {same_col[0]["meta"]["raw"]}'
        return "khong_thay", f"không thấy hàng \"{c['meta']['row_label']}\" trong {file}"
    quote, value = p["quote"] or c["text"], p["gia_tri"]
    hit = next((x for x in mine if x["kind"] != "cell" and not verifier.quote_ok(quote, x["text"])
                and (not value or verifier.value_in_quote(value, x["text"]))), None)
    return ("khop", hit["locator"]) if hit else ("khong_thay", f"không thấy câu trích trong {file}")


DC = {"khop": "khớp", "lech": "LỆCH", "khong_thay": "không thấy", "scan": "bản scan", "thieu_tep": "chưa đính kèm"}


def original_files(folder):
    """Tệp gốc cán bộ đính kèm (MSagent để mỗi tệp trong một thư mục con)."""
    src = Path(folder or os.environ.get("WEKNORA_SESSION_INPUT_DIR") or "input")
    if not src.is_dir():
        return []
    return [{"name": p.name, "path": str(p)} for p in sorted(src.rglob("*"), key=lambda p: p.name) if p.suffix.lower() in EXTS]


def cmd_doi_chieu(a):
    """Đối chiếu bảng (số lấy từ Cơ sở tri thức) với tệp gốc cán bộ đính kèm: code tự mở tệp, so từng số.
    Khớp hết thì số coi như code tự đọc từ tệp gốc (có thể 'Đã đối chiếu' nếu có quy tắc, không cờ nào khác)."""
    files = original_files(a.input)
    if not files:
        fail("Không có tệp gốc .docx/.xlsx/.pdf đính kèm. Cán bộ đính kèm tệp gốc vào hội thoại rồi chạy lại.")
    if not all((WORK / n).exists() for n in ("targets.json", "chunks.json", "picks.json", "items.json")):
        fail("Phiên đã mất dữ liệu bảng (sandbox tạo mới). Chạy lại TOÀN BỘ từ bước tìm đề cương và kn1 run; tệp gốc đã đính kèm "
             "sẽ được đối chiếu tự động ở cuối kn1 run. KHÔNG tự đọc tệp để so thủ công.")
    orig = readers.read_all(files, lambda png, name: "")  # trang scan: không đọc chữ, không đối chiếu
    names = {f["name"] for f in files}
    targets, chunks, raw, old = load("targets.json"), load("chunks.json"), load("picks.json"), load("items.json")
    by_loc = {c["locator"]: c for c in chunks}
    res = {(p["ma"], p["ky"]): match_original(by_loc[p["ma_o"]], p, orig, names) for p in raw}
    for p in raw:  # số khớp tệp gốc: không còn là 'số trợ lý chép từ CSTT'
        if res[(p["ma"], p["ky"])][0] == "khop":
            by_loc[p["ma_o"]]["meta"]["cstt"] = False
    tns = targets_ns(targets)
    picks = [SimpleNamespace(**p) for p in raw]
    _, cands = core.plan(tns, chunks, period(targets))
    items = add_evidence(cstt_flags(core.build_items(tns, picks, cands, load("files.json")), picks, chunks), picks, chunks)
    old = {i["data"]["ma"]: i for i in old}
    for it in items:
        ma, prev = it["data"]["ma"], old.get(it["data"]["ma"], {})
        rule = BY_MA.get(ma, {})
        keys = [(m, ky) for ky in ("nay", "truoc") for m in ([rule["tu_so"], rule["mau_so"]] if rule.get("cach_tinh") == "ty_le" else [ma])
                if (m, ky) in res]
        it["doi_chieu"] = {f"{m}/{ky}": res[(m, ky)][0] for m, ky in keys}
        if prev.get("ra_soat"):
            it["ra_soat"] = prev["ra_soat"]
        old_note = prev.get("note") or ""
        notes = [n for n in [it["note"], old_note[old_note.index("Rà soát:"):] if "Rà soát:" in old_note else ""] if n]
        kq = {res[k][0] for k in keys}
        if kq == {"thieu_tep"}:
            notes.append("Chưa đính kèm tệp gốc.")
        elif kq == {"khop"}:
            files = sorted({by_loc[p["ma_o"]]["meta"]["file"] for p in raw if (p["ma"], p["ky"]) in keys})
            notes.append(f"Khớp tệp gốc ({', '.join(files)}).")
        elif keys:
            bad = [f'{"kỳ này" if ky == "nay" else "kỳ trước"}: {DC[res[(m, ky)][0]]}'
                   + ("" if res[(m, ky)][0] == "thieu_tep" else f" ({res[(m, ky)][1]})") for m, ky in keys if res[(m, ky)][0] != "khop"]
            notes.append("Đối chiếu tệp gốc: " + "; ".join(bad) + ".")
        if any(res[k][0] == "lech" for k in keys) or "lech" in (prev.get("ra_soat") or {}).values():
            it["status"] = "can_xac_minh"
        if kq == {"khop"} and it["status"] == "can_xac_minh" and ma not in BY_MA:
            notes.append("Vẫn Cần xác minh vì chỉ tiêu chưa có quy tắc (đơn vị, cách tính chưa được xã xác nhận).")
        it["note"] = " ".join(dict.fromkeys(notes)) or None
    save("items.json", items)
    print(final_block(items))


def find_item(items, ma):
    """Dòng theo STT trong bảng hoặc theo mã (báo cáo PCTN: theo MS của Biểu 01, vd. '43.1')."""
    if is_pctn_items(items):
        hit = next((i for i in items if ms_of(i) == ma.strip()), None)
        if hit is None:
            fail(f"Không có MS {ma} trong Biểu 01/PCTN.")
        return hit
    if ma.isdigit() and 1 <= int(ma) <= len(items):
        return items[int(ma) - 1]
    item = next((i for i in items if i["data"]["ma"] == ma), None)
    if item is None:
        fail(f"Không có dòng {ma}. Dùng STT trong bảng (1-{len(items)}).")
    return item


def cmd_source(a):
    item = find_item(load("items.json"), a.ma)
    chunk = load("chunks.json")[item["chunk_id"]] if item.get("chunk_id") is not None else None
    out({"chi_tieu": item["data"]["ten"], "trang_thai": STATUS[item["status"]], "nguon": item["data"]["nguon"],
         "cau_trich": item.get("trich") or item.get("quote"), "doan_goc": chunk["text"] if chunk else None, "ghi_chu": item["note"]})


def cmd_edit(a):
    items = load("items.json")
    item = find_item(items, a.ma)
    digits = lambda s: re.sub(r"\D", "", s)
    if not digits(a.value) or digits(a.value) not in digits(a.loi_can_bo):
        fail("Chỉ sửa theo số NGƯỜI DÙNG đưa trong hội thoại: --loi-can-bo phải là nguyên văn câu của người dùng có chứa số "
             f"{a.value}. Trợ lý KHÔNG tự sửa số (kể cả ô LỆCH): hỏi người dùng.")
    item["data"] = core.apply_edit(item["data"], a.value, a.ky)
    for k in ("ra_soat", "doi_chieu"):  # kết quả kiểm cũ của ô này không còn đúng
        (item.get(k) or {}).pop(a.ky, None)
    ky = "kỳ này" if a.ky == "nay" else "kỳ trước"
    item["status"] = "da_sua"
    item["note"] = " ".join(dict.fromkeys(x for x in (item["note"], f"Cán bộ đã sửa {ky} theo: «{a.loi_can_bo.strip()[:120]}».") if x))
    save("items.json", items)
    print(final_block(items))


def _draft_muc(draft):
    muc = draft.get("muc") if isinstance(draft, dict) else None
    if not muc or not all(isinstance(m, dict) and m.get("tieu_de") and m.get("noi_dung") for m in muc):
        fail("draft cần dạng {\"muc\": [{\"tieu_de\": ..., \"noi_dung\": ...}]}.")
    return muc


def source_text():
    """Toàn bộ chữ nguồn đã nạp (đoạn CSTT hoặc tệp đính kèm)."""
    path = WORK / "chunks.json"
    if not path.exists():
        return ""
    data = json.loads(path.read_text(encoding="utf-8"))
    return "\n".join(c.get("text", "") for c in (data.values() if isinstance(data, dict) else data))


def no_lech(items):
    """Ô rà soát cho số khác nhau (LỆCH) chưa được cán bộ xử lý: không cho soạn/xuất."""
    lech = [f"dòng {n} {'kỳ này' if k == 'nay' else 'kỳ trước'}" for n, i in enumerate(items, 1)
            for k, v in (i.get("ra_soat") or {}).items() if v == "lech"]
    if lech:
        fail("Bảng còn ô LỆCH (hai lần chọn ra số khác nhau): " + ", ".join(lech) + ". DỪNG, không soạn thuyết minh. "
             "Nêu các ô này cho người dùng và HỎI số đúng; KHÔNG tự sửa. Khi người dùng trả lời: kn1 edit --ma <STT> --ky <nay|truoc> "
             "--value \"<số>\" --loi-can-bo \"<nguyên văn câu người dùng>\" cho từng ô.")


def cmd_check(a):
    no_lech(load("items.json"))
    muc = _draft_muc(read_json_arg(a.draft))
    unknown = core.draft_unknown_numbers(muc, load("items.json"))
    if unknown:
        fail("Bản nháp có số không nằm trong bảng đã kiểm: " + "; ".join(
            f"'{n}' trong câu \"{core.number_context(muc, n)}\"" for n in unknown) +
             ". Sửa đúng các câu này (bỏ số, hoặc dùng đúng số trong bảng; không đánh số thứ tự trong câu) rồi kiểm lại.")
    wrong = core.draft_misplaced(muc, load("items.json"))
    if wrong:
        fail("Bản nháp chưa đạt: " + "; ".join(dict.fromkeys(wrong)) + ". Mỗi số phải nằm cùng câu với đúng tên chỉ tiêu "
             "như cột Chỉ tiêu, tăng/giảm đúng như cột So sánh, câu nêu số Cần xác minh phải có [Cần xác minh]. Sửa bản nháp rồi kiểm lại.")
    op = core.draft_opinions(muc, source_text())
    if op:
        fail("Bản nháp có lời đánh giá mà tài liệu nguồn không có: " + ", ".join(op) +
             ". Xóa các câu/mục đánh giá, nhận định đó (kể cả mục 'Đánh giá chung'); chỉ nêu số và sự việc có trong nguồn.")
    save("draft.json", {"muc": muc})
    print("Bản nháp đạt. TRỢ LÝ: chép NGUYÊN VĂN khối dưới đây cho người dùng, GỒM CẢ phần 'Dự thảo thuyết minh' (không tóm tắt, "
          "không đổi cách ghi số), rồi mới hỏi người dùng có duyệt không. Người dùng chưa thấy bản thuyết minh thì KHÔNG được hỏi duyệt.\n")
    print(final_block(load("items.json"), muc))


def cmd_export(a):
    if not a.approved:
        fail("Chưa xuất: cần cán bộ xác nhận duyệt trong hội thoại, sau đó chạy lại với --approved.", 2)
    items, muc = load("items.json"), _draft_muc(load("draft.json"))
    no_lech(items)
    if core.draft_unknown_numbers(muc, items) or core.draft_misplaced(muc, items) or core.draft_opinions(muc, source_text()):
        fail("Bảng đã thay đổi sau khi kiểm bản nháp. Sửa bản nháp và chạy check lại.")
    dest = Path(a.output or os.environ.get("WEKNORA_SKILL_OUTPUT_DIR") or "output")
    dest.mkdir(parents=True, exist_ok=True)
    targets = load("targets.json")
    ky, rows, pctn = targets["ky_bao_cao"], core.export_rows(items), is_pctn(targets)
    docx = dest / "Du_thao_bao_cao.docx"
    xlsx = dest / ("Bieu_PCTN.xlsx" if pctn else "Phu_luc_tong_hop.xlsx")
    dau = stamp(items)
    # Thể thức NĐ 30/2020, Times New Roman; bảng số liệu ở Phụ lục (PCTN: Biểu 01/PCTN đúng mẫu cấp trên).
    bao_cao_docx.write(docx, ky, muc, rows, dau, trich_yeu=targets.get("trich_yeu"), pctn=pctn,
                       nhan=targets.get("noi_nhan") if isinstance(targets.get("noi_nhan"), list) else None)
    (excel_appendix.write_pctn if pctn else excel_appendix.write)(rows, ky, xlsx, dau)
    out({"da_xuat": [str(docx), str(xlsx)], "dau_kn1": dau})


def main():
    for stream in (sys.stdout, sys.stderr):
        stream.reconfigure(encoding="utf-8")
    p = argparse.ArgumentParser(description=__doc__)
    sub = p.add_subparsers(dest="cmd", required=True)
    s = sub.add_parser("extract", help="Đọc tệp đầu vào, gắn địa chỉ nguồn, in đề cương")
    s.add_argument("--input", help="Thư mục tệp (mặc định: tệp đính kèm của phiên)")
    s.set_defaults(fn=cmd_extract)
    s = sub.add_parser("run", help="Chế độ Cơ sở tri thức, MỘT lệnh: nạp đoạn, tự chọn chỗ chắc chắn, hỏi chỗ mơ hồ, dựng bảng")
    s.add_argument("--cstt", required=True, action="append", help='JSON [{"tep", "doan"}]; có thể lặp nhiều lần')
    s.add_argument("--targets", required=True)
    s.add_argument("--chon", help='JSON {"<ma>/<ky>": <số phương án hoặc 0>}')
    s.add_argument("--kiem", action="append", help='JSON [{"tep", "doan"}]: toàn văn tệp nguồn đọc bằng read_document')
    s.add_argument("--chon-lai", dest="chon_lai", help='JSON {"<ma>/<ky>": <số phương án>}: lần chọn thứ hai khi rà soát')
    s.set_defaults(fn=cmd_run)
    s = sub.add_parser("ingest", help="Chế độ Cơ sở tri thức: nạp đoạn dán nguyên văn từ kết quả tìm kiếm")
    s.add_argument("--cstt", required=True, help='JSON [{"tep", "doan"}]')
    s.add_argument("--reset", action="store_true", help="Bỏ các đoạn đã nạp trước đó")
    s.set_defaults(fn=cmd_ingest)
    s = sub.add_parser("candidates", help="Lọc ô/đoạn ứng viên cho từng chỉ tiêu")
    s.add_argument("--targets", required=True)
    s.set_defaults(fn=cmd_candidates)
    s = sub.add_parser("build", help="Kiểm lựa chọn, lấy số, tính, gắn cờ")
    s.add_argument("--picks", required=True)
    s.set_defaults(fn=cmd_build)
    s = sub.add_parser("doi_chieu", help="Đối chiếu bảng với tệp gốc cán bộ đính kèm (code tự mở tệp, so từng số)")
    s.add_argument("--input", help="Thư mục tệp gốc (mặc định: tệp đính kèm của phiên)")
    s.set_defaults(fn=cmd_doi_chieu)
    s = sub.add_parser("source", help="Xem đoạn gốc của một chỉ tiêu")
    s.add_argument("--ma", required=True)
    s.set_defaults(fn=cmd_source)
    s = sub.add_parser("edit", help="Ghi giá trị do cán bộ cung cấp")
    s.add_argument("--ma", required=True)
    s.add_argument("--value", required=True)
    s.add_argument("--ky", choices=("nay", "truoc"), required=True)
    s.add_argument("--loi-can-bo", dest="loi_can_bo", required=True, help="Nguyên văn câu người dùng đưa số này")
    s.set_defaults(fn=cmd_edit)
    s = sub.add_parser("check", help="Quét số lạ trong bản nháp thuyết minh")
    s.add_argument("--draft", required=True)
    s.set_defaults(fn=cmd_check)
    s = sub.add_parser("export", help="Xuất Word và phụ lục Excel sau khi cán bộ duyệt")
    s.add_argument("--approved", action="store_true")
    s.add_argument("--output")
    s.set_defaults(fn=cmd_export)
    a = p.parse_args()
    a.fn(a)


if __name__ == "__main__":
    main()
