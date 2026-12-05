#!/usr/bin/env python3
"""KN3 - Chuẩn bị buổi tiếp công dân: đọc hồ sơ, kiểm câu trích, dựng hồ sơ tóm tắt, dòng thời gian, vấn đề cần lưu ý.

Trợ lý AI chỉ chọn câu trích và viết mô tả ngắn; ngày, số văn bản, số lần, số ngày do script này đọc và tính.
"""
import argparse
import json
import os
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

from app import readers  # noqa: E402
from app.skills.tiep_cong_dan import core  # noqa: E402
from app.skills.tiep_cong_dan.rules import MAU_BIEN_BAN_NOTE, RULE_NOTE  # noqa: E402

WORK = Path(os.environ.get("KN3_WORK_DIR", ".kn3"))
EXTS = (".docx", ".xlsx", ".pdf")
BEGIN, END = "<<<HIEN_THI_NGUYEN_VAN", "HIEN_THI_NGUYEN_VAN>>>"
PICKS_HELP = ('Ghi picks.json {"ho_so": [{"truong", "ma_doan", "quote"}], "su_kien": [{"loai", "ma_doan", "quote", "mo_ta"}], '
              '"van_de": [{"ma_doan", "quote", "mo_ta"}]} rồi chạy kn3 build --picks picks.json.')
BB_HELP = ('Ghi bien_ban.json {"muc": [{"truong", "ma_doan", "quote", "noi_dung"}], '
           '"viec_sau_tiep": [{"ma_doan", "quote", "viec", "nguoi"}]} rồi chạy kn3 bien_ban --picks bien_ban.json.')


FULL_CMD = '"$WEKNORA_SKILL_DIR/.venv/bin/python" "$WEKNORA_SKILL_DIR/scripts/kn3.py"'
CMD_NOTE = f"(Trong thông báo này, 'kn3 <lệnh>' nghĩa là gõ đủ: {FULL_CMD} <lệnh>. Không có lệnh 'kn3' trong PATH.)"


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


def out(data):
    print(json.dumps(data, ensure_ascii=False, indent=1))


def show_candidates(chunks, extra=None):
    out({**(extra or {}), "doan": core.candidates(chunks), "truong_ho_so": core.TRUONG,
         "loai_su_kien": list(core.LOAI_SU_KIEN), "huong_dan": PICKS_HELP + " " + CMD_NOTE})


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
    show_candidates(chunks, {"tep": [f["name"] for f in files], "trang_scan_can_chep": pending})


def cmd_ingest(a):
    session = os.environ.get("WEKNORA_SESSION_INPUT_DIR")
    if session and Path(session).is_dir() and any(p.suffix.lower() in EXTS for p in Path(session).rglob("*")):
        fail("Phiên có tệp đính kèm: chạy kn3 extract (code tự đọc tệp gốc). KHÔNG dùng ingest, KHÔNG tự đọc tệp.")
    try:
        raw = json.loads(Path(a.cstt).read_text(encoding="utf-8"))
    except (OSError, ValueError) as e:
        fail(f"Không đọc được JSON {a.cstt}: {e}")
    if not isinstance(raw, list) or not all(isinstance(d, dict) and str(d.get("tep") or "").strip()
                                            and str(d.get("doan") or "").strip() for d in raw):
        fail('--cstt cần danh sách [{"tep": "<tên tệp trong CSTT>", "doan": "<nguyên văn đoạn tìm được>"}].')
    la = sorted({d["tep"] for d in raw if not re.search(r"\.(docx?|pdf|xlsx?|txt|md)$", d["tep"].strip(), re.I)})
    if la:  # tài liệu trong Cơ sở tri thức luôn có đuôi tệp; không có đuôi = trợ lý đang nạp ghi chép buổi tiếp nhầm lệnh
        fail(f"'tep' {', '.join(la)} không phải tên tệp trong Cơ sở tri thức. Ghi chép buổi tiếp do cán bộ dán vào chat: "
             "ghi NGUYÊN VĂN vào ghi_chep.txt rồi chạy kn3 ghi_chep --file ghi_chep.txt, sau đó kn3 bien_ban (mục B của SKILL.md). "
             "KHÔNG dùng ingest cho ghi chép.")
    old = json.loads((WORK / "chunks.json").read_text(encoding="utf-8")) if (WORK / "chunks.json").exists() and not a.reset else []
    known = {(c["meta"]["file"], c["text"]) for c in old}
    chunks = old + [c for c in readers.read_cstt(raw) if (c["meta"]["file"], c["text"]) not in known]
    for i, c in enumerate(chunks):
        c["id"] = i
    save("chunks.json", chunks)
    show_candidates(chunks, {"luu_y": "Đoạn từ Cơ sở tri thức luôn Cần xác minh (chưa đối chiếu tệp gốc)."})


def table(head, rows):
    cell = lambda v: core.mask(v if v is not None else "").replace("|", "\\|").replace("\n", " ")
    return "\n".join(["| " + " | ".join(head) + " |", "|" + "---|" * len(head)]
                     + ["| " + " | ".join(map(cell, r)) + " |" for r in rows])


def block(state):
    v = core.view(state)
    st = lambda r: core.STATUS[r["status"]]
    allr = v["ho_so"] + v["su_kien"] + v["van_de"]
    count = {k: sum(r["status"] == k for r in allr) for k in core.STATUS}
    parts = ["TRỢ LÝ: trả lời người dùng bằng cách CHÉP NGUYÊN VĂN mọi dòng giữa hai dòng đánh dấu dưới đây (giữ đủ 3 bảng, "
             "cột Nguồn, Trạng thái và dòng Dấu KN3). KHÔNG dựng lại bảng, KHÔNG thêm nhận định, KHÔNG đề xuất hướng giải quyết. "
             "Sau khối CHỈ một câu hỏi bước tiếp theo. KHÔNG viết thêm mục 'Những điểm cần lưu ý', tóm tắt, nhắc lại hay giải thích nào: bảng Vấn đề cần lưu ý ở trên đã là phần đó.",
             BEGIN, "### 1. Hồ sơ tóm tắt", "",
             table(["Dòng", "Mục", "Nội dung", "Nguồn", "Trạng thái"],
                   [(r["id"], r["ten"], r["gia_tri"], r["nguon"], st(r)) for r in v["ho_so"]]),
             "", "### 2. Dòng thời gian", "",
             table(["Dòng", "Ngày", "Sự kiện", "Số văn bản", "Nguồn", "Trạng thái"],
                   [(r["id"], r["ngay"], r["mo_ta"], r["so_vb"] or "—", r["nguon"], st(r)) for r in v["su_kien"]])
             if v["su_kien"] else "Chưa có sự kiện nào có ngày.",
             "", "### 3. Vấn đề cần lưu ý", "",
             table(["Dòng", "Vấn đề", "Nguồn", "Trạng thái", "Ghi chú"],
                   [(r["id"], r["gia_tri"], r["nguon"], st(r), r["note"]) for r in v["van_de"]])
             if v["van_de"] else "Không có.",
             "", "**Tóm tắt trạng thái:** " + " · ".join(f"{core.STATUS[k]}: {n}" for k, n in count.items() if n) + ".",
             "Ngày và số văn bản do KN3 đọc từ câu trích. CCCD, số điện thoại đã được che. "
             "Xem câu trích nguyên văn một dòng: hỏi \"nguồn dòng <mã dòng>\"."]
    if any(r["note"] == RULE_NOTE for r in v["van_de"]):
        parts.append(f"**Lưu ý:** {RULE_NOTE}")
    parts += [f"**{core.stamp(v)}** (bảng không có dấu này là bảng KHÔNG qua kiểm tra KN3)", END]
    return "\n".join(parts)


def cmd_build(a):
    try:
        picks = json.loads(Path(a.picks).read_text(encoding="utf-8"))
    except (OSError, ValueError) as e:
        fail(f"Không đọc được JSON {a.picks}: {e}")
    if not isinstance(picks, dict):
        fail(PICKS_HELP)
    try:
        state = core.build(load("chunks.json"), picks)
    except ValueError as e:
        fail("picks chưa đạt, sửa đúng các mục sau rồi chạy lại (KHÔNG tự lập bảng):\n- " + "\n- ".join(e.args[0]))
    save("state.json", state)
    print(block(state))


def cmd_source(a):
    rows = []
    if (WORK / "state.json").exists():
        v = core.view(load("state.json"))
        rows += v["ho_so"] + v["su_kien"] + v["van_de"]
    if (WORK / "bien_ban.json").exists():
        bb = load("bien_ban.json")
        rows += bb["muc"] + bb["viec"]
    r = next((r for r in rows if r["id"].lower() == a.dong.strip().lower()), None)
    if r is None:
        fail(f"Không có dòng {a.dong}.")
    chunks = load("chunks.json")
    out({"dong": r["id"], "trang_thai": core.STATUS[r["status"]], "nguon": r["nguon"], "cau_trich": core.mask(r["quote"] or ""),
         "doan_goc": core.mask(chunks[r["chunk_id"]]["text"]) if r["chunk_id"] is not None else None, "ghi_chu": r["note"]})


def cmd_edit(a):
    state = load("state.json")
    try:
        core.apply_edit(state, a.dong, a.value, a.loi_can_bo)
    except KeyError:
        fail(f"Không có dòng {a.dong} (chỉ sửa dòng H.. hoặc S..).")
    except ValueError as e:
        fail(str(e))
    save("state.json", state)
    print(block(state))


def docx_table(d, head, rows):
    t = d.add_table(rows=1, cols=len(head))
    t.style = "Table Grid"
    for c, h in zip(t.rows[0].cells, head):
        c.text = h
    for row in rows:
        for c, x in zip(t.add_row().cells, row):
            c.text = core.mask(x)


def save_docx(d, a, name, dau):
    dest = Path(a.output or os.environ.get("WEKNORA_SKILL_OUTPUT_DIR") or "output")
    dest.mkdir(parents=True, exist_ok=True)
    path = dest / name
    d.save(str(path))
    out({"da_xuat": [str(path)], "dau_kn3": dau})


def cmd_export(a):
    if not a.approved:
        fail("Chưa xuất: cần cán bộ xác nhận duyệt trong hội thoại, sau đó chạy lại với --approved.", 2)
    from docx import Document
    bb, st = WORK / "bien_ban.json", WORK / "state.json"
    # Trợ lý hay quên --bien-ban: không ghi cờ thì xuất bảng cán bộ vừa duyệt (biên bản nếu làm sau hồ sơ chuẩn bị).
    latest_bb = bb.exists() and (not st.exists() or bb.stat().st_mtime >= st.stat().st_mtime)
    if a.bien_ban or (latest_bb and not a.ho_so):
        return export_bien_ban(a, Document(str(MAU_BIEN_BAN)))
    v = core.view(load("state.json"))
    st = lambda r: core.STATUS[r["status"]]
    d = Document()
    d.add_heading("HỒ SƠ CHUẨN BỊ TIẾP CÔNG DÂN", 1)
    d.add_paragraph("(Bản do GOVEXA KN3 lập từ hồ sơ, cán bộ đã duyệt. Mẫu GIẢ ĐỊNH, chưa theo mẫu của đơn vị.)")
    for title, head, rows in [
            ("1. Hồ sơ tóm tắt", ["Mục", "Nội dung", "Nguồn", "Trạng thái"],
             [(r["ten"], r["gia_tri"], r["nguon"], st(r)) for r in v["ho_so"]]),
            ("2. Dòng thời gian", ["Ngày", "Sự kiện", "Số văn bản", "Nguồn", "Trạng thái"],
             [(r["ngay"], r["mo_ta"], r["so_vb"] or "—", r["nguon"], st(r)) for r in v["su_kien"]]),
            ("3. Vấn đề cần lưu ý", ["Vấn đề", "Nguồn", "Trạng thái", "Ghi chú"],
             [(r["gia_tri"], r["nguon"], st(r), r["note"]) for r in v["van_de"]])]:
        d.add_heading(title, 2)
        docx_table(d, head, rows)
    dau = core.stamp(v)
    d.add_paragraph(dau)
    save_docx(d, a, "Ho_so_chuan_bi_tiep_cong_dan.docx", dau)


# ---- Sau buổi tiếp ----

def cmd_ghi_chep(a):
    path = Path(a.file)
    if not path.is_file():
        fail(f"Không thấy tệp ghi chép {path}. Ghi NGUYÊN VĂN ghi chép cán bộ dán vào chat thành tệp .txt rồi chạy lại.")
    if path.suffix.lower() == ".docx":
        from docx import Document
        text = "\n".join(p.text for p in Document(str(path)).paragraphs)
    else:
        text = path.read_text(encoding="utf-8")
    old = json.loads((WORK / "chunks.json").read_text(encoding="utf-8")) if (WORK / "chunks.json").exists() else []
    old = [c for c in old if not c["meta"].get("ghi_chep")]  # nạp lại ghi chép thì thay bản cũ
    notes = core.read_notes(text)
    if not notes:
        fail("Tệp ghi chép rỗng.")
    chunks = old + notes
    for i, c in enumerate(chunks):
        c["id"] = i
    save("chunks.json", chunks)
    out({"doan": core.candidates(notes), "muc_bien_ban": core.MUC_BB, "huong_dan": BB_HELP + " " + CMD_NOTE})


def bb_block(bb):
    st = lambda r: core.STATUS[r["status"]]
    count = {k: sum(r["status"] == k for r in bb["muc"] + bb["viec"]) for k in core.STATUS}
    return "\n".join([
        "TRỢ LÝ: trả lời người dùng bằng cách CHÉP NGUYÊN VĂN mọi dòng giữa hai dòng đánh dấu dưới đây (giữ đủ 2 bảng, "
        "cột Nguồn, Trạng thái và dòng Dấu KN3). KHÔNG dựng lại, KHÔNG thêm kết luận, KHÔNG thêm việc. "
        "Sau khối CHỈ một câu hỏi: cán bộ có duyệt dự thảo không.",
        BEGIN, "### Dự thảo biên bản tiếp công dân", "",
        table(["Dòng", "Mục", "Nội dung", "Nguồn", "Trạng thái"],
              [(r["id"], r["ten"], r["gia_tri"], r["nguon"], st(r)) for r in bb["muc"]]),
        "", "### Việc sau tiếp", "",
        table(["Dòng", "Việc", "Người/bộ phận thực hiện", "Hạn", "Nguồn", "Trạng thái", "Ghi chú"],
              [(r["id"], r["viec"], r["nguoi"], r["han"], r["nguon"], st(r), r["note"]) for r in bb["viec"]])
        if bb["viec"] else "Ghi chép không có việc sau tiếp.",
        "", "**Tóm tắt trạng thái:** " + " · ".join(f"{core.STATUS[k]}: {n}" for k, n in count.items() if n) + ".",
        "Hạn do KN3 đọc từ câu trích. CCCD, số điện thoại đã được che. Xem câu trích một dòng: hỏi \"nguồn dòng <mã dòng>\".",
        f"**Lưu ý:** {MAU_BIEN_BAN_NOTE}",
        f"**{core.stamp_bien_ban(bb)}** (bảng không có dấu này là bảng KHÔNG qua kiểm tra KN3)", END])


def cmd_bien_ban(a):
    try:
        picks = json.loads(Path(a.picks).read_text(encoding="utf-8"))
    except (OSError, ValueError) as e:
        fail(f"Không đọc được JSON {a.picks}: {e}")
    if not isinstance(picks, dict):
        fail(BB_HELP)
    state = load("state.json") if (WORK / "state.json").exists() else None
    try:
        bb = core.build_bien_ban(load("chunks.json"), picks, state)
    except ValueError as e:
        fail("bien_ban.json chưa đạt, sửa đúng các mục sau rồi chạy lại (KHÔNG tự lập biên bản):\n- " + "\n- ".join(e.args[0]))
    save("bien_ban.json", bb)
    print(bb_block(bb))


MAU_BIEN_BAN = Path(core.__file__).with_name("mau_bien_ban.docx")  # mẫu biên bản tiếp công dân (Word) cán bộ cung cấp


def _write(p, label, value):
    """Ghi lại một đoạn của mẫu: nhãn in đậm (nếu có) + nội dung, giữ cỡ chữ 14 của mẫu."""
    from docx.shared import Pt
    for r in list(p.runs):
        r._r.getparent().remove(r._r)
    if label:
        r = p.add_run(label)
        r.bold, r.font.size = True, Pt(14)
    r = p.add_run(value)
    r.font.size = Pt(14)


def _times_new_roman(d):
    """Mọi chữ trong biên bản (đoạn, bảng quốc hiệu/ký tên, kiểu chữ) dùng Times New Roman, kể cả chữ có dấu tiếng Việt."""
    from docx.oxml.ns import qn

    def setf(font, rpr):
        font.name = "Times New Roman"
        rf = rpr.get_or_add_rFonts()
        for k in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
            rf.set(qn(k), "Times New Roman")
    for st in d.styles:
        if st.type in (1, 2):  # kiểu đoạn và kiểu ký tự
            setf(st.font, st.element.get_or_add_rPr())
    paras = list(d.paragraphs) + [p for t in d.tables for row in t.rows for c in row.cells for p in c.paragraphs]
    for p in paras:
        for r in p.runs:
            setf(r.font, r._r.get_or_add_rPr())
    # Times New Roman rộng hơn phông của mẫu: quốc hiệu cỡ 12 cho khỏi xuống dòng (theo cách trình bày văn bản hành chính),
    # dòng chấm căn trái cho khỏi bị dàn đều chữ.
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt
    from docx.shared import Cm
    t = d.tables[0]
    t.autofit = False
    for col, w in zip(t.columns, (Cm(6.2), Cm(10.6))):
        col.width = w
    for row in t.rows:  # cột quốc hiệu đủ rộng cho "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM" trên một dòng
        for c, w in zip(row.cells, (Cm(6.2), Cm(10.6))):
            c.width = w
    for c in t.rows[0].cells:
        for q in c.paragraphs:
            for r in q.runs:
                r.font.size = Pt(12)
    for q in d.paragraphs:
        if "……" in q.text:
            q.alignment = WD_ALIGN_PARAGRAPH.LEFT


NHAN_RE = re.compile(r"(?i)^\s*(thời gian|địa điểm|người tiếp|công dân|địa chỉ|tài liệu|nội dung|ý kiến)[^:.]{0,30}:\s*")


def _bo_nhan(v):
    """Trợ lý hay viết lại nhãn ('Thời gian: 8h30...'): mẫu đã có nhãn, bỏ đi để không lặp."""
    v = re.sub(r"(?i)^\s*tôi tên là\s+", "", NHAN_RE.sub("", v)).strip()
    return v[:1].upper() + v[1:]


def export_bien_ban(a, d):
    """Điền dự thảo vào mẫu biên bản. Mục ghi chép không có: giữ dấu chấm của mẫu để cán bộ điền tay."""
    if not (WORK / "bien_ban.json").exists():
        fail("Chưa có biên bản để xuất. Làm đúng mục B của SKILL.md: ghi NGUYÊN VĂN ghi chép vào ghi_chep.txt → "
             "kn3 ghi_chep --file ghi_chep.txt → ghi bien_ban.json → kn3 bien_ban --picks bien_ban.json → chép khối có Dấu KN3 "
             "cho cán bộ duyệt → kn3 export --approved --bien-ban. KHÔNG tự viết dự thảo, KHÔNG dùng Dấu KN3 của bảng khác.")
    bb = load("bien_ban.json")
    val = {r["truong"]: _bo_nhan(core.mask(r["gia_tri"])) for r in bb["muc"] if r["status"] != "chua_co"}
    viec = "; ".join(f'giao {r["nguoi"]} {r["viec"][0].lower() + r["viec"][1:]}' + (f' (hạn {r["han"]})' if r["han"] != "Chưa có" else "")
                     for r in bb["viec"] if r["nguoi"] != "Chưa có") or ""
    chu_tri = " ".join(x for x in (val.get("y_kien", ""), (viec[0].upper() + viec[1:] + ".") if viec else "") if x)
    dc = val.get("dia_chi", "")
    cd = val.get("cong_dan", "")
    if dc and NHAN_RE.sub("", dc).strip(" .").lower() in cd.lower():
        dc = ""  # mục Công dân đã ghi địa chỉ
    nguoi = ", ".join(x for x in (cd, dc[:1].lower() + dc[1:]) if x)
    ps = d.paragraphs
    find = lambda head: next((i for i, q in enumerate(ps) if q.text.strip().startswith(head)), None)
    inline = {"1. Thời gian": val.get("thoi_gian"), "2. Địa điểm": val.get("dia_diem"), "3. Chủ trì": val.get("nguoi_tiep")}
    for head, v in inline.items():
        i = find(head)
        if i is not None and v:
            _write(ps[i], head + ": ", v)
    # Mục có dòng chấm ở đoạn ngay sau nhãn.
    block = [("6. Người được tiếp", nguoi), ("7. Nội dung làm việc", val.get("trinh_bay")),
             ("2. Ý kiến của ông", " ".join(x for x in (val.get("trinh_bay"),
                                                       f'Tài liệu cung cấp: {val["tai_lieu"]}' if val.get("tai_lieu") else "") if x)),
             ("3. Ý kiến của người chủ trì", chu_tri)]
    for head, v in block:
        i = find(head)
        if i is not None and v and i + 1 < len(ps):
            _write(ps[i + 1], "", v)
            if head.startswith("2. Ý kiến") and i + 2 < len(ps) and set(ps[i + 2].text.strip()) <= set("….. "):
                _write(ps[i + 2], "", "")  # mẫu có 2 dòng chấm cho mục này
    for c in d.tables[0].rows[0].cells:  # tên đơn vị trong quốc hiệu
        for q in c.paragraphs:
            if "PHƯỜNG – XÃ" in q.text:
                _write(q, "XÃ ĐẠI LAI", "")
    dau = core.stamp_bien_ban(bb)
    q = d.add_paragraph()
    _write(q, "", f"(Dự thảo do GOVEXA KN3 lập từ ghi chép, cán bộ đã duyệt; mục để trống: cán bộ điền tay. {dau})")
    q.runs[0].italic = True
    _times_new_roman(d)
    save_docx(d, a, "Bien_ban_tiep_cong_dan.docx", dau)


def main():
    for stream in (sys.stdout, sys.stderr):
        stream.reconfigure(encoding="utf-8")
    p = argparse.ArgumentParser(description=__doc__)
    sub = p.add_subparsers(dest="cmd", required=True)
    s = sub.add_parser("extract", help="Đọc tệp hồ sơ đính kèm, in các đoạn kèm ngày và số văn bản")
    s.add_argument("--input", help="Thư mục tệp (mặc định: tệp đính kèm của phiên)")
    s.set_defaults(fn=cmd_extract)
    s = sub.add_parser("ingest", help="Nạp đoạn dán nguyên văn từ Cơ sở tri thức")
    s.add_argument("--cstt", required=True, help='JSON [{"tep", "doan"}]')
    s.add_argument("--reset", action="store_true", help="Bỏ các đoạn đã nạp trước đó")
    s.set_defaults(fn=cmd_ingest)
    s = sub.add_parser("build", help="Kiểm câu trích, dựng 3 bảng")
    s.add_argument("--picks", required=True)
    s.set_defaults(fn=cmd_build)
    s = sub.add_parser("source", help="Xem câu trích và đoạn gốc của một dòng")
    s.add_argument("--dong", required=True)
    s.set_defaults(fn=cmd_source)
    s = sub.add_parser("edit", help="Ghi giá trị do cán bộ cung cấp")
    s.add_argument("--dong", required=True)
    s.add_argument("--value", required=True)
    s.add_argument("--loi-can-bo", dest="loi_can_bo", required=True, help="Nguyên văn câu người dùng")
    s.set_defaults(fn=cmd_edit)
    s = sub.add_parser("ghi_chep", help="Sau buổi tiếp: nạp ghi chép của cán bộ (.txt nguyên văn hoặc .docx)")
    s.add_argument("--file", required=True)
    s.set_defaults(fn=cmd_ghi_chep)
    s = sub.add_parser("bien_ban", help="Kiểm câu trích, dựng dự thảo biên bản và việc sau tiếp")
    s.add_argument("--picks", required=True)
    s.set_defaults(fn=cmd_bien_ban)
    s = sub.add_parser("export", help="Xuất Word sau khi cán bộ duyệt")
    s.add_argument("--approved", action="store_true")
    s.add_argument("--bien-ban", dest="bien_ban", action="store_true", help="Xuất biên bản thay cho hồ sơ chuẩn bị")
    s.add_argument("--ho-so", dest="ho_so", action="store_true", help="Xuất hồ sơ chuẩn bị (mặc định: bảng làm gần nhất)")
    s.add_argument("--output")
    s.set_defaults(fn=cmd_export)
    a = p.parse_args()
    a.fn(a)


if __name__ == "__main__":
    main()
