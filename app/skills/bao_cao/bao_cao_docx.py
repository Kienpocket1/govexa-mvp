"""Dự thảo báo cáo Word theo thể thức văn bản hành chính (Nghị định 30/2020), phông Times New Roman.

Bố cục theo mẫu báo cáo UBND xã cán bộ cung cấp: đầu văn bản 2 cột (cơ quan | Quốc hiệu), số và địa danh ngày tháng,
tên loại "BÁO CÁO (dự thảo)" + trích yếu, nội dung cỡ 14 căn đều, câu kết "./.", khối Nơi nhận | chữ ký,
bảng số liệu ở Phụ lục (trang riêng). Chỉ trình bày: mọi số đã qua code (bảng) và `kn1 check` (thuyết minh).
"""
import re

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

FONT = "Times New Roman"
CENTER, JUSTIFY, LEFT, RIGHT = (WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.JUSTIFY, WD_ALIGN_PARAGRAPH.LEFT,
                                WD_ALIGN_PARAGRAPH.RIGHT)
# Dòng đầu: cơ quan yêu cầu báo cáo (lấy từ công văn, targets "noi_nhan"); chưa rõ thì để chỗ trống cho cán bộ điền.
NOI_NHAN = ["[Cơ quan yêu cầu báo cáo] (b/c);", "TT Đảng ủy, TT HĐND xã (b/c);", "CT, các PCT UBND xã;",
            "Các bộ phận chuyên môn xã;", "Lưu: VT."]


def noi_nhan(extra=None):
    """extra: cơ quan nhận báo cáo theo công văn (vd. ['Thanh tra thành phố']); thay dòng chỗ trống, giữ các dòng nội bộ."""
    head = [f"{x.strip().rstrip(';').rstrip()}{'' if '(b/c)' in x else ' (b/c)'};" for x in (extra or []) if str(x).strip()]
    return (head or NOI_NHAN[:1]) + NOI_NHAN[1:]
STATUS = {"ok": "Đã đối chiếu", "chua_co": "Chưa có", "can_xac_minh": "Cần xác minh", "da_sua": "Cán bộ đã sửa"}


def _font(run, size, bold=False, italic=False):
    run.font.name, run.font.size, run.bold, run.italic = FONT, Pt(size), bold, italic
    rpr = run._element.get_or_add_rPr()
    fonts = rpr.find(qn("w:rFonts"))
    if fonts is None:
        fonts = OxmlElement("w:rFonts")
        rpr.insert(0, fonts)
    for k in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):  # chữ có dấu tiếng Việt cũng phải Times New Roman
        fonts.set(qn(k), FONT)
    return run


def _para(where, text="", size=14, bold=False, italic=False, align=JUSTIFY, indent=0.0, before=0, after=0):
    p = where.add_paragraph()
    p.alignment = align
    f = p.paragraph_format
    f.first_line_indent, f.space_before, f.space_after, f.line_spacing = Cm(indent), Pt(before), Pt(after), 1.0
    if text:
        _font(p.add_run(text), size, bold, italic)
    return p


def _rule(where, width_cm, cell_width_cm):
    """Gạch ngang ngắn, căn giữa, dưới tên cơ quan / Tiêu ngữ / trích yếu."""
    p = _para(where, align=CENTER)
    side = Cm(max(0.0, (cell_width_cm - width_cm) / 2))
    p.paragraph_format.left_indent = p.paragraph_format.right_indent = side
    border = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    for k, v in (("w:val", "single"), ("w:sz", "6"), ("w:space", "1"), ("w:color", "000000")):
        bottom.set(qn(k), v)
    border.append(bottom)
    p._p.get_or_add_pPr().append(border)
    _font(p.add_run(), 2)
    return p


def _no_borders(table):
    tblpr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement(f"w:{edge}")
        e.set(qn("w:val"), "nil")
        borders.append(e)
    tblpr.append(borders)


def _widths(table, widths):
    table.autofit = False
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    tblw = table._tbl.tblPr.find(qn("w:tblW"))
    if tblw is not None:
        tblw.set(qn("w:type"), "dxa")
        tblw.set(qn("w:w"), str(sum(int(Cm(w).twips) for w in widths)))
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    table._tbl.tblPr.append(layout)
    for col, w in zip(table.columns, widths):
        col.width = Cm(w)
    for row in table.rows:
        for cell, w in zip(row.cells, widths):
            cell.width = Cm(w)


def _cell(cell, text, size=13, bold=False, italic=False, align=CENTER):
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = p.paragraph_format.space_after = Pt(0)
    _font(p.add_run(text), size, bold, italic)
    return p


def _shade(cell, hex_color):
    shd = OxmlElement("w:shd")
    for k, v in (("w:val", "clear"), ("w:color", "auto"), ("w:fill", hex_color)):
        shd.set(qn(k), v)
    cell._tc.get_or_add_tcPr().append(shd)


def _page_number(section):
    """Số trang ở giữa lề trên, từ trang 2 (trang đầu không đánh số)."""
    section.different_first_page_header_footer = True
    p = section.header.paragraphs[0]
    p.alignment = CENTER
    run = _font(p.add_run(), 13)
    for tag, text in (("begin", None), (None, "PAGE"), ("end", None)):
        if tag:
            fld = OxmlElement("w:fldChar")
            fld.set(qn("w:fldCharType"), tag)
            run._r.append(fld)
        else:
            instr = OxmlElement("w:instrText")
            instr.set(qn("xml:space"), "preserve")
            instr.text = text
            run._r.append(instr)


def _nhom(line):
    """1: tên nhóm in hoa của Biểu 01/PCTN; 2: tên nhóm con; 0: đoạn thường."""
    from .rules import PCTN
    key = line.strip().rstrip(".").strip().lower()
    if any(key == r["nhom_cha"].lower() for r in PCTN):
        return 1
    return 2 if any(key == r["nhom"].lower() for r in PCTN) else 0


def _nam(ky):
    m = re.search(r"(20\d\d)", ky or "")
    return m.group(1) if m else "20…"


def write(path, ky, muc, rows, dau=None, xa="Đại Lai", trich_yeu=None, pctn=False, nhan=None):
    """ky: 'tháng 10/2026'; muc: [{tieu_de, noi_dung}] đã qua kn1 check; rows: core.export_rows(items).
    nhan: cơ quan nhận báo cáo theo công văn yêu cầu (dòng đầu Nơi nhận).
    pctn=True: báo cáo phòng, chống tham nhũng, tiêu cực; Phụ lục là Biểu 01/PCTN đúng mẫu cấp trên."""
    trich_yeu = trich_yeu or (f"Kết quả công tác phòng, chống tham nhũng, tiêu cực {ky}" if pctn
                              else f"Tình hình kinh tế - xã hội {ky}")
    d = Document()
    st = d.styles["Normal"]
    st.font.name, st.font.size = FONT, Pt(14)
    st.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), FONT)
    sec = d.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.top_margin, sec.bottom_margin, sec.left_margin, sec.right_margin = Cm(2), Cm(2), Cm(3), Cm(2)
    sec.header_distance = Cm(1)
    _page_number(sec)
    nam = _nam(ky)

    # Đầu văn bản: cơ quan | Quốc hiệu, Tiêu ngữ; Số | địa danh, ngày tháng.
    head = d.add_table(rows=2, cols=2)
    _no_borders(head)
    _widths(head, (6.0, 10.0))
    left, right = head.cell(0, 0), head.cell(0, 1)
    _cell(left, "ỦY BAN NHÂN DÂN", bold=True)
    _font(_para(left, align=CENTER).add_run(f"XÃ {xa.upper()}"), 13, bold=True)
    _rule(left, 2.0, 6.0)
    _cell(right, "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", bold=True)
    _font(_para(right, align=CENTER).add_run("Độc lập - Tự do - Hạnh phúc"), 14, bold=True)
    _rule(right, 5.6, 10.0)
    _cell(head.cell(1, 0), "Số:        /BC-UBND", size=14)
    _cell(head.cell(1, 1), f"{xa}, ngày      tháng      năm {nam}", size=14, italic=True)

    # Tên loại và trích yếu.
    _para(d, "BÁO CÁO (dự thảo)", 15, bold=True, align=CENTER, before=18)
    _para(d, trich_yeu, 14, bold=True, align=CENTER)
    _rule(d, 3.5, 16.0)
    _para(d, after=6)

    # Nội dung: đề mục in đậm, đoạn văn căn đều, thụt đầu dòng.
    for m in muc:
        _para(d, m["tieu_de"].strip(), 14, bold=True, indent=1.0, before=6, after=6)
        head = None
        # '[Cần bổ sung: A] ; [Cần bổ sung: B]' trợ lý hay nối một dòng: mỗi mục một dòng cho dễ đọc
        lines = [y.strip() for x in m["noi_dung"].split("\n") for y in re.split(r"(?<=\])\s*;\s*(?=\[)", x)]
        for line in [x for x in lines if x]:
            nhom = _nhom(line)  # dòng tên nhóm của Biểu 01 (trợ lý chèn làm tiểu mục): in đậm/nghiêng
            if nhom:
                head = line.rstrip(".").strip()
                _para(d, head, 14, bold=nhom == 1, italic=nhom == 2, indent=1.0, after=6)
                continue
            if head and line.lower().startswith(head.lower() + ":"):  # 'Kiến nghị…: Tập thể…' ngay dưới tiểu mục cùng tên
                rest = line[len(head) + 1:].strip()
                line = rest[:1].upper() + rest[1:]
            _para(d, line, 14, indent=1.0, after=6)
    # Câu kết luôn đi cùng khối Nơi nhận/chữ ký (không để khối ký đứng một mình ở trang mới).
    for text, kw in (("(Có phụ lục kèm theo)", dict(bold=True, italic=True, after=6)),
                     (f"Trên đây là báo cáo {trich_yeu[0].lower() + trich_yeu[1:]} của UBND xã {xa}./.", dict(after=12))):
        _para(d, text, 14, indent=1.0, **kw).paragraph_format.keep_with_next = True

    # Nơi nhận | Thẩm quyền ký.
    sign = d.add_table(rows=1, cols=2)
    _no_borders(sign)
    _widths(sign, (8.0, 8.0))
    nn, ky_ten = sign.cell(0, 0), sign.cell(0, 1)
    _cell(nn, "Nơi nhận:", size=12, bold=True, italic=True, align=LEFT)
    for x in noi_nhan(nhan):
        _font(_para(nn, align=LEFT).add_run(f"- {x}"), 11)
    _cell(ky_ten, "TM. ỦY BAN NHÂN DÂN", size=14, bold=True)
    _font(_para(ky_ten, align=CENTER).add_run("CHỦ TỊCH"), 14, bold=True)
    for _ in range(4):
        _para(ky_ten, align=CENTER)
    _font(_para(ky_ten, align=CENTER).add_run("[Họ và tên]"), 14, bold=True)
    trpr = sign.rows[0]._tr.get_or_add_trPr()  # hàng ký không bị cắt ngang trang
    trpr.append(OxmlElement("w:cantSplit"))
    for cell in sign.rows[0].cells:
        for p in cell.paragraphs[:-1]:
            p.paragraph_format.keep_with_next = True

    # Phụ lục: bảng chỉ tiêu (trang riêng).
    brk = _para(d)
    brk.add_run().add_break(WD_BREAK.PAGE)
    _para(d, "Phụ lục", 14, bold=True, align=CENTER)
    if pctn:
        _bieu_pctn(d, ky, rows, dau, xa, nam)
        d.save(str(path))
        return
    _para(d, f"BẢNG TỔNG HỢP CHỈ TIÊU KINH TẾ - XÃ HỘI {ky.upper()}", 14, bold=True, align=CENTER)
    _para(d, f"(Kèm theo Báo cáo số     /BC-UBND ngày    tháng    năm {nam} của UBND xã {xa})", 12, italic=True,
          align=CENTER, after=8)
    head_row = ["STT", "Chỉ tiêu", "Đơn vị", "Kỳ trước", "Kỳ này", "So sánh"]
    t = d.add_table(rows=1 + len(rows), cols=len(head_row))
    t.style = "Table Grid"
    # Cỡ 12; cột số đủ rộng cho '1.528.000.000' và '-103.000.000' trên một dòng.
    _widths(t, (1.2, 4.4, 1.6, 3.0, 3.0, 2.8))
    for c, h in zip(t.rows[0].cells, head_row):
        _cell(c, h, size=12, bold=True)
        _shade(c, "E7E6E6")
    for n, (r, cells) in enumerate(zip(rows, t.rows[1:]), 1):
        vals = [str(n), r["ten"], r.get("don_vi") or "", str(r.get("ky_truoc") or "—"), str(r.get("ky_nay") or "—"),
                str(r.get("so_sanh") or "—")]
        for k, (c, v) in enumerate(zip(cells.cells, vals)):
            _cell(c, v, size=12, align=LEFT if k == 1 else (CENTER if k in (0, 2) else RIGHT))
        if r.get("status") in ("chua_co", "can_xac_minh"):
            _shade(cells.cells[4], "FDEBDC")
    unsure = sum(r.get("status") in ("chua_co", "can_xac_minh") for r in rows)
    if unsure:
        _para(d, f"Ghi chú: ô Kỳ này tô màu cam là {unsure} chỉ tiêu Cần xác minh hoặc Chưa có; trạng thái, nguồn và câu trích "
                 "từng dòng xem trong Phụ lục Excel.", 12, italic=True, before=6)
    if dau:
        _para(d, dau, 11, italic=True, before=4).runs[0].font.color.rgb = RGBColor(0x59, 0x59, 0x59)
    d.save(str(path))


def _bieu_pctn(d, ky, rows, dau, xa, nam):
    """Biểu 01/PCTN: MS | NỘI DUNG | ĐVT | SỐ LIỆU; dòng tên nhóm in đậm, không MS/ĐVT/số (đúng ghi chú của biểu)."""
    from .core import bieu_pctn
    _para(d, "Biểu số: 01/PCTN", 13, bold=True, align=CENTER)
    _para(d, f"TỔNG HỢP KẾT QUẢ VỀ CÔNG TÁC PHÒNG, CHỐNG THAM NHŨNG, TIÊU CỰC {ky.upper()}", 13, bold=True, align=CENTER)
    _para(d, f"(Kèm theo Báo cáo số     /BC-UBND ngày    tháng    năm {nam} của UBND xã {xa})", 12, italic=True,
          align=CENTER, after=8)
    layout = bieu_pctn(rows)
    t = d.add_table(rows=1 + len(layout), cols=4)
    t.style = "Table Grid"
    _widths(t, (1.3, 10.4, 2.2, 2.1))
    for c, h in zip(t.rows[0].cells, ("MS", "NỘI DUNG", "ĐVT", "SỐ LIỆU")):
        _cell(c, h, size=12, bold=True)
        _shade(c, "E7E6E6")
    for (kind, *rest), row in zip(layout, t.rows[1:]):
        if kind != "ct":
            a, b = row.cells[0], row.cells[3]
            merged = a.merge(b)
            _cell(merged, rest[0], size=12, bold=True, italic=kind == "nhom2", align=LEFT)
            continue
        ms, r = rest
        so = "" if r.get("gia_tri") is None else str(r.get("ky_nay"))  # 'Chưa có' -> ô trống
        for k, (c, v) in enumerate(zip(row.cells, (ms, r["ten"], r.get("don_vi") or "", so))):
            _cell(c, v, size=12, align=LEFT if k == 1 else (CENTER if k in (0, 2) else RIGHT))
        if r.get("status") in ("chua_co", "can_xac_minh"):
            _shade(row.cells[3], "FDEBDC")
    unsure = sum(r.get("status") in ("chua_co", "can_xac_minh") for r in rows)
    if unsure:
        _para(d, f"Ghi chú: ô SỐ LIỆU tô màu cam là {unsure} chỉ tiêu Cần xác minh hoặc Chưa có (ô trống = chưa có số liệu nguồn, "
                 "cán bộ bổ sung hoặc ghi 0); nguồn từng dòng xem sheet \"Kiem tra nguon\" trong tệp Excel.", 12, italic=True, before=6)
    if dau:
        _para(d, dau, 11, italic=True, before=4).runs[0].font.color.rgb = RGBColor(0x59, 0x59, 0x59)
