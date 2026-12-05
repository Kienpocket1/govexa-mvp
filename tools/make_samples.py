"""Sinh bộ dữ liệu GIẢ cho KN1, đáp án kiểm thử và mẫu Word."""
import json
import random
from pathlib import Path

import pymupdf as fitz
import openpyxl
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt
from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "data" / "samples" / "bao_cao_T10"
FONT = "C:/Windows/Fonts/times.ttf"


def de_cuong():
    d = Document()
    d.add_heading("ĐỀ CƯƠNG BÁO CÁO TÌNH HÌNH KINH TẾ - XÃ HỘI", 1)
    d.add_paragraph("(Dữ liệu giả lập phục vụ trình diễn)")
    d.add_paragraph("Kỳ báo cáo: tháng 10/2026, số liệu từ ngày 01/10/2026 đến ngày 31/10/2026.")
    d.add_paragraph("Hạn nộp: 05/11/2026.")
    for line in ["I. Cải cách hành chính", "1. Hồ sơ TTHC tiếp nhận", "2. Tỷ lệ hồ sơ giải quyết đúng hạn",
                 "II. Văn hóa - Xã hội", "1. Lượt khám BHYT trạm y tế", "2. Kinh phí chi trả trợ cấp",
                 "III. Kinh tế", "1. Diện tích lúa vụ mùa",
                 "IV. Đất đai - Xây dựng", "1. Vi phạm trật tự xây dựng phát hiện"]:
        d.add_paragraph(line)
    d.save(OUT / "De_cuong_BC_thang_10.docx")


def vhxh():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.merge_cells("A1:D1")
    ws["A1"] = "BIỂU TỔNG HỢP TTHC VÀ AN SINH THÁNG 10/2026 (DỮ LIỆU GIẢ LẬP)"
    ws["A3"] = "Bộ phận: Văn hóa - Xã hội"
    ws["A6"], ws["B6"], ws["C6"], ws["D6"] = "STT", "Chỉ tiêu", "Tháng 10", "Đơn vị tính"
    rows = [(1, "Hồ sơ tồn kỳ trước", 15, "hồ sơ"), (2, "Tổng hồ sơ tiếp nhận", 438, "hồ sơ"),
            (3, "Hồ sơ giải quyết đúng hạn", 431, "hồ sơ"), (4, "Kinh phí chi trả trợ cấp", None, "triệu đồng")]
    for i, r in enumerate(rows, start=7):
        for j, v in enumerate(r, start=1):
            ws.cell(i, j, v)
    s2 = wb.create_sheet("Sheet2")
    s2["A1"] = "Y tế - Giáo dục tháng 10/2026"
    s2["A3"], s2["B3"], s2["C3"], s2["D3"] = "STT", "Chỉ tiêu", "Đơn vị tính", "Tháng 10"
    s2["A4"], s2["B4"], s2["C4"], s2["D4"] = 1, "Lượt khám chữa bệnh bảo hiểm y tế", "lượt", 1264
    s2["A5"], s2["B5"], s2["C5"], s2["D5"] = 2, "Lượt tiêm chủng mở rộng", "lượt", 96
    wb.save(OUT / "VHXH_T10.xlsx")


def dia_chinh():
    d = Document()
    d.add_heading("BÁO CÁO CÔNG TÁC ĐỊA CHÍNH - XÂY DỰNG THÁNG 10/2026", 1)
    d.add_paragraph("(Dữ liệu giả lập phục vụ trình diễn)")
    d.add_paragraph("I. Công tác quản lý đất đai")
    d.add_paragraph("I.1. Đã tiếp nhận và luân chuyển hồ sơ đất đai đúng quy định.")
    d.add_paragraph("II. Công tác trật tự xây dựng")
    d.add_paragraph("II.2. Trong tháng phát hiện 09 trường hợp vi phạm trật tự xây dựng, tăng 06 trường hợp so với tháng 9.")
    d.save(OUT / "DiaChinh_T10.docx")


def _page_image(lines):
    random.seed(7)
    img = Image.new("L", (1240, 1754), 250)
    draw = ImageDraw.Draw(img)
    font = ImageFont.truetype(FONT, 34)
    y = 140
    for line in lines:
        draw.text((130, y), line, font=font, fill=30)
        y += 62
    for _ in range(2500):
        img.putpixel((random.randrange(1240), random.randrange(1754)), random.randrange(150, 235))
    return img.rotate(0.4, fillcolor=250).convert("RGB")


def kinh_te_scan():
    pages = [
        ["ỦY BAN NHÂN DÂN XÃ ĐẠI LAI", "BỘ PHẬN KINH TẾ", "", "BÁO CÁO TÌNH HÌNH SẢN XUẤT THÁNG 10/2026",
         "(Dữ liệu giả lập phục vụ trình diễn)", "", "Bộ phận Kinh tế báo cáo kết quả sản xuất trong tháng như sau."],
        ["I. Sản xuất nông nghiệp", "", "I.1. Tổng diện tích gieo cấy lúa vụ mùa toàn xã đạt 186,5 ha,",
         "đạt kế hoạch được giao.", "", "I.2. Công tác phòng trừ sâu bệnh được triển khai đúng lịch."],
    ]
    doc = fitz.open()
    for lines in pages:
        tmp = OUT / "_page.png"
        _page_image(lines).save(tmp)
        page = doc.new_page(width=595, height=842)
        page.insert_image(page.rect, filename=str(tmp))
        tmp.unlink()
    doc.save(OUT / "KinhTe_T10_scan.pdf")
    doc.close()


def bc_ky_truoc():
    d = Document()
    d.add_heading("BÁO CÁO TÌNH HÌNH KINH TẾ - XÃ HỘI THÁNG 9/2026", 1)
    d.add_paragraph("(Dữ liệu giả lập phục vụ trình diễn)")
    rows = [("Chỉ tiêu", "Đơn vị tính", "Tháng 9"), ("Hồ sơ TTHC tiếp nhận", "hồ sơ", "412"),
            ("Tỷ lệ hồ sơ giải quyết đúng hạn", "%", "97,1%"), ("Lượt khám BHYT trạm y tế", "lượt", "1.208"),
            ("Diện tích lúa vụ mùa", "ha", "—"), ("Vi phạm trật tự xây dựng phát hiện", "trường hợp", "3"),
            ("Kinh phí chi trả trợ cấp", "triệu đồng", "342")]
    t = d.add_table(rows=len(rows), cols=3)
    t.style = "Table Grid"
    for i, row in enumerate(rows):
        for j, v in enumerate(row):
            t.cell(i, j).text = v
    d.save(OUT / "BC_T09.docx")


def _center(d, text, bold=False, size=13):
    p = d.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text)
    r.bold, r.font.size, r.font.name = bold, Pt(size), "Times New Roman"


def template():
    d = Document()
    _center(d, "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", True)
    _center(d, "Độc lập - Tự do - Hạnh phúc", True)
    _center(d, "ỦY BAN NHÂN DÂN XÃ ĐẠI LAI")
    _center(d, "Số:      /BC-UBND")
    _center(d, "DỰ THẢO - CHỜ CÁN BỘ KIỂM TRA, CHƯA BAN HÀNH", True, 12)
    _center(d, "BÁO CÁO", True, 14)
    _center(d, "Tình hình kinh tế - xã hội {{ ky }}", True)
    d.add_paragraph("{% for m in muc %}")
    d.add_paragraph("{{ m.tieu_de }}")
    d.add_paragraph("{{ m.noi_dung }}")
    d.add_paragraph("{% endfor %}")
    _center(d, "BẢNG TỔNG HỢP CHỈ TIÊU", True)
    t = d.add_table(rows=4, cols=5)
    t.style = "Table Grid"
    for j, h in enumerate(["Chỉ tiêu", "Đơn vị", "Kỳ trước", "Kỳ này", "So sánh"]):
        t.cell(0, j).text = h
    t.cell(1, 0).text = "{%tr for r in rows %}"
    for j, v in enumerate(["{{ r.ten }}", "{{ r.don_vi }}", "{{ r.ky_truoc }}", "{% cellbg r.bg %}{{ r.ky_nay }}", "{{ r.so_sanh }}"]):
        t.cell(2, j).text = v
    t.cell(3, 0).text = "{%tr endfor %}"
    d.add_paragraph("Nguồn số liệu chi tiết xem Phụ lục Excel. Việc ký, phát hành thực hiện trên hệ thống quản lý văn bản hiện hành.")
    d.save(ROOT / "app" / "skills" / "bao_cao" / "template.docx")


EXPECTED = {
    "tthc_tiep_nhan": {"ky_truoc": "412", "ky_nay": "438", "so_sanh": "+26", "status": "ok", "nguon": "VHXH_T10.xlsx · Sheet1!C8"},
    "tthc_dung_han": {"ky_truoc": "97,1%", "ky_nay": "98,4%", "so_sanh": "+1,3 điểm %", "status": "ok", "nguon": "Sheet1!C9"},
    "kham_bhyt": {"ky_truoc": "1.208", "ky_nay": "1.264", "so_sanh": "+56", "status": "ok", "nguon": "VHXH_T10.xlsx · Sheet2!D4"},
    "dien_tich_lua": {"ky_truoc": "—", "ky_nay": "186,5", "so_sanh": "—", "status": "can_xac_minh", "nguon": "KinhTe_T10_scan.pdf · tr.2"},
    "vi_pham_xd": {"ky_truoc": "3", "ky_nay": "9", "so_sanh": "+6", "status": "can_xac_minh", "nguon": "DiaChinh_T10.docx · mục II.2"},
    "kinh_phi_tro_cap": {"ky_truoc": "342", "ky_nay": "Chưa có", "so_sanh": "—", "status": "chua_co", "nguon": "Thiếu dữ liệu"},
}

if __name__ == "__main__":
    OUT.mkdir(parents=True, exist_ok=True)
    de_cuong(), vhxh(), dia_chinh(), kinh_te_scan(), bc_ky_truoc(), template()
    (ROOT / "tests" / "expected_bao_cao.json").write_text(json.dumps(EXPECTED, ensure_ascii=False, indent=2), encoding="utf-8")
    print(len(list(OUT.iterdir())), "files")
