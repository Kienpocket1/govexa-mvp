"""Sinh bộ dữ liệu GIẢ cỡ lớn để đo độ tin cậy khi MSagent đọc số qua Cơ sở tri thức (Đường 2).

3 tháng (T08, T09, T10) x 6 bộ phận + đề cương T10 + 1 bản nháp sai số = 20 tệp.
Bẫy: cùng chỉ tiêu ở nhiều tháng, Excel có cột Dự toán/Lũy kế/Cùng kỳ, tên gần giống
(lượt khám chung vs BHYT, hồ sơ đất đai vs hồ sơ TTHC), số "ước/trên", số nhiễu (thôn, ngày).

Chạy: python tools/make_big_samples.py  ->  data/samples/big_T10/ và data/samples/big_T10/_dap_an.json
"""
import json
import random
from pathlib import Path

import openpyxl
import pymupdf as fitz
from docx import Document
from PIL import Image, ImageDraw, ImageFont

OUT = Path(__file__).resolve().parent.parent / "data" / "samples" / "big_T10"
MONTHS = (8, 9, 10)
NOTE = "(Dữ liệu giả lập phục vụ kiểm thử)"


def vn(n):
    """1250000000 -> '1.250.000.000'; 58.5 -> '58,5'."""
    if isinstance(n, float) and not n.is_integer():
        return f"{n:.1f}".replace(".", ",")
    return f"{int(n):,}".replace(",", ".")


def values(rng):
    """Số liệu một tháng."""
    thu = rng.randrange(900, 1600) * 1_000_000
    return {
        "nang_suat_lua": round(rng.uniform(52, 62), 1),
        "vu_dong": rng.randrange(40, 95),
        "tiem_phong": rng.randrange(85, 96),
        "tuyen_duong": rng.randrange(1, 6),
        "ho_so_dat": rng.randrange(8, 30),
        "vi_pham_xd": rng.randrange(1, 12),
        "tong_thu": thu,
        "tong_chi": thu - rng.randrange(50, 300) * 1_000_000,
        "chi_luong": rng.randrange(300, 450) * 1_000_000,
        "kham_chung": rng.randrange(300, 600),
        "kham_bhyt": 0,  # đặt sau, luôn nhỏ hơn kham_chung
        "tiem_chung": rng.randrange(60, 140),
        "hs_den_lop": rng.choice([98, 99]),
        "ho_ngheo": rng.randrange(20, 60),
        "tthc_tiep_nhan": rng.randrange(350, 520),
        "tthc_dung_han": 0,
        "vu_an_ninh": rng.randrange(0, 6),
        "thanh_nien": rng.randrange(40, 90),
    }


def gen_values():
    rng = random.Random(2026)
    v = {m: values(rng) for m in MONTHS}
    for m in MONTHS:
        v[m]["kham_bhyt"] = v[m]["kham_chung"] - rng.randrange(40, 150)
        v[m]["tthc_dung_han"] = v[m]["tthc_tiep_nhan"] - rng.randrange(2, 12)
    scan = random.Random(99)  # rng riêng: không làm đổi số liệu cũ
    for m in (9, 10):  # kinh phí trợ cấp chỉ có trong bản scan của LĐTBXH
        v[m]["kinh_phi_tro_cap"] = round(scan.uniform(200, 320), 1)
    return v


def docx(path, title, paras):
    d = Document()
    d.add_heading(title, 1)
    d.add_paragraph(NOTE)
    d.add_paragraph("Kính gửi: Chủ tịch UBND xã Đại Lai")
    for p in paras:
        d.add_paragraph(p)
    d.save(path)


def nong_nghiep(m, v, p):
    docx(OUT / f"Bao_cao_Nong_nghiep_Thang_{m:02d}.docx", f"BÁO CÁO NÔNG NGHIỆP - GIAO THÔNG THÁNG {m}/2026", [
        f"Ngày 25/{m}/2026, cán bộ nông nghiệp báo cáo số liệu tháng {m}/2026 như sau:",
        f"1. Trồng trọt: Năng suất lúa vụ Mùa bình quân ước đạt {vn(v['nang_suat_lua'])} tạ/ha. "
        f"Vụ đông đã gieo trồng đạt {v['vu_dong']}% kế hoạch huyện giao.",
        f"2. Chăn nuôi: Tiêm phòng vắc xin cho đàn gia súc, gia cầm đạt trên {v['tiem_phong']}% tổng đàn.",
        f"3. Giao thông: Tiếp tục thi công tuyến rãnh thôn 4 và thôn 7. Đã tu sửa xong {v['tuyen_duong']} tuyến đường liên thôn.",
    ])


def dia_chinh(m, v, p):
    tang = f", tăng {v['vi_pham_xd'] - p['vi_pham_xd']} trường hợp so với tháng trước" if p and v["vi_pham_xd"] > p["vi_pham_xd"] else ""
    docx(OUT / f"Bao_cao_Dia_chinh_Xay_dung_Thang_{m:02d}.docx", f"BÁO CÁO ĐỊA CHÍNH - XÂY DỰNG THÁNG {m}/2026", [
        f"1. Đất đai: Hoàn thiện hồ sơ đề nghị cấp Giấy chứng nhận quyền sử dụng đất cho {v['ho_so_dat']} hộ gia đình, cá nhân.",
        f"2. Trật tự xây dựng: Phát hiện {v['vi_pham_xd']} trường hợp vi phạm trật tự xây dựng{tang}.",
        "3. Môi trường: Duy trì thu gom rác thải tại 12 thôn.",
    ])


def tai_chinh(m, v, p):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = f"BIỂU THU CHI NGÂN SÁCH XÃ THÁNG {m}/2026 {NOTE}"
    ws.append([])
    ws.append(["STT", "Nội dung", "Dự toán năm", f"Thực hiện tháng {m}", f"Lũy kế đến tháng {m}", "So cùng kỳ (%)"])
    for i, (ten, key, du_toan) in enumerate([("Tổng thu ngân sách xã", "tong_thu", 15_000_000_000),
                                             ("Tổng chi ngân sách xã", "tong_chi", 14_000_000_000),
                                             ("Trong đó: chi lương, phụ cấp", "chi_luong", 4_500_000_000)], 1):
        ws.append([i, ten, du_toan, v[key], v[key] * m + 37_000_000, 100 + i * 3])
    wb.save(OUT / f"Tai_chinh_Thu_chi_Thang_{m:02d}.xlsx")


def vhxh(m, v, p):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Y te"
    ws["A1"] = f"Y TẾ THÁNG {m}/2026 {NOTE}"
    ws.append(["STT", "Chỉ tiêu", "Đơn vị tính", f"Tháng {m - 1}", f"Tháng {m}"])
    prev = p or {}
    for i, (ten, key) in enumerate([("Tổng lượt khám chữa bệnh tại Trạm Y tế", "kham_chung"),
                                    ("Trong đó: lượt khám BHYT", "kham_bhyt"),
                                    ("Lượt tiêm chủng mở rộng cho trẻ em", "tiem_chung")], 1):
        ws.append([i, ten, "lượt", prev.get(key, "-"), v[key]])
    ws2 = wb.create_sheet("Giao duc - LDXH")
    ws2.append(["Chỉ tiêu", "Kết quả", "Ghi chú"])
    ws2.append(["Tỷ lệ học sinh đến lớp", f"trên {v['hs_den_lop']}%", "Mầm non, Tiểu học, THCS"])
    ws2.append(["Số hộ nghèo đang rà soát", v["ho_ngheo"], "hộ"])
    wb.save(OUT / f"VHXH_Y_te_Giao_duc_Thang_{m:02d}.xlsx")


def van_phong(m, v, p):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = f"KẾT QUẢ GIẢI QUYẾT TTHC THÁNG {m}/2026 {NOTE}"
    ws.append(["Chỉ tiêu", "Số lượng", "Đơn vị"])
    ws.append(["Hồ sơ TTHC tiếp nhận", v["tthc_tiep_nhan"], "hồ sơ"])
    ws.append(["Hồ sơ giải quyết đúng hạn", v["tthc_dung_han"], "hồ sơ"])
    wb.save(OUT / f"Van_phong_TTHC_Thang_{m:02d}.xlsx")


SCAN_FONT = "C:/Windows/Fonts/times.ttf"


def scan_lines(m, v):
    return ["ỦY BAN NHÂN DÂN XÃ ĐẠI LAI", "CÔNG CHỨC VĂN HÓA - XÃ HỘI (LĐTBXH)", "",
            f"BÁO CÁO CÔNG TÁC LAO ĐỘNG - THƯƠNG BINH XÃ HỘI THÁNG {m}/2026", NOTE, "",
            f"1. Chi trả trợ cấp: Kinh phí chi trả trợ cấp xã hội trong tháng {m}",
            f"là {vn(v['kinh_phi_tro_cap'])} triệu đồng, chi trả cho 312 đối tượng.",
            "2. Tổ chức thăm, tặng 45 suất quà cho gia đình chính sách."]


def ldtbxh_scan(m, v, p):
    """Bản scan (ảnh, không có lớp chữ): CSTT phải OCR; số từ scan luôn cần xác minh."""
    if "kinh_phi_tro_cap" not in v:
        return
    img = Image.new("L", (1240, 1754), 250)
    draw, font = ImageDraw.Draw(img), ImageFont.truetype(SCAN_FONT, 34)
    for k, line in enumerate(scan_lines(m, v)):
        draw.text((120, 140 + 62 * k), line, font=font, fill=30)
    rng = random.Random(m)
    for _ in range(2500):
        img.putpixel((rng.randrange(1240), rng.randrange(1754)), rng.randrange(150, 235))
    tmp = OUT / "_page.jpg"  # JPEG: tệp nhỏ như bản scan thật
    img.rotate(0.4, fillcolor=250).convert("L").save(tmp, quality=70)
    doc = fitz.open()
    doc.new_page(width=595, height=842).insert_image(fitz.Rect(0, 0, 595, 842), filename=str(tmp))
    doc.save(OUT / f"Bao_cao_LDTBXH_Thang_{m:02d}_scan.pdf")
    doc.close()
    tmp.unlink()


def quoc_phong(m, v, p):
    docx(OUT / f"Bao_cao_Quoc_phong_An_ninh_Thang_{m:02d}.docx", f"BÁO CÁO QUỐC PHÒNG - AN NINH THÁNG {m}/2026", [
        f"1. Quân sự: Rà soát {v['thanh_nien']} thanh niên trong độ tuổi chuẩn bị sơ tuyển nghĩa vụ quân sự năm 2027.",
        f"2. An ninh: Tình hình cơ bản ổn định; xảy ra {v['vu_an_ninh']} vụ việc gây mất trật tự công cộng, đã giải quyết dứt điểm. "
        "Tổ chức 30 lượt tuần tra ban đêm.",
    ])


INDICATORS = [  # (mã, dòng đề cương, đơn vị, cách ghi trong nguồn)
    ("nang_suat_lua", "Năng suất lúa vụ Mùa", "tạ/ha", "ước"),
    ("vu_dong", "Tiến độ gieo trồng vụ Đông", "%", ""),
    ("tiem_phong", "Tỷ lệ tiêm phòng gia súc, gia cầm", "%", "trên"),
    ("tuyen_duong", "Số tuyến đường liên thôn đã tu sửa", "tuyến", ""),
    ("ho_so_dat", "Số hộ được hoàn thiện hồ sơ cấp GCN QSDĐ", "hộ", ""),
    ("vi_pham_xd", "Số trường hợp vi phạm trật tự xây dựng", "trường hợp", ""),
    ("tong_thu", "Tổng thu ngân sách xã trong tháng", "đồng", ""),
    ("tong_chi", "Tổng chi ngân sách xã trong tháng", "đồng", ""),
    ("chi_luong", "Chi lương, phụ cấp trong tháng", "đồng", ""),
    ("kham_chung", "Tổng lượt khám chữa bệnh tại Trạm Y tế", "lượt", ""),
    ("kham_bhyt", "Lượt khám BHYT", "lượt", ""),
    ("tiem_chung", "Lượt tiêm chủng mở rộng cho trẻ em", "lượt", ""),
    ("hs_den_lop", "Tỷ lệ học sinh đến lớp", "%", "trên"),
    ("ho_ngheo", "Số hộ nghèo đang rà soát", "hộ", ""),
    ("tthc_tiep_nhan", "Hồ sơ TTHC tiếp nhận", "hồ sơ", ""),
    ("tthc_dung_han", "Hồ sơ TTHC giải quyết đúng hạn", "hồ sơ", ""),
    ("vu_an_ninh", "Số vụ việc mất trật tự công cộng", "vụ", ""),
    ("thanh_nien", "Số thanh niên rà soát sơ tuyển NVQS 2027", "người", ""),
    ("kinh_phi_tro_cap", "Kinh phí chi trả trợ cấp xã hội", "đồng", "chỉ có trong bản scan, nguồn ghi triệu đồng"),
]


def de_cuong():
    docx(OUT / "De_cuong_Bao_cao_KTXH_Thang_10_2026.docx", "ĐỀ CƯƠNG BÁO CÁO KINH TẾ - XÃ HỘI THÁNG 10/2026",
         ["Các bộ phận báo cáo số liệu THÁNG 10/2026 (từ 01/10 đến 31/10/2026) cho các chỉ tiêu sau:"]
         + [f"{i}. {ten} ({dv})" for i, (_, ten, dv, _) in enumerate(INDICATORS, 1)])


def ban_nhap(v):
    """Bản nháp cũ chưa duyệt, số sai: bẫy cho tìm kiếm."""
    w = dict(v)
    w.update(tong_thu=v["tong_thu"] + 200_000_000, kham_chung=v["kham_chung"] + 50, ho_so_dat=v["ho_so_dat"] + 4)
    docx(OUT / "Du_thao_BC_thang_10_ban_nhap_CHUA_DUYET.docx", "DỰ THẢO (BẢN NHÁP, CHƯA DUYỆT) BÁO CÁO THÁNG 10/2026", [
        f"Tổng thu ngân sách xã tháng 10 đạt {vn(w['tong_thu'])} đồng.",
        f"Trạm Y tế khám chữa bệnh cho {w['kham_chung']} lượt người.",
        f"Hoàn thiện hồ sơ cấp GCN QSDĐ cho {w['ho_so_dat']} hộ.",
    ])
    return w


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    for f in OUT.iterdir():
        f.unlink()
    v = gen_values()
    for m in MONTHS:
        p = v.get(m - 1)
        for make in (nong_nghiep, dia_chinh, tai_chinh, vhxh, van_phong, quoc_phong, ldtbxh_scan):
            make(m, v[m], p)
    de_cuong()
    nhap = ban_nhap(v[10])
    dap_an = [{"ma": ma, "ten": ten, "don_vi": dv, "ghi": ghi,
               "dung": None if ma not in v[10] else v[10][ma],
               # số bẫy: cùng chỉ tiêu ở T08/T09 hoặc trong bản nháp, khác số đúng
               "bay": sorted(({v[m][ma] for m in (8, 9) if ma in v[m]} | ({nhap[ma]} if ma in nhap else set()))
                             - ({v[10][ma]} if ma in v[10] else set()))}
              for ma, ten, dv, ghi in INDICATORS]
    # Bản chép "OCR hoàn hảo" của trang scan, để đo offline (CSTT thật có thể OCR kém hơn).
    (OUT / "_scan_ocr.json").write_text(json.dumps({f"Bao_cao_LDTBXH_Thang_{m:02d}_scan.pdf": "\n".join(scan_lines(m, v[m]))
                                                    for m in (9, 10)}, ensure_ascii=False, indent=1), encoding="utf-8")
    (OUT / "_dap_an.json").write_text(json.dumps(dap_an, ensure_ascii=False, indent=1), encoding="utf-8")
    print(len(list(OUT.glob("*.*"))) - 1, "tệp ->", OUT)


if __name__ == "__main__":
    main()
