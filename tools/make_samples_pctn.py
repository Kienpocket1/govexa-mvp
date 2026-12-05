"""Bộ mẫu GIẢ cho báo cáo PCTN năm 2026 (kỳ 01/11/2025-31/10/2026) của UBND xã Đại Lai.

data/samples/pctn_2026/:
  De_cuong_Bao_cao_PCTN_Nam_2026.docx      đề cương (dàn ý thuyết minh, theo Phụ lục 01 công văn Thanh tra)
  Van_phong_PCTN_Nam_2026.xlsx              MS 1-6, 16-17, 33-35 (cột Năm 2025 | Năm 2026)
  Noi_vu_PCTN_Nam_2026.xlsx                 MS 25-32, 40-43.2
  Thanh_tra_PCTN_Nam_2026.xlsx              MS 7-15, 44-71 (phần lớn bằng 0)
  Bao_cao_Tu_phap_PCTN_Nam_2026.docx        văn xuôi, không có số của Biểu 01 (chỉ để viết thuyết minh)
  _dap_an.json                              đáp án {ma: [năm 2025, năm 2026]}
Các MS còn lại (điều tra, xét xử, tài sản thu hồi, doanh nghiệp...) không có nguồn: KN1 phải để "Chưa có".
Chạy: python tools/make_samples_pctn.py
"""
import json
import sys
from pathlib import Path

import openpyxl
from docx import Document

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
from app.skills.bao_cao.rules_pctn import BIEU_01  # noqa: E402

OUT = ROOT / "data" / "samples" / "pctn_2026"
DEPTS = {
    "Van_phong": ["1", "2", "3", "4", "5", "6", "16", "17", "33", "34", "35"],
    "Noi_vu": ["25", "26", "27", "28", "29", "30", "31", "32", "40", "41", "42", "43", "43.1", "43.2"],
    "Thanh_tra": [str(i) for i in range(7, 16)] + [str(i) for i in range(44, 72)],
}
# Số khác 0 (năm 2025, năm 2026); MS không có ở đây = 0 cả hai năm.
NONZERO = {"1": (3, 2), "2": (1, 1), "4": (4, 6), "5": (210, 315), "6": (2, 3), "16": (2, 1), "17": (1, 2), "33": (68, 92),
           "34": (41, 63), "35": (27, 29), "25": (5, 6), "27": (1, 0), "28": (0.5, 0), "31": (3, 4), "32": (3, 4),
           "40": (24, 26), "41": (2, 3), "42": (4, 5), "7": (0, 1), "8": (0, 1), "9": (0, 1), "64": (1, 2), "65": (1, 2)}


def values():
    rows = {r["ms"]: r for r in BIEU_01 if r["ms"]}
    out = {}
    for dept, mss in DEPTS.items():
        for ms in mss:
            out[rows[ms]["ma"]] = list(NONZERO.get(ms, (0, 0)))
    return out


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    by_ms = {r["ms"]: r for r in BIEU_01 if r["ms"]}
    v = values()
    for dept, mss in DEPTS.items():
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "PCTN 2026"
        ws.append([f"BỘ PHẬN {dept.replace('_', ' ').upper()} - SỐ LIỆU PCTN NĂM 2026 (01/11/2025-31/10/2026) - DỮ LIỆU GIẢ LẬP"])
        ws.append(["MS", "Nội dung", "ĐVT", "Năm 2025", "Năm 2026"])
        for ms in mss:
            r = by_ms[ms]
            a, b = v[r["ma"]]
            ws.append([ms, r["ten"], r["don_vi"], a, b])
        wb.save(OUT / f"{dept}_PCTN_Nam_2026.xlsx")

    d = Document()
    d.add_paragraph("ĐỀ CƯƠNG BÁO CÁO kết quả công tác phòng, chống tham nhũng, tiêu cực năm 2026 (Dữ liệu giả lập)")
    d.add_paragraph("(Thời kỳ từ 01/11/2025 đến 31/10/2026)")
    for line in ["I. KẾT QUẢ CÔNG TÁC PHÒNG, CHỐNG THAM NHŨNG, TIÊU CỰC",
                 "1. Kết quả công tác lãnh đạo, chỉ đạo, triển khai thực hiện các quy định của pháp luật về phòng, chống tham nhũng, tiêu cực",
                 "2. Kết quả thực hiện các biện pháp phòng ngừa tham nhũng trong cơ quan, tổ chức, đơn vị",
                 "3. Kết quả phát hiện, xử lý tham nhũng, tiêu cực trong cơ quan, tổ chức, đơn vị",
                 "II. ĐÁNH GIÁ TÌNH HÌNH THAM NHŨNG, TIÊU CỰC",
                 "III. ĐÁNH GIÁ CÔNG TÁC PHÒNG, CHỐNG THAM NHŨNG, TIÊU CỰC",
                 "IV. PHƯƠNG HƯỚNG, NHIỆM VỤ, GIẢI PHÁP VÀ KIẾN NGHỊ, ĐỀ XUẤT",
                 "(Kèm theo Biểu số: 01/PCTN, 02/PCTN, 03/PCTN năm 2026)"]:
        d.add_paragraph(line)
    d.save(OUT / "De_cuong_Bao_cao_PCTN_Nam_2026.docx")

    d = Document()
    d.add_paragraph("BÁO CÁO CỦA CÔNG CHỨC TƯ PHÁP - HỘ TỊCH VỀ CÔNG TÁC PHÒNG, CHỐNG THAM NHŨNG NĂM 2026 (Dữ liệu giả lập)")
    d.add_paragraph("Trong kỳ, công chức Tư pháp phối hợp Văn phòng tham mưu UBND xã triển khai Kế hoạch phòng, chống tham nhũng, "
                    "tiêu cực của tỉnh; lồng ghép tuyên truyền pháp luật về phòng, chống tham nhũng tại các buổi sinh hoạt thôn.")
    d.add_paragraph("Trong kỳ không phát hiện vụ việc tham nhũng, tiêu cực trong cơ quan, tổ chức, đơn vị thuộc phạm vi quản lý.")
    d.save(OUT / "Bao_cao_Tu_phap_PCTN_Nam_2026.docx")

    (OUT / "_dap_an.json").write_text(json.dumps(v, ensure_ascii=False, indent=1), encoding="utf-8")
    print(OUT, len(v), "ô có nguồn")


if __name__ == "__main__":
    main()
