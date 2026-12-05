"""Sinh bộ hồ sơ GIẢ cho KN3 (một vụ việc tiếp công dân) và đáp án kiểm thử.

Chạy: python tools/make_samples_kn3.py  ->  data/samples/tiep_cd_01 (5 tệp, vừa giới hạn đính kèm của MSagent).
Mọi tên, CCCD, số điện thoại, địa chỉ đều là giả.
"""
import json
from pathlib import Path

from docx import Document

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "data" / "samples" / "tiep_cd_01"
GIA = "(Dữ liệu giả lập phục vụ trình diễn)"

FILES = {
    "Don_khieu_nai_lan_1.docx": [
        "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", GIA,
        "Đại Lai, ngày 05 tháng 8 năm 2026",
        "ĐƠN KHIẾU NẠI",
        "Kính gửi: Ủy ban nhân dân xã Đại Lai.",
        "Tôi tên là Trần Văn Bình, sinh năm 1968, CCCD số 027068001234, điện thoại 0912345678.",
        "Địa chỉ: thôn Đông Thịnh, xã Đại Lai.",
        "Ngày 15/7/2026, hộ ông Lê Văn Cường xây tường rào lấn sang thửa đất số 112, tờ bản đồ số 8 của gia đình tôi khoảng 1,2 m.",
        "Tôi đề nghị UBND xã kiểm tra, đo đạc lại ranh giới và buộc hộ ông Cường tháo dỡ phần tường rào lấn chiếm.",
        "Người viết đơn: Trần Văn Bình",
    ],
    "Thong_bao_thu_ly.docx": [
        "ỦY BAN NHÂN DÂN XÃ ĐẠI LAI", GIA,
        "Số: 45/TB-UBND, Đại Lai, ngày 12 tháng 8 năm 2026",
        "THÔNG BÁO về việc thụ lý giải quyết khiếu nại",
        "Ngày 05/8/2026, UBND xã Đại Lai nhận được đơn khiếu nại của ông Trần Văn Bình, thôn Đông Thịnh.",
        "UBND xã thông báo thụ lý giải quyết khiếu nại và giao công chức Địa chính - Xây dựng xác minh, báo cáo trước ngày 05/9/2026.",
    ],
    "Bien_ban_hoa_giai.docx": [
        "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", GIA,
        "BIÊN BẢN HÒA GIẢI TRANH CHẤP RANH GIỚI ĐẤT",
        "Hôm nay, ngày 02/9/2026, tại nhà văn hóa thôn Đông Thịnh, Tổ hòa giải thôn tổ chức hòa giải giữa ông Trần Văn Bình và ông Lê Văn Cường.",
        "Ông Cường cho rằng tường rào xây đúng mốc giới cũ do hai gia đình thỏa thuận năm 2010.",
        "Kết quả: hòa giải không thành.",
    ],
    "Van_ban_tra_loi.docx": [
        "ỦY BAN NHÂN DÂN XÃ ĐẠI LAI", GIA,
        "Số: 112/UBND-ĐC, Đại Lai, ngày 25 tháng 9 năm 2026",
        "V/v trả lời đơn của ông Trần Văn Bình",
        "Căn cứ kết quả đo đạc ngày 10/9/2026, tường rào của hộ ông Lê Văn Cường nằm trong phạm vi thửa đất số 113, không lấn sang thửa đất số 112.",
        "UBND xã không chấp nhận nội dung khiếu nại của ông Trần Văn Bình.",
        "Nếu không đồng ý, ông có quyền khiếu nại lần hai hoặc khởi kiện tại Tòa án theo quy định của pháp luật.",
    ],
    "Don_khieu_nai_lan_2.docx": [
        "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", GIA,
        "Đại Lai, ngày 20 tháng 10 năm 2026",
        "ĐƠN KHIẾU NẠI (lần 2)",
        "Tôi tên là Trần Văn Bình, CCCD số 027068001234, thôn Đông Thịnh, xã Đại Lai.",
        "Ngày 25/9/2026, UBND xã có Văn bản số 112/UBND-ĐC trả lời đơn của tôi. Tôi không đồng ý vì việc đo đạc ngày 10/9/2026 không có mặt gia đình tôi.",
        "Tôi đề nghị đo đạc lại có sự chứng kiến của hai gia đình và cán bộ thôn.",
    ],
}

# Đáp án: dòng thời gian đúng (sau khi code sắp) và vấn đề code phải tự tìm ra.
DAP_AN = {
    "ngay": ["15/07/2026", "05/08/2026", "12/08/2026", "02/09/2026", "10/09/2026", "25/09/2026", "20/10/2026"],
    "so_don": 2,
    "qua_han_ngay": 44,
    "chua_tra_loi": "20/10/2026",
}


# Ghi chép cán bộ gõ trong buổi tiếp (giai đoạn sau tiếp). Không nằm trong thư mục hồ sơ: cán bộ dán vào chat.
GHI_CHEP = """Ghi chép buổi tiếp công dân (dữ liệu giả lập phục vụ trình diễn)
Thời gian: 8 giờ 30 ngày 20/11/2026.
Địa điểm: Trụ sở tiếp công dân UBND xã Đại Lai.
Người tiếp: ông Nguyễn Văn Hùng, Phó Chủ tịch UBND xã; bà Phạm Thị Lan, công chức Địa chính - Xây dựng.
Công dân: ông Trần Văn Bình, CCCD 027068001234, thôn Đông Thịnh.
Ông Bình trình bày: không đồng ý Văn bản 112/UBND-ĐC vì ngày đo đạc 10/9/2026 gia đình không được báo, đề nghị đo lại có mặt hai gia đình.
Ông Bình nộp 03 ảnh chụp mốc giới cũ và bản photo giấy chứng nhận thửa đất số 112.
Ý kiến người tiếp: UBND xã tiếp nhận ý kiến, sẽ tổ chức đo đạc lại có mặt hai gia đình và cán bộ thôn.
Giao công chức Địa chính - Xây dựng tổ chức đo đạc lại, xong trước ngày 05/12/2026.
Văn phòng UBND xã soạn văn bản trả lời ông Bình trước ngày 20/12/2026.
"""
DAP_AN["han_viec"] = ["05/12/2026", "20/12/2026"]


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    for name, paras in FILES.items():
        d = Document()
        for p in paras:
            d.add_paragraph(p)
        d.save(OUT / name)
    (OUT.parent / "tiep_cd_01_ghi_chep.txt").write_text(GHI_CHEP, encoding="utf-8")
    (OUT.parent / "tiep_cd_01_dap_an.json").write_text(json.dumps(DAP_AN, ensure_ascii=False, indent=1), encoding="utf-8")
    print(OUT, len(FILES), "files")


if __name__ == "__main__":
    main()
