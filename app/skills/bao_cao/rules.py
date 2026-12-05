"""Danh mục chỉ tiêu GIẢ ĐỊNH cho bộ mẫu giả.

Khi có đề cương, báo cáo kỳ trước và cách tính của xã thì thay nội dung file này.
cach_tinh: lay_1_gia_tri | cong_theo_thon | ty_le
"an": chỉ tiêu phụ để tính, không hiển thị trên báo cáo.
"""

CHI_TIEU = [
    {"ma": "tthc_tiep_nhan", "ten": "Hồ sơ TTHC tiếp nhận",
     "dong_nghia": ["hồ sơ tthc tiếp nhận", "tổng hồ sơ tiếp nhận", "hồ sơ thủ tục hành chính tiếp nhận"],
     "bo_phan": "VHXH", "don_vi": "hồ sơ", "cach_tinh": "lay_1_gia_tri"},
    {"ma": "tthc_dung_han_so", "ten": "Hồ sơ giải quyết đúng hạn (số lượng)", "an": True,
     "dong_nghia": ["hồ sơ giải quyết đúng hạn", "hồ sơ đúng hạn"],
     "bo_phan": "VHXH", "don_vi": "hồ sơ", "cach_tinh": "lay_1_gia_tri"},
    {"ma": "tthc_dung_han", "ten": "Tỷ lệ hồ sơ giải quyết đúng hạn",
     "dong_nghia": ["tỷ lệ hồ sơ giải quyết đúng hạn", "tỷ lệ giải quyết đúng hạn"],
     "bo_phan": "VHXH", "don_vi": "%", "cach_tinh": "ty_le",
     "tu_so": "tthc_dung_han_so", "mau_so": "tthc_tiep_nhan"},
    {"ma": "kham_bhyt", "ten": "Lượt khám BHYT trạm y tế",
     "dong_nghia": ["lượt khám bhyt", "lượt khám chữa bệnh bảo hiểm y tế"],
     "bo_phan": "VHXH", "don_vi": "lượt", "cach_tinh": "lay_1_gia_tri"},
    {"ma": "dien_tich_lua", "ten": "Diện tích lúa vụ mùa",
     "dong_nghia": ["diện tích lúa vụ mùa", "diện tích gieo cấy lúa vụ mùa"],
     "bo_phan": "KinhTe", "don_vi": "ha", "cach_tinh": "lay_1_gia_tri"},
    {"ma": "vi_pham_xd", "ten": "Vi phạm trật tự xây dựng phát hiện",
     "dong_nghia": ["vi phạm trật tự xây dựng"],
     "bo_phan": "DiaChinh", "don_vi": "trường hợp", "cach_tinh": "lay_1_gia_tri", "nguong_tang": 2.0},
    {"ma": "kinh_phi_tro_cap", "ten": "Kinh phí chi trả trợ cấp",
     "dong_nghia": ["kinh phí chi trả trợ cấp", "kinh phí trợ cấp"],
     "bo_phan": "VHXH", "don_vi": "triệu đồng", "cach_tinh": "lay_1_gia_tri"},
    # Bổ sung cho bộ giả lớn (big_T10): khoảng một nửa chỉ tiêu có quy tắc, một nửa không.
    {"ma": "kham_chung", "ten": "Tổng lượt khám chữa bệnh",
     "dong_nghia": ["tổng lượt khám chữa bệnh tại trạm y tế", "lượt khám chữa bệnh"],
     "bo_phan": "VHXH", "don_vi": "lượt", "cach_tinh": "lay_1_gia_tri"},
    {"ma": "tiem_chung", "ten": "Lượt tiêm chủng mở rộng",
     "dong_nghia": ["tiêm chủng mở rộng"],
     "bo_phan": "VHXH", "don_vi": "lượt", "cach_tinh": "lay_1_gia_tri"},
    {"ma": "ho_ngheo", "ten": "Số hộ nghèo",
     "dong_nghia": ["số hộ nghèo đang rà soát", "hộ nghèo"],
     "bo_phan": "VHXH", "don_vi": "hộ", "cach_tinh": "lay_1_gia_tri", "nguong_tang": 1.5},
    {"ma": "tong_thu", "ten": "Tổng thu ngân sách xã",
     "dong_nghia": ["tổng thu ngân sách"],
     "bo_phan": "Tai_chinh", "don_vi": "đồng", "cach_tinh": "lay_1_gia_tri"},
    {"ma": "tong_chi", "ten": "Tổng chi ngân sách xã",
     "dong_nghia": ["tổng chi ngân sách"],
     "bo_phan": "Tai_chinh", "don_vi": "đồng", "cach_tinh": "lay_1_gia_tri"},
    {"ma": "vu_an_ninh", "ten": "Số vụ việc mất trật tự công cộng",
     "dong_nghia": ["vụ việc gây mất trật tự công cộng", "mất trật tự công cộng"],
     "bo_phan": "Bao_cao_Quoc_phong", "don_vi": "vụ", "cach_tinh": "lay_1_gia_tri"},
]

from .rules_pctn import BIEU_01  # noqa: E402

# Báo cáo PCTN (Biểu 01/PCTN, TT 06/2025/TT-TTCP): danh mục THẬT do cơ quan cấp trên ban hành. Không đưa vào CHI_TIEU
# (KT-XH tự gán mã theo tên: 'Số vụ', 'Đất đai' quá ngắn sẽ lẫn); chế độ "loai": "pctn" lấy thẳng danh sách này.
_CHA = {c: r for r in BIEU_01 for c in r.get("con", [])}


def _ten_day_du(r):
    """Tên đọc được khi đứng một mình (bảng chat, thuyết minh): 'Tập thể' -> 'Kiến nghị xử lý hành chính: Tập thể',
    'Khiển trách' -> '<dòng MS 82>: Khiển trách'. Biểu 01 khi xuất vẫn giữ nguyên văn 'ten'."""
    ten = r["ten"]
    if r["ma"] in _CHA:
        return f'{_CHA[r["ma"]]["ten"]}: {ten}' if len(ten) < 20 else ten
    if len(ten) < 20 or ten.startswith("Bằng tiền"):
        return f'{r["nhom"]}: {ten}'
    return ten


PCTN = [{"ma": r["ma"], "ten": r["ten"], "ten_day_du": _ten_day_du(r), "ms": r["ms"], "nhom": r["nhom"],
         "nhom_cha": r["nhom_cha"], "con": r.get("con", []), "loai": "pctn",
         # tên ngắn ('Số vụ', 'Đất đai') chỉ có nghĩa kèm tên nhóm: dùng khi tìm đoạn văn
         "dong_nghia": [f'{r["nhom"]} {r["ten"]}'] if len(r["ten"]) < 40 else [],
         "bo_phan": "", "don_vi": r["don_vi"], "cach_tinh": "lay_1_gia_tri"} for r in BIEU_01]

BY_MA = {r["ma"]: r for r in CHI_TIEU + PCTN}
