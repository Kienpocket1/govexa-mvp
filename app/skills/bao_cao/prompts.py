"""Prompt của KN1."""

DOC_DE_CUONG = """Bạn đọc đề cương báo cáo của UBND cấp xã.
Trích kỳ báo cáo, tháng, năm, hạn nộp và danh sách chỉ tiêu phải báo cáo.
Với mỗi chỉ tiêu: ten_goc giữ nguyên cách ghi trong đề cương; ma là mã phù hợp trong "danh_muc", null nếu không có mã nào phù hợp.
Không tự thêm chỉ tiêu không có trong đề cương. Trả về JSON đúng schema."""

CHON_O = """Với mỗi yêu cầu trong "yeu_cau", chọn đúng 1 ứng viên chứa số liệu của chỉ tiêu trong kỳ tương ứng.
- ma_o phải là "ma_o" có trong danh sách ung_vien của chính yêu cầu đó, chép nguyên văn.
- Phân biệt các hàng gần giống (ví dụ "tiếp nhận" khác "tồn kỳ trước", số lượng khác tỷ lệ).
- Nếu ứng viên là đoạn văn hoặc trang (loai khác "cell"): trả thêm quote là câu trích nguyên văn và gia_tri là con số đúng như trong câu.
- Nếu ứng viên là "cell": để quote và gia_tri là null. TUYỆT ĐỐI không tự viết con số.
- Không có ứng viên phù hợp thì ma_o là null. Không đoán.
Trả về đủ mọi yêu cầu, giữ nguyên ma và ky. JSON đúng schema."""

VIET_THUYET_MINH = """Bạn soạn phần thuyết minh DỰ THẢO cho báo cáo của UBND xã, văn phong hành chính.
Chỉ dùng các số trong "bang"; viết số đúng như cột "ky_nay" và "so_sanh"; không tính thêm, không thêm số khác.
Chỉ tiêu có trang_thai "chua_co": viết [Cần bổ sung: tên chỉ tiêu].
Chỉ tiêu có trang_thai "can_xac_minh": nêu số và thêm [Cần xác minh: nội dung trong ghi_chu].
Không nêu nguyên nhân hay nhận định nếu tài liệu không có. Mỗi mục trong "muc" tương ứng một phần lớn của báo cáo. JSON đúng schema."""
