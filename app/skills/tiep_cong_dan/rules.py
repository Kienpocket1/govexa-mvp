"""Thời hạn giải quyết GIẢ ĐỊNH (số ngày kể từ thụ lý, hoặc từ ngày nhận đơn nếu hồ sơ không có thụ lý).

Chưa tính gia hạn, vụ việc phức tạp, vùng khó khăn. Thay bằng quy định xã/Thanh tra xác nhận trước khi dùng thật.
"""
HAN_GIAI_QUYET = {"khiếu nại": 30, "tố cáo": 30, "kiến nghị": 15, "phản ánh": 15}
RULE_NOTE = ("Thời hạn là GIẢ ĐỊNH (khiếu nại, tố cáo 30 ngày; kiến nghị, phản ánh 15 ngày kể từ thụ lý), "
             "chưa tính gia hạn hay vụ việc phức tạp; cán bộ cần xác nhận.")
MAU_BIEN_BAN_NOTE = ("Mẫu biên bản: tệp mau_bien_ban.docx cán bộ cung cấp (mẫu tham khảo, chưa phải mẫu chính thức của xã); "
                     "cán bộ kiểm tra, sửa và ký trước khi dùng.")
