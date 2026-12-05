"""Đếm nhiệm vụ trong QĐ chức năng của xã theo dạng công việc, bằng từ khóa (không dùng LLM).

Một "nhiệm vụ" = một mục có số (1.8., 4.9., 16.) hoặc một điểm chữ (a), b), ...) trong phần Nhiệm vụ.
Một nhiệm vụ có thể thuộc nhiều dạng. Chạy:
    .venv/Scripts/python tools/phan_loai_nhiem_vu.py docs/nguon/QD85_phong_kinh_te.txt docs/nguon/QD86_phong_van_hoa_xa_hoi.txt
"""
import re
import sys

DANG = {  # thứ tự = thứ tự in
    "Báo cáo, thống kê, tổng hợp": r"báo cáo|thống kê|tổng hợp",
    "Dự thảo, trình văn bản, kế hoạch": r"\btrình\b|dự thảo|ban hành|kế hoạch|đề án|chương trình",
    "Thẩm định, cấp phép, đăng ký hồ sơ": r"thẩm định|cấp phép|giấy phép|giấy chứng nhận|đăng ký|tiếp nhận hồ sơ|hồ sơ",
    "Kiểm tra, xử lý vi phạm": r"kiểm tra|thanh tra|xử lý vi phạm|vi phạm",
    "Khiếu nại, tố cáo, tiếp công dân": r"khiếu nại|tố cáo|tiếp công dân",
    "Cơ sở dữ liệu, hệ thống thông tin": r"cơ sở dữ liệu|hệ thống thông tin|cập nhật",
    "Tuyên truyền, hướng dẫn": r"tuyên truyền|phổ biến|hướng dẫn",
}


def load(path):
    lines = [l.strip() for l in open(path, encoding="utf-8").read().splitlines()]
    text = " ".join(l for l in lines if l and not re.fullmatch(r"\d{1,3}", l))
    return re.sub(r"\s+", " ", text)


def nhiem_vu(text):
    i = text.find("Nhiệm vụ")  # bỏ phần căn cứ, chức năng ở đầu
    j = max(text.rfind("Cơ cấu tổ chức, biên chế"), text.rfind("CƠ CẤU VÀ BIÊN CHẾ"))
    body = text[i:j if j > i else None]
    parts = re.split(r"(?:(?<=[.;:])\s)(?=(?:\d+(?:\.\d+)*\.|[a-zđ]\))\s)", body)
    return [p for p in parts if len(p) > 30]


def main(paths):
    for p in paths:
        items = nhiem_vu(load(p))
        print(f"\n## {p}: {len(items)} nhiệm vụ (mục số hoặc điểm chữ)")
        for ten, pat in DANG.items():
            n = sum(1 for it in items if re.search(pat, it, re.I))
            print(f"{n:4d}  {ten}")


def demo():
    text = ("Điều 2. Nhiệm vụ 1.1. Trình UBND dự thảo kế hoạch; 1.2. Lập biểu thống kê, báo cáo định kỳ. "
            "a) Thẩm định hồ sơ đề nghị khen thưởng. Điều 3. Cơ cấu tổ chức, biên chế")
    items = nhiem_vu(text)
    assert len(items) == 3, items
    assert re.search(DANG["Báo cáo, thống kê, tổng hợp"], items[1], re.I)
    assert re.search(DANG["Thẩm định, cấp phép, đăng ký hồ sơ"], items[2], re.I)


if __name__ == "__main__":
    demo()
    main(sys.argv[1:])
