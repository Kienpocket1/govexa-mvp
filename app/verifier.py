"""Kiểm nguồn: chống bịa số liệu. Số và ngày phải khớp chính xác, fuzzy chỉ cho phần chữ."""
import re
from difflib import SequenceMatcher

NUMBER_RE = re.compile(r"\d+(?:[.,]\d+)*")


def _norm(s: str) -> str:
    return re.sub(r"\s+", " ", s).strip().lower()


def numbers_in(text: str) -> set[str]:
    return set(NUMBER_RE.findall(text))


def _after(value, quote: str) -> str | None:
    """Phần văn bản ngay sau con số trong câu trích."""
    m = re.search(rf"(?<![\d.,])0*{re.escape(str(value).strip())}(?!\d)\s*(.*)", quote, re.S)  # '09' = 9
    return m.group(1) if m else None


def unit_follows(value, unit: str, quote: str) -> bool:
    """Con số phải đi liền đúng đơn vị: '58 tạ/ha' không phải là 58 ha."""
    rest = _after(value, quote)
    if rest is None:
        return False
    rest, unit = rest.lower(), unit.lower()
    return rest.startswith(unit) and not re.match(r"[\w/]", rest[len(unit):len(unit) + 1])


def unit_after(value, quote: str) -> str:
    """Đơn vị ghi ngay sau con số, ví dụ 'tạ/ha', '%', 'đồng'."""
    rest = _after(value, quote) or ""
    two = re.match(r"[^\W\d]+\s+[^\W\d]+", rest)
    if two and two.group(0).lower() in UNIT_2:  # đơn vị hai tiếng: '69 thanh niên', '224 triệu đồng'
        return two.group(0)
    m = re.match(r"%|[^\W\d]+(?:/[^\W\d]+)?", rest)
    return m.group(0) if m else ""


UNIT_2 = {"thanh niên", "triệu đồng", "tỷ đồng", "nghìn đồng", "hồ sơ", "trường hợp", "đối tượng", "học sinh", "trẻ em",
          "người dân", "cán bộ", "lượt người", "công trình", "dự án"}


def is_approx(value, quote: str) -> bool:
    """Số ước lượng hoặc có ngưỡng: 'ước đạt 58', 'trên 99%'."""
    return bool(re.search(rf"(trên|dưới|khoảng|ước|hơn|gần|xấp xỉ)(\s+đạt)?[\s:]+{re.escape(str(value).strip())}(?!\d)", quote, re.I))


def find_text(search_span: str, context: str, min_length: int = 5) -> bool:
    """So khớp gần đúng; chuyển thể từ kotaemon indices/qa/utils.py (Apache-2.0)."""
    span, ctx = _norm(search_span), _norm(context)
    if len(span) <= min_length:
        return False
    blocks = SequenceMatcher(None, span, ctx, autojunk=False).get_matching_blocks()
    matched = sum(b.size for b in blocks if b.size >= 3)
    return matched >= len(span) * 0.85


def quote_ok(quote: str, source: str) -> str | None:
    """Trả về None nếu đạt, ngược lại là lý do không đạt."""
    if not quote or not quote.strip():
        return "Thiếu câu trích"
    if not numbers_in(quote) <= numbers_in(source):
        return "Câu trích có số không tồn tại trong nguồn"
    if _norm(quote) in _norm(source) or find_text(quote, source):
        return None
    return "Câu trích không khớp với nguồn"


def value_in_quote(value: str, quote: str) -> bool:
    return str(value).strip() in numbers_in(quote)


def unknown_numbers(text: str, allowed: set[str]) -> list[str]:
    """Số xuất hiện trong bản nháp mà không có trong bảng đã kiểm."""
    # Bỏ ngày tháng, số mục: đó không phải số liệu.
    # Chỉ bỏ số ngày/tháng/năm thật: 'tháng 10', 'tháng 10/2026', 'năm 2026'; KHÔNG ăn 'tháng 1' trong 'trong tháng 1.425.000.000'.
    end = r"(?![\d.,]*\d)"
    cleaned = re.sub(rf"(?i)(tháng|ngày|mục|quý|kỳ)\s+\d{{1,2}}(?:/\d{{1,2}})?(?:/\d{{4}})?{end}", " ", text)
    cleaned = re.sub(rf"(?i)năm\s+\d{{4}}{end}", " ", cleaned)
    cleaned = re.sub(r"\b\d{1,2}/\d{1,2}(?:/\d{2,4})?\b", " ", cleaned)
    # Số thứ tự liệt kê '5. Số hộ nghèo…' / '2) …' ở đầu dòng hoặc đầu câu: không phải số liệu.
    cleaned = re.sub(r"(?m)(?:^|(?<=[.;:!?]\s))\s*\d{1,2}[.)](?=\s)", " ", cleaned)
    return sorted(n for n in numbers_in(cleaned) if n not in allowed)


# Lời đánh giá, nhận định: chỉ được viết khi chính tài liệu nguồn có câu đó.
OPINION_RE = re.compile(r"(?i)tích cực|khởi sắc|chuyển biến|đáng ghi nhận|hiệu quả|còn chậm|chậm tiến độ|hạn chế|"
                        r"khó khăn|tồn tại|cần tiếp tục|đôn đốc|ổn định|đánh giá|tốt hơn|thấp hơn kế hoạch")


def opinions(text: str, source: str, extra: re.Pattern | None = None) -> list[str]:
    """Cụm đánh giá trong văn bản LLM viết mà nguồn không có."""
    src = source.lower()
    found = OPINION_RE.findall(text) + (extra.findall(text) if extra else [])
    return sorted({p.lower() for p in found if p.lower() not in src})
