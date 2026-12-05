"""Lọc chunk ứng viên cho từng chỉ tiêu trước khi đưa cho LLM."""
import re
import unicodedata

MIN_SCORE = 0.4
MAX_CANDIDATES = 8
OUTLINE_RE = re.compile(r"de[_ ]?cuong", re.I)
DRAFT_RE = re.compile(r"du[_ ]?thao|ban[_ ]?nhap|chua[_ ]?duyet", re.I)  # dự thảo/bản nháp không phải nguồn số liệu


def norm(s: str) -> str:
    s = unicodedata.normalize("NFD", str(s).lower().replace("đ", "d"))
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    return re.sub(r"[^a-z0-9]+", " ", s).strip()


def _score(rule, label: str) -> float:
    tokens = set(norm(label).split())
    return max(len(set(norm(s).split()) & tokens) / len(norm(s).split()) for s in [rule["ten"], *rule["dong_nghia"]])


# Kỳ báo cáo là một số: 1-12 = tháng (báo cáo KT-XH tháng), >= 1900 = năm (báo cáo năm, vd. PCTN 01/11/2025-31/10/2026 = 2026).
def is_year(p: int) -> bool:
    return p >= 1900


def prev_period(p: int) -> int:
    return p - 1 if is_year(p) else (p - 1 or 12)


def period_label(p: int) -> str:
    return f"năm {p}" if is_year(p) else f"tháng {p}"


def period_col_re(p: int) -> str:
    """Tiêu đề cột của đúng kỳ: 'Tháng 10' / 'Năm 2026'."""
    return rf"năm\s+{p}\b" if is_year(p) else rf"tháng\s+0?{p}\b"


def _months(text: str) -> set[int]:
    return {int(m) for m in re.findall(r"thang\s+0?(\d{1,2})\b", norm(text))}


def _years(text: str) -> set[int]:
    return {int(m) for m in re.findall(r"nam\s+(20\d\d)\b", norm(text))}


def _period_ok(chunk, thang: int) -> bool:
    """Điều kiện kỳ không bao giờ được nới. Ưu tiên cột, rồi tên tệp, rồi nội dung."""
    m = chunk["meta"]
    if is_year(thang):
        if chunk["kind"] == "cell" and (found := _years(m.get("col_label", ""))):
            return thang in found
        named = re.findall(r"(?:^|[_ -])(20\d\d)(?=\D|$)", m.get("file", ""))
        if named:
            return thang in {int(y) for y in named}
        found = _years(chunk["text"])
        return not found or thang in found
    if chunk["kind"] == "cell" and (found := _months(m.get("col_label", ""))):
        return thang in found
    named = re.search(r"(?:T|Thang[_ ]?)(\d{1,2})(?=\D|$)", m.get("file", ""), re.I)
    if named:
        return int(named.group(1)) == thang
    found = _months(chunk["text"])
    return not found or thang in found


def _ms_ok(rule, chunk) -> bool:
    """Biểu có cột mã số (MS): ô có MS thì phải trùng đúng MS của chỉ tiêu ('Đất đai' có ở MS 90, 92, 94)."""
    ms = chunk["meta"].get("ms")
    if not rule.get("ms"):  # dòng "Trong đó" của Biểu 01 không có MS: ô mang MS là của dòng khác (vd. MS 52)
        return not (ms and rule.get("loai") == "pctn")
    return not ms or str(ms) == rule["ms"]


def _unit_ok(rule, chunk) -> bool:
    unit = norm(chunk["meta"].get("unit", ""))
    if chunk["kind"] != "cell" or not unit:
        return True
    return unit == norm(rule["don_vi"]) or (rule["don_vi"] == "%" and "%" in str(chunk["meta"].get("raw", "")))


def _dept_ok(rule, chunk) -> bool:
    return chunk["meta"].get("file", "").startswith(rule["bo_phan"]) or chunk["meta"].get("file", "").startswith("BC_")


def filter_candidates(rule, chunks, thang):
    """Lọc rộng; không có ứng viên thì nới bộ phận, rồi đơn vị. Kỳ báo cáo luôn giữ."""
    def label(c):
        return c["meta"].get("row_label", "") if c["kind"] == "cell" else c["text"]

    base = [(c, 1.0 if rule.get("ms") and c["meta"].get("ms") == rule["ms"] else _score(rule, label(c))) for c in chunks
            if not OUTLINE_RE.search(c["meta"].get("file", "")) and not DRAFT_RE.search(norm(c["meta"].get("file", "")))
            and _period_ok(c, thang) and _ms_ok(rule, c)
            and (c["kind"] == "cell" or re.search(r"\d", c["text"]))]
    base = [(c, s) for c, s in base if s >= MIN_SCORE]

    best = max((s for _, s in base), default=0)
    for checks in ((_dept_ok, _unit_ok), (_unit_ok,), ()):
        found = [(c, s) for c, s in base if all(f(rule, c) for f in checks)]
        # Bộ phận/đơn vị chỉ để ưu tiên, không được loại ứng viên khớp tên tốt nhất
        # (vd. 'Số hộ nghèo' 0,4 trong tệp VHXH không được thắng 'Hồ sơ TTHC tiếp nhận' 1,0 trong tệp Văn phòng).
        if found and (not checks or max(s for _, s in found) >= best):
            found.sort(key=lambda x: -x[1])
            return [c for c, _ in found[:MAX_CANDIDATES]]
    return []
