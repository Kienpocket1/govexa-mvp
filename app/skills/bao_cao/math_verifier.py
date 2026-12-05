"""Tính toán thuần Python: LLM không tham gia phép tính nào ở đây."""
import re


def parse_vn_number(raw) -> float | None:
    """'1.264' -> 1264; '97,1%' -> 97.1; '186,5' -> 186.5; '09' -> 9."""
    if isinstance(raw, bool):
        return None
    if isinstance(raw, (int, float)):
        return float(raw)
    s = re.sub(r"[\s%]", "", str(raw))
    if re.fullmatch(r"\d{1,3}(\.\d{3})+(,\d+)?", s):
        return float(s.replace(".", "").replace(",", "."))
    if re.fullmatch(r"\d+(,\d+)?", s):
        return float(s.replace(",", "."))
    if re.fullmatch(r"\d+\.\d+", s):
        return float(s)
    return None


def fmt_vn(x: float | None, decimals: int = 1) -> str:
    """1264.0 -> '1.264'; 186.5 -> '186,5'."""
    if x is None:
        return "—"
    if float(x).is_integer():
        return f"{int(x):,}".replace(",", ".")
    return f"{x:,.{decimals}f}".replace(",", "#").replace(".", ",").replace("#", ".")


def lay_1_gia_tri(values: list[float]) -> float | None:
    """Chỉ nhận khi mọi nguồn cùng một số; lệch nhau thì không tự chọn."""
    return values[0] if values and len(set(values)) == 1 else None


def cong(values: list[float]) -> float | None:
    return sum(values) if values else None


def ty_le(tu: float | None, mau: float | None) -> float | None:
    """Tỷ lệ % tính từ tử số và mẫu số, không lấy trung bình các tỷ lệ."""
    if tu is None or not mau:
        return None
    return round(100 * tu / mau, 1)


def so_ky_truoc(now: float | None, prev: float | None, is_percent: bool = False) -> str:
    if now is None or prev is None:
        return "—"
    d = round(now - prev, 1)
    sign = "+" if d > 0 else ""
    return f"{sign}{fmt_vn(d)}{' điểm %' if is_percent else ''}"


def tang_bat_thuong(now: float | None, prev: float | None, nguong: float | None) -> bool:
    return bool(nguong and now is not None and prev and now / prev >= nguong)
