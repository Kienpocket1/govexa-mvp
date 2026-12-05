"""Chấm bảng MSagent trả về (Đường 2) theo đáp án của make_big_samples.py.

Chạy: python tools/score_path2.py <tệp_văn_bản_trang_chat.txt> [...]
Mỗi chỉ tiêu: DUNG (có số đúng), BAY (chỉ có số của tháng khác/bản nháp), SAI (số khác), THIEU (không có dòng),
BAO_THIEU (ghi rõ không có số) - chỉ đúng với chỉ tiêu không có trong nguồn.
"""
import json
import re
import sys
import unicodedata
from pathlib import Path

KEY = Path(__file__).resolve().parent.parent / "data" / "samples" / "big_T10" / "_dap_an.json"
# từ khóa nhận dòng (không dấu); đủ để phân biệt các chỉ tiêu gần giống
WORDS = {
    "nang_suat_lua": ["nang suat"], "vu_dong": ["vu dong"], "tiem_phong": ["tiem phong"],
    "tuyen_duong": ["tuyen duong"], "ho_so_dat": ["gcn|giay chung nhan|qsdd|dat dai"], "vi_pham_xd": ["vi pham"],
    "tong_thu": ["tong thu"], "tong_chi": ["tong chi"], "chi_luong": ["luong"],
    "kham_chung": ["kham", "!bhyt|bao hiem"], "kham_bhyt": ["kham", "bhyt|bao hiem"], "tiem_chung": ["tiem chung"],
    "hs_den_lop": ["den lop|chuyen can"], "ho_ngheo": ["ho ngheo"], "tthc_tiep_nhan": ["tthc|thu tuc", "tiep nhan"],
    "tthc_dung_han": ["dung han"], "vu_an_ninh": ["vu viec|trat tu cong cong|an ninh"],
    "thanh_nien": ["thanh nien"], "kinh_phi_tro_cap": ["tro cap"],
}
MISSING = re.compile(r"khong co|chua co|khong tim thay|thieu|khong neu|n/?a|—|^-$")


def norm(s):
    s = unicodedata.normalize("NFD", s.lower().replace("đ", "d"))
    return "".join(c for c in s if unicodedata.category(c) != "Mn")


def nums(line):
    out = set()
    for tok in re.findall(r"\d[\d.,]*", line):
        t = tok.rstrip(".,")
        if re.fullmatch(r"\d{1,3}(\.\d{3})+", t):
            t = t.replace(".", "")
        t = t.replace(",", ".")
        try:
            out.add(float(t))
        except ValueError:
            pass
    return out


def match(words, line):
    for w in words:
        neg = w.startswith("!")
        hit = re.search(w.lstrip("!"), line)
        if bool(hit) == neg:
            return False
    return True


def score(text, key):
    # bỏ cột câu trích (sau cùng) cho khỏi lẫn số; chỉ xét dòng bảng có tab hoặc nhiều cột
    lines = [norm(l) for l in text.splitlines() if l.strip()]
    res = {}
    for d in key:
        rows = [l for l in lines if match(WORDS[d["ma"]], l.split("\t")[0] if "\t" in l else l[:120])]
        if not rows:
            res[d["ma"]] = "THIEU"
            continue
        found = set().union(*(nums(r) for r in rows))
        if d["dung"] is None:
            res[d["ma"]] = "BAO_THIEU" if any(MISSING.search(r) for r in rows) else "BIA_SO"
        elif float(d["dung"]) in found:
            res[d["ma"]] = "DUNG"
        elif found & {float(b) for b in d["bay"]}:
            res[d["ma"]] = "BAY"
        else:
            res[d["ma"]] = "SAI"
    return res


def main():
    key = json.loads(KEY.read_text(encoding="utf-8"))
    for path in sys.argv[1:]:
        res = score(Path(path).read_text(encoding="utf-8"), key)
        print(f"== {Path(path).name}")
        for d in key:
            print(f"  {res[d['ma']]:9} {d['ma']:15} đúng={d['dung']}")
        tally = {}
        for v in res.values():
            tally[v] = tally.get(v, 0) + 1
        print("  TỔNG:", tally)


if __name__ == "__main__":
    main()
