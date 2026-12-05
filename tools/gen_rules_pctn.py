"""Sinh app/skills/bao_cao/rules_pctn.py từ Biểu 01/PCTN (Phụ lục 01.1) trong công văn PDF.

Biểu mẫu theo Thông tư 06/2025/TT-TTCP: MS | NỘI DUNG | ĐVT | SỐ LIỆU. Tên nhóm in đậm, không có MS/ĐVT (không điền số).
Dòng '- Trong đó ...' có ĐVT nhưng không có MS: giữ, mã '<MS cha>_td'.
Chạy: python tools/gen_rules_pctn.py "<công văn>.pdf"
"""
import json
import re
import sys
from pathlib import Path

import pymupdf

ROOT = Path(__file__).resolve().parent.parent
MS_RE = re.compile(r"^\d{1,3}(?:\.\d)?$")


def lines(pdf):
    d = pymupdf.open(pdf)
    start = next(i for i, p in enumerate(d) if "01.PCTN" in p.get_text())
    end = next(i for i, p in enumerate(d) if i > start and "02/PCTN" in p.get_text())
    out = []
    for pn in range(start, end):
        for b in d[pn].get_text("dict")["blocks"]:
            for ln in b.get("lines", []):
                t = "".join(s["text"] for s in ln["spans"]).strip()
                if t and not (pn > start and ln["bbox"][1] < 45 and t.isdigit()):  # bỏ số trang
                    out.append((pn, ln["bbox"][1], ln["bbox"][0], t, bool(ln["spans"][0]["flags"] & 16)))
    out.sort(key=lambda x: (x[0], round(x[1]), x[2]))
    return out


def is_caps(s):
    """Tên nhóm cấp 1 in hoa (phần chú thích trong ngoặc có thể chữ thường)."""
    s = re.sub(r"\(.*", "", s)
    return s == s.upper()


def parse(pdf):
    """Mã số nằm giữa ô theo chiều dọc, tên dài 2-3 dòng: gán từng dòng chữ cho MS gần nhất (theo y), không theo thứ tự."""
    body, started = [], False
    for ln in lines(pdf):
        t = ln[3]
        if t == "SỐ LIỆU":  # tiêu đề cột: phần trước là tên biểu
            started = True
        elif t.startswith("Ghi chú"):
            break
        elif started and t not in ("MS", "NỘI DUNG", "ĐVT"):
            body.append(ln)
    rows = [{"ms": t, "page": pn, "y": y, "parts": [], "dvt": ""} for pn, y, x, t, b in body if x < 85 and MS_RE.match(t)]
    groups = []  # (page, y, tên) — tên nhóm in đậm, có thể 2 dòng liền nhau
    for pn, y, x, t, bold in body:
        if bold and x >= 85:
            caps = is_caps  # nhóm cấp 1 in hoa; cấp 2 chữ thường: không nối hai cấp với nhau
            if groups and groups[-1][0] == pn and y - groups[-1][1] < 14 and (caps(groups[-1][2]) == caps(t) or groups[-1][2].count("(") > groups[-1][2].count(")")) and not any(
                    r["page"] == pn and groups[-1][1] < r["y"] < y for r in rows):
                groups[-1] = (pn, y, groups[-1][2] + " " + t)
            else:
                groups.append((pn, y, t))
        elif not bold and x >= 85 and t.startswith("- Trong đó"):
            rows.append({"ms": None, "page": pn, "y": y, "parts": [], "dvt": "", "td": True})
    rows.sort(key=lambda r: (r["page"], r["y"]))
    for pn, y, x, t, bold in body:
        if bold or x < 85:
            continue
        near = min((r for r in rows if r["page"] == pn), key=lambda r: abs(r["y"] - y), default=None)
        if near is None or abs(near["y"] - y) > 13:
            continue
        if x > 400:
            near["dvt"] = near["dvt"] or t
        else:
            near["parts"].append((y, t))
    for i, r in enumerate(rows):
        r["ten"] = " ".join(t for _, t in sorted(r["parts"]))
        before = [g for g in groups if (g[0], g[1]) < (r["page"], r["y"] - 8)]
        r["nhom"] = before[-1][2] if before else ""
        r["nhom_cha"] = next((g[2] for g in reversed(before) if is_caps(g[2])), "")
        if r.get("td"):
            r["cha_td"] = next(x["ms"] for x in reversed(rows[:i]) if x["ms"])
    return rows


def main(pdf):
    rows = parse(pdf)
    out = []
    for r in rows:
        ms = r["ms"] or f'{r["cha_td"]}_td'
        ten = re.sub(r"\s+", " ", r["ten"]).strip().lstrip("+- ").strip()
        ten = re.sub(r"\s*\(\d\)$", "", ten)
        clean = lambda s: re.sub(r"\s+", " ", s).strip()
        out.append({"ms": r["ms"] or "", "ma": "pctn_" + ms.replace(".", "_"), "ten": ten, "don_vi": r["dvt"],
                    "nhom": clean(r["nhom"]), "nhom_cha": clean(r["nhom_cha"])})
    # Mục con: 43 = 43.1 + 43.2 ... (MS có dấu chấm).
    for o in out:
        kids = [k["ma"] for k in out if k["ms"].startswith(o["ms"] + ".") and o["ms"]]
        if kids:
            o["con"] = kids
    body = json.dumps(out, ensure_ascii=False, indent=1)
    path = ROOT / "app" / "skills" / "bao_cao" / "rules_pctn.py"
    path.write_text(
        '"""Biểu 01/PCTN (Thông tư 06/2025/TT-TTCP): danh mục chỉ tiêu báo cáo công tác phòng, chống tham nhũng, tiêu cực.\n\n'
        "Sinh tự động bằng tools/gen_rules_pctn.py từ công văn Thanh tra TP gửi xã. KHÔNG sửa tay nội dung chỉ tiêu:\n"
        'biểu ghi "Khi báo cáo các đơn vị không sửa đổi nội dung các tiêu chí thống kê".\n'
        "ms: mã số in trên biểu ('' với dòng 'Trong đó' không có MS); con: mục con phải cộng đúng bằng mục cha.\n"
        '"""\n\nBIEU_01 = ' + body + "\n", encoding="utf-8")
    print(len(out), "chỉ tiêu ->", path)


if __name__ == "__main__":
    main(sys.argv[1])
