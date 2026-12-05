"""Đo `kn1 run` offline trên bộ thử lớn (make_big_samples.py), giả lập đoạn Cơ sở tri thức dạng markdown.

In: số ô code tự chọn, số ô phải hỏi, và so bảng cuối (sau khi trả lời đúng mọi câu hỏi) với đáp án.
Mục tiêu: tự chọn SAI = 0.  Chạy: python tools/eval_run.py
"""
import json
import os
import subprocess
import sys
import tempfile
from pathlib import Path

import openpyxl
from docx import Document

ROOT = Path(__file__).resolve().parent.parent
sys.path[:0] = [str(ROOT), str(ROOT / "tools")]
from make_big_samples import INDICATORS, OUT, gen_values  # noqa: E402
from cstt_sim import chunks, read_document  # noqa: E402

KN1 = ROOT / "skill" / "tong-hop-bao-cao" / "scripts" / "kn1.py"
from app.skills.bao_cao.rules import BY_MA  # noqa: E402
# Chỉ tiêu bộ giả có mã quy tắc cùng tên (trợ lý làm đúng sẽ gán mã này); còn lại là chỉ tiêu chưa có quy tắc.
RULE_MA = {ma: ma for ma, *_ in INDICATORS if ma in BY_MA and not BY_MA[ma].get("an") and BY_MA[ma]["don_vi"] != "%"}


def as_markdown(path):
    """Bản scan (.pdf): dùng bản chép OCR hoàn hảo trong _scan_ocr.json (CSTT thật có thể OCR kém hơn).
    Giống cách CSTT chuyển tệp: Word -> đoạn văn, Excel -> bảng markdown theo sheet (hàng tên biểu đứng đầu)."""
    if path.suffix == ".pdf":
        return [json.loads((path.parent / "_scan_ocr.json").read_text(encoding="utf-8"))[path.name]]
    if path.suffix == ".docx":
        return [p.text for p in Document(path).paragraphs if p.text.strip()]
    out = []
    for ws in openpyxl.load_workbook(path).worksheets:
        rows = [["" if v is None else str(v) for v in r] for r in ws.iter_rows(values_only=True) if any(v is not None for v in r)]
        w = max(len(r) for r in rows)
        lines = [f"## {ws.title}", "| " + " | ".join(rows[0] + [""] * (w - len(rows[0]))) + " |", "|" + " --- |" * w]
        lines += ["| " + " | ".join(r + [""] * (w - len(r))) + " |" for r in rows[1:]]
        out.append("\n".join(lines))
    return out


def kn1(work, *args):
    r = subprocess.run([sys.executable, str(KN1), *args], capture_output=True, text=True, encoding="utf-8",
                       env={**os.environ, "KN1_WORK_DIR": work})
    return r.returncode, r.stdout + r.stderr


def main():
    v = gen_values()
    work = tempfile.mkdtemp()
    sai = "--sai" in sys.argv or "--sai-ca-hai" in sys.argv  # cố tình trả lời sai mọi câu hỏi để đo bước rà soát có bắt được không
    files = [p for p in sorted(OUT.glob("*.*")) if p.suffix in (".docx", ".xlsx", ".pdf")]
    # Kết quả tìm kiếm: đoạn ~512 ký tự như CSTT cắt (đoạn sau mất tiêu đề cột), thứ tự đảo để thử ghép tiêu đề.
    doan = [{"tep": p.name, "doan": c} for p in files for d in as_markdown(p) for c in reversed(chunks(d))]
    full = {p.name: "\n".join(read_document(d) for d in as_markdown(p)) for p in files}
    Path(work, "doan.json").write_text(json.dumps(doan, ensure_ascii=False), encoding="utf-8")
    luoi = "--luoi" in sys.argv  # trợ lý lười: không gán mã, không lấy tệp T9 của VHXH và QPAN, trả lời "không có"
    if luoi:
        doan = [d for d in doan if not ((d["tep"].startswith("VHXH") and "_09." in d["tep"])
                                        or d["tep"].startswith("Bao_cao_Quoc_phong_An_ninh"))]
        Path(work, "doan.json").write_text(json.dumps(doan, ensure_ascii=False), encoding="utf-8")
    chi_tieu = [{"ten_goc": ten, "ma": None if luoi else RULE_MA.get(ma)} for ma, ten, _, _ in INDICATORS]
    Path(work, "t.json").write_text(json.dumps({"ky_bao_cao": "tháng 10/2026", "thang": 10, "chi_tieu": chi_tieu},
                                               ensure_ascii=False), encoding="utf-8")
    key_of = {(RULE_MA.get(ma) or f"moi_{i}"): ma for i, (ma, *_) in enumerate(INDICATORS, 1)}
    truth = lambda key, ky: v[10 if ky == "nay" else 9].get(key_of.get(key))

    args = ["run", "--cstt", str(Path(work, "doan.json")), "--targets", str(Path(work, "t.json"))]
    code, text = kn1(work, *args)
    if code not in (0, 3):
        print(text)
        sys.exit(1)
    res = json.loads(text) if code == 3 else {"can_chon": [], "can_tim": [], "da_tu_chon": None}
    print(f"Tự chọn: {res['da_tu_chon']} ô · phải hỏi: {len(res['can_chon'])} · thiếu nguồn: {len(res['can_tim'])}")
    chon = {}
    def answer(q, wrong):
        """Trợ lý giả: chọn phương án chứa đúng giá trị đáp án (wrong=True: cố tình chọn phương án khác)."""
        ma, ky = q["chon"].split("/")
        want = truth(ma, ky)
        want = int(want) if isinstance(want, float) and want.is_integer() else want
        # Giá trị của phương án: '[số N]' (văn xuôi) hoặc cột thứ 3 'nhãn | cột | giá trị' (ô bảng).
        val = lambda p: p.split("[số ", 1)[1].split("]", 1)[0] if "[số " in p else p.split("|")[2].split()[0] if p.count("|") >= 2 else ""
        ok = [i for i, p in enumerate(q["phuong_an"], 1)
              if want is not None and val(p) in {str(want), f"{want:,}".replace(",", "."), str(want).replace(".", ",")}]
        if not wrong:
            return ok[0] if ok else 0
        return next((i for i in range(1, len(q["phuong_an"]) + 1) if i not in ok), 0)

    for q in res["can_chon"]:
        chon[q["chon"]] = answer(q, sai)
        print(f"  hỏi {q['chon']:22} -> {chon[q['chon']]} ({len(q['phuong_an'])} phương án)")
    for m in res["can_tim"]:
        chon[m["chon"]] = 0
        print(f"  thiếu {m['chon']}")
    Path(work, "c.json").write_text(json.dumps(chon), encoding="utf-8")
    code, text = kn1(work, *args, "--chon", str(Path(work, "c.json")))
    if code == 3 and json.loads(text).get("buoc") == "RA_SOAT":
        rs = json.loads(text)
        tv = [{"tep": f, "doan": full[f]} for f in rs["can_doc"]]
        for t in rs.get("tim_lai", []):  # tìm lại: giả lập search trả các tệp đúng tháng có chứa tên chỉ tiêu
            m = int(t["cau_tim"].split()[-1])
            words = [w for w in t["cau_tim"].lower().split()[:4] if len(w) > 2]
            hits = [f for f in full if f"_{m:02d}" in f and sum(w in full[f].lower() for w in words) >= 2]
            tv += [{"tep": f, "doan": full[f], "cho": t["chon"]} for f in hits] or [{"cho": t["chon"], "khong_tim_thay": True}]
        Path(work, "tv.json").write_text(json.dumps(tv, ensure_ascii=False), encoding="utf-8")
        # Lần chọn lại: trợ lý giả trả lời trung thực (--sai-ca-hai: lặp lại đúng lỗi cũ, kiểu sai có hệ thống).
        lai = {q["chon"]: answer(q, "--sai-ca-hai" in sys.argv) for q in rs["chon_lai"]}
        Path(work, "cl.json").write_text(json.dumps(lai), encoding="utf-8")
        print(f"Rà soát: đọc toàn văn {len(rs['can_doc'])} tệp, chọn lại {len(lai)} mục")
        code, text = kn1(work, *args, "--chon", str(Path(work, "c.json")), "--kiem", str(Path(work, "tv.json")),
                         "--chon-lai", str(Path(work, "cl.json")))
    if code != 0:
        print(text)
        sys.exit(1)
    items = json.loads(Path(work, "items.json").read_text(encoding="utf-8"))
    from app.skills.bao_cao.math_verifier import parse_vn_number as num
    sai, bat = 0, 0
    for it in items:
        ma = it["data"]["ma"]
        for ky, col in (("nay", "ky_nay"), ("truoc", "ky_truoc")):
            got, want = num(str(it["data"][col]).replace("%", "").replace("trên", "").strip()), truth(ma, ky)
            ok = (got is None and want is None) or (got is not None and want is not None and abs(got - want) < 1e-9)
            sai += not ok
            rs = (it.get("ra_soat") or {}).get(ky)
            bat += (not ok) and rs in ("lech", "khong_thay", "chua_chac", "goi_y")
            if not ok or rs not in (None, "khop"):
                print(f"  {'SAI' if not ok else 'đúng'} {ma}/{ky}: bảng={it['data'][col]!r} đáp án={want} rà soát={rs}")
    [print("  ghi", it["data"]["ma"], it["note"][-260:]) for it in items if "LỆCH" in (it["note"] or "")]
    print(f"Độ dài khối: {len(text)} ký tự")
    print(f"Bảng cuối: {len(items)} chỉ tiêu, sai {sai} ô, rà soát gắn cờ {bat}/{sai} ô sai.")
    print("\n".join(x for x in text.splitlines() if x.startswith(("**Rà soát", "**CẢNH BÁO", "**Dấu"))))

    # Cán bộ đính kèm tệp gốc: code tự mở tệp, so từng số.
    code, text = kn1(work, "doi_chieu", "--input", str(OUT))
    if code != 0:
        print(text)
        sys.exit(1)
    after = json.loads(Path(work, "items.json").read_text(encoding="utf-8"))
    changed = [i["data"]["ma"] for i, j in zip(items, after) if (i["data"]["ky_nay"], i["data"]["ky_truoc"]) != (j["data"]["ky_nay"], j["data"]["ky_truoc"])]
    print("\nSau đối chiếu tệp gốc:", next(x for x in text.splitlines() if x.startswith("**Đối chiếu")),
          "| số bị đổi:", changed or "không")
    for j in after:
        ok = "Đã đối chiếu" if j["status"] == "ok" else j["status"]
        print(f"  {j['data']['ma']:18} {'có quy tắc' if j['data']['ma'] in BY_MA else 'chưa quy tắc':12} {ok:13} "
              f"{' '.join(f'{k.split(chr(47))[1]}={v}' for k, v in (j.get('doi_chieu') or {}).items())}")


if __name__ == "__main__":
    main()
