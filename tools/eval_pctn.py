"""Đo `kn1 run` chế độ PCTN (Biểu 01/PCTN, năm 2026) trên bộ giả data/samples/pctn_2026, giả lập đoạn Cơ sở tri thức.

In: số ô tự chọn, số câu hỏi, số ô sai so với đáp án, số dòng 'Chưa có' (đúng ra phải = 123 - 62 = 61).
Chạy: python tools/eval_pctn.py [--giu <thư mục làm việc>]
"""
import json
import os
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path[:0] = [str(ROOT), str(ROOT / "tools")]
from cstt_sim import chunks, read_document  # noqa: E402
from eval_run import as_markdown  # noqa: E402

KN1 = ROOT / "skill" / "tong-hop-bao-cao" / "scripts" / "kn1.py"
SRC = ROOT / "data" / "samples" / "pctn_2026"


def kn1(work, *args):
    r = subprocess.run([sys.executable, str(KN1), *args], capture_output=True, text=True, encoding="utf-8",
                       env={**os.environ, "KN1_WORK_DIR": work})
    return r.returncode, r.stdout + r.stderr


def main():
    work = sys.argv[sys.argv.index("--giu") + 1] if "--giu" in sys.argv else tempfile.mkdtemp()
    Path(work).mkdir(parents=True, exist_ok=True)
    dap = json.loads((SRC / "_dap_an.json").read_text(encoding="utf-8"))
    files = [p for p in sorted(SRC.glob("*.*")) if p.suffix in (".docx", ".xlsx")]
    doan = [{"tep": p.name, "doan": c} for p in files for d in as_markdown(p) for c in reversed(chunks(d))]
    full = {p.name: "\n".join(read_document(d) for d in as_markdown(p)) for p in files}
    Path(work, "doan.json").write_text(json.dumps(doan, ensure_ascii=False), encoding="utf-8")
    Path(work, "t.json").write_text(json.dumps({"loai": "pctn", "nam": 2026, "ky_bao_cao": "năm 2026",
                                                "chi_tieu": []}, ensure_ascii=False), encoding="utf-8")
    args = ["run", "--cstt", str(Path(work, "doan.json")), "--targets", str(Path(work, "t.json"))]
    code, text = kn1(work, *args)
    truth = lambda ma, ky: (dap.get(ma) or [None, None])[1 if ky == "nay" else 0]

    def answer(q):
        ma, ky = q["chon"].split("/")
        want = truth(ma, ky)
        val = lambda p: p.split("|")[2].split()[0] if p.count("|") >= 2 else ""
        ok = [i for i, p in enumerate(q["phuong_an"], 1) if want is not None and val(p) in {str(want), str(want).replace(".", ",")}]
        return ok[0] if ok else 0

    chon = {}
    if code == 3 and json.loads(text).get("buoc") != "RA_SOAT":
        res = json.loads(text)
        print(f"Tự chọn: {res['da_tu_chon']} ô · phải hỏi: {len(res['can_chon'])} · thiếu nguồn: {len(res['can_tim'])}")
        chon = {q["chon"]: answer(q) for q in res["can_chon"]}
        Path(work, "c.json").write_text(json.dumps(chon), encoding="utf-8")
        args += ["--chon", str(Path(work, "c.json"))]
        code, text = kn1(work, *args)
    if code == 3 and json.loads(text).get("buoc") == "RA_SOAT":
        rs = json.loads(text)
        tv = [{"tep": f, "doan": full[f]} for f in rs["can_doc"] if f in full]
        Path(work, "tv.json").write_text(json.dumps(tv, ensure_ascii=False), encoding="utf-8")
        Path(work, "cl.json").write_text(json.dumps({q["chon"]: answer(q) for q in rs["chon_lai"]}), encoding="utf-8")
        print(f"Rà soát: đọc {len(tv)} tệp, chọn lại {len(rs['chon_lai'])} mục")
        code, text = kn1(work, *args, "--kiem", str(Path(work, "tv.json")), "--chon-lai", str(Path(work, "cl.json")))
    if code != 0:
        print(text[-3000:])
        sys.exit(1)
    items = json.loads(Path(work, "items.json").read_text(encoding="utf-8"))
    sai = 0
    for it in items:
        ma, d = it["data"]["ma"], it["data"]
        for ky, num in (("nay", d["gia_tri"]), ("truoc", d["gia_tri_truoc"])):
            want = truth(ma, ky)
            if (num is None) != (want is None) or (num is not None and abs(num - want) > 1e-9):
                sai += 1
                print(f"  SAI {ma}/{ky}: bảng={num} đáp án={want} ({it['status']}: {(it['note'] or '')[:80]})")
    chua_co = sum(i["status"] == "chua_co" for i in items)
    print(f"Bảng: {len(items)} chỉ tiêu · sai {sai} ô · Chưa có {chua_co} (đúng ra {len(items) - len(dap)})")
    print(f"Độ dài khối hiển thị: {len(text)} ký tự")
    return work


if __name__ == "__main__":
    main()
