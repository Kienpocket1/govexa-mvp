"""KN1 – Tổng hợp báo cáo (bản chạy trong app). LLM đọc/chọn/viết; số liệu do core.py xử lý."""
import json

from ... import db, llm, readers, word
from . import bao_cao_docx, excel_appendix, prompts
from .core import (HERE, allowed_numbers, apply_edit, build_items, draft_unknown_numbers, export_rows,  # noqa: F401
                   outline_text, plan)
from .rules import CHI_TIEU
from .schemas import BanThuyetMinh, ChiTieuList, ChonNhieu

META = {
    "id": "bao-cao", "title": "Tổng hợp báo cáo",
    "roles": ["lanh_dao", "van_phong", "chuyen_mon"],
    "accept": [".docx", ".xlsx", ".pdf"],
}
MOCK = json.loads((HERE / "mock.json").read_text(encoding="utf-8"))


def export(run, items, fmt, folder):
    ky = run["meta"].get("ky", "")
    rows = export_rows(items)
    if fmt == "xlsx":
        path = folder / "Phu_luc_tong_hop.xlsx"
        excel_appendix.write(rows, ky, path)
    else:
        path = folder / "Du_thao_bao_cao.docx"
        bao_cao_docx.write(path, ky, (run["draft"] or {}).get("muc", []), rows)
    return path


def run(ctx):
    files = ctx.files
    ocr = llm.ocr_with(MOCK["ocr"])
    chunks = ctx.step("Đọc tệp và gắn địa chỉ nguồn", lambda: db.save_chunks(ctx.run_id, readers.read_all(files, ocr)),
                      detail=lambda r: f"{len(files)} tệp, {len(r)} ô/đoạn")

    danh_muc = [{"ma": r["ma"], "ten": r["ten"]} for r in CHI_TIEU if not r.get("an")]
    outline = ctx.step("Đọc đề cương", lambda: llm.ask(
        prompts.DOC_DE_CUONG, {"de_cuong": outline_text(chunks), "danh_muc": danh_muc}, ChiTieuList, mock=MOCK["de_cuong"]),
        detail=lambda r: f"{len(r.chi_tieu)} chỉ tiêu, kỳ {r.ky_bao_cao}" + (f", hạn nộp {r.han_nop}" if r.han_nop else ""))
    db.set_meta(ctx.run_id, {"ky": outline.ky_bao_cao, "thang": outline.thang, "nam": outline.nam, "han_nop": outline.han_nop})

    def choose():
        reqs, cands = plan(outline.chi_tieu, chunks, outline.thang)
        picks = llm.ask(prompts.CHON_O, {"yeu_cau": reqs}, ChonNhieu, mock=MOCK["chon_o"], context={"cands": cands}).chon if reqs else []
        return picks, cands

    picks, cands = ctx.step("Tìm và chọn nguồn số liệu", choose, detail=lambda r: f"{len(r[0])} nguồn được chọn")

    items = ctx.step("Lấy số, tính toán và kiểm nguồn", lambda: build_items(outline.chi_tieu, picks, cands, files),
                     detail=lambda r: f"{sum(i['status'] != 'ok' for i in r)} điểm cần xem")
    db.save_items(ctx.run_id, items)

    bang = [{"chi_tieu": i["data"]["ten"], "don_vi": i["data"]["don_vi"], "ky_truoc": i["data"]["ky_truoc"],
             "ky_nay": i["data"]["ky_nay"], "so_sanh": i["data"]["so_sanh"], "trang_thai": i["status"], "ghi_chu": i.get("note")} for i in items]

    def write():
        d = llm.ask(prompts.VIET_THUYET_MINH, {"ky": outline.ky_bao_cao, "bang": bang}, BanThuyetMinh, mock=MOCK["thuyet_minh"]).model_dump()
        d["so_la"] = draft_unknown_numbers(d["muc"], items)
        return d

    draft = ctx.step("Viết thuyết minh và soát số", write,
                     detail=lambda r: "không có số lạ" if not r["so_la"] else f"{len(r['so_la'])} số lạ cần kiểm tra")
    db.set_draft(ctx.run_id, draft)
