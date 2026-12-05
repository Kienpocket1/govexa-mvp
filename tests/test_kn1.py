"""Chạy: python -m unittest tests.test_kn1 (cần sinh mẫu bằng tools/make_samples.py)."""
import json
import os
import unittest

import openpyxl
from pathlib import Path

from app import auth, config, llm, readers, verifier
from app.skills.bao_cao import math_verifier as mv
from app.skills.bao_cao import skill
from app.skills.bao_cao import core
from app.skills.bao_cao.candidates import filter_candidates
from app.skills.bao_cao.rules import BY_MA
from app.skills.bao_cao.schemas import ChonNhieu

ROOT = Path(__file__).resolve().parent.parent
SAMPLES = ROOT / "data" / "samples" / "bao_cao_T10"
EXPECTED = json.loads((ROOT / "tests" / "expected_bao_cao.json").read_text(encoding="utf-8"))


def sample_files():
    return [{"name": p.name, "path": str(p)} for p in sorted(SAMPLES.iterdir())]


def sample_chunks():
    os.environ["MOCK_MODE"] = "1"
    chunks = readers.read_all(sample_files(), llm.ocr_with(skill.MOCK["ocr"]))
    for i, c in enumerate(chunks):
        c["id"] = i
    return chunks


class Numbers(unittest.TestCase):
    def test_parse(self):
        for raw, want in [("1.264", 1264), ("97,1%", 97.1), ("186,5", 186.5), ("09", 9), (438, 438), ("1.234,5", 1234.5)]:
            self.assertEqual(mv.parse_vn_number(raw), want)
        self.assertIsNone(mv.parse_vn_number("—"))
        self.assertIsNone(mv.parse_vn_number(None))

    def test_format(self):
        self.assertEqual(mv.fmt_vn(1264.0), "1.264")
        self.assertEqual(mv.fmt_vn(186.5), "186,5")

    def test_math(self):
        self.assertEqual(mv.ty_le(431, 438), 98.4)
        self.assertIsNone(mv.ty_le(1, 0))
        self.assertEqual(mv.cong([1.0, 2.5]), 3.5)
        self.assertIsNone(mv.lay_1_gia_tri([1.0, 2.0]))
        self.assertEqual(mv.so_ky_truoc(438.0, 412.0), "+26")
        self.assertEqual(mv.so_ky_truoc(98.4, 97.1, True), "+1,3 điểm %")
        self.assertTrue(mv.tang_bat_thuong(9.0, 3.0, 2.0))
        self.assertFalse(mv.tang_bat_thuong(4.0, 3.0, 2.0))


class Verifier(unittest.TestCase):
    src = "Trong tháng phát hiện 09 trường hợp vi phạm trật tự xây dựng."

    def test_exact(self):
        self.assertIsNone(verifier.quote_ok("phát hiện 09 trường hợp", self.src))

    def test_invented_number_rejected(self):
        self.assertIsNotNone(verifier.quote_ok("phát hiện 19 trường hợp", self.src))

    def test_fuzzy_text_only(self):
        self.assertIsNone(verifier.quote_ok("phát hiên 09 truong hợp vi phạm trật tự xây dựng", self.src))

    def test_unknown_numbers(self):
        self.assertEqual(verifier.unknown_numbers("Tháng 10 tiếp nhận 438 và 500 hồ sơ", {"438"}), ["500"])


class Readers(unittest.TestCase):
    def test_locators(self):
        by = {c["locator"]: c for c in sample_chunks()}
        self.assertEqual(by["VHXH_T10.xlsx · Sheet1!C8"]["meta"]["raw"], 438)
        self.assertEqual(by["VHXH_T10.xlsx · Sheet1!C8"]["meta"]["col_label"], "Tháng 10")
        self.assertEqual(by["VHXH_T10.xlsx · Sheet1!C8"]["meta"]["unit"], "hồ sơ")
        self.assertEqual(by["VHXH_T10.xlsx · Sheet2!D4"]["meta"]["raw"], 1264)
        self.assertIn("09 trường hợp", by["DiaChinh_T10.docx · mục II.2"]["text"])
        self.assertIn("186,5", by["KinhTe_T10_scan.pdf · tr.2"]["text"])
        self.assertEqual(by["BC_T09.docx · Bảng 1, Dòng 2, Cột 3"]["meta"]["raw"], "412")


class Candidates(unittest.TestCase):
    def test_distractor_present_and_period_kept(self):
        loc = [c["locator"] for c in filter_candidates(BY_MA["tthc_tiep_nhan"], sample_chunks(), 10)]
        self.assertIn("VHXH_T10.xlsx · Sheet1!C8", loc)
        self.assertIn("VHXH_T10.xlsx · Sheet1!C7", loc)
        self.assertFalse(any("BC_T09" in x for x in loc))

    def test_department_never_beats_better_name_match(self):
        cell = lambda f, label, v: {"locator": f"{f} · {label}", "kind": "cell", "text": f"{label} | Tháng 10 | {v}",
                                    "meta": {"file": f, "row_label": label, "col_label": "Tháng 10", "unit": "", "raw": v}}
        chunks = [cell("VHXH_Thang_10.xlsx", "Số hộ nghèo đang rà soát", 21), cell("Van_phong_TTHC_Thang_10.xlsx", "Hồ sơ TTHC tiếp nhận", 444)]
        found = filter_candidates(BY_MA["tthc_tiep_nhan"], chunks, 10)
        self.assertEqual(found[0]["meta"]["raw"], 444)

    def test_blank_cell_gives_no_candidate(self):
        self.assertEqual(filter_candidates(BY_MA["kinh_phi_tro_cap"], sample_chunks(), 10), [])


class Pipeline(unittest.TestCase):
    def run_mock(self):
        os.environ["MOCK_MODE"] = "1"
        chunks = sample_chunks()
        targets = skill.ChiTieuList.model_validate(skill.MOCK["de_cuong"])
        reqs, cands = skill.plan(targets.chi_tieu, chunks, targets.thang)
        picks = ChonNhieu.model_validate(skill.MOCK["chon_o"], context={"cands": cands}).chon
        return skill.build_items(targets.chi_tieu, picks, cands, sample_files()), cands

    def test_expected(self):
        items, _ = self.run_mock()
        by = {i["data"]["ma"]: i for i in items}
        self.assertEqual(set(by), set(EXPECTED))
        for ma, want in EXPECTED.items():
            d = by[ma]["data"]
            for key in ("ky_truoc", "ky_nay", "so_sanh"):
                self.assertEqual(d[key], want[key], f"{ma}.{key}")
            self.assertEqual(by[ma]["status"], want["status"], ma)
            self.assertIn(want["nguon"], d["nguon"], ma)

    def test_draft_has_no_unknown_number(self):
        items, _ = self.run_mock()
        allowed = skill.allowed_numbers(items)
        for m in skill.MOCK["thuyet_minh"]["muc"]:
            self.assertEqual(verifier.unknown_numbers(m["noi_dung"], allowed), [])

    def test_month_word_does_not_eat_numbers(self):
        # 'trong tháng 1.425.000.000': không được coi 'tháng 1' là ngày tháng (lỗi gặp trên MSagent).
        self.assertEqual(verifier.unknown_numbers("Tổng thu trong tháng 1.425.000.000 đồng", {"1.425.000.000"}), [])
        self.assertEqual(verifier.unknown_numbers("Tổng thu trong tháng 1425 triệu đồng", {"1.425.000.000"}), ["1425"])
        self.assertEqual(verifier.unknown_numbers("Tháng 10/2026, năm 2026, ngày 15/10/2026", set()), [])

    def test_list_numbering_is_not_data(self):
        # '5. Số hộ nghèo…' trong bản nháp: số thứ tự liệt kê, không phải số liệu (lỗi gặp trên MSagent).
        self.assertEqual(verifier.unknown_numbers("4. Lượt khám 424 lượt. 5. Số hộ nghèo 21 hộ.", {"424", "21"}), [])
        self.assertEqual(verifier.unknown_numbers("Số hộ nghèo 5 hộ.", {"21"}), ["5"])

    def test_draft_keeps_hedge_word(self):
        # Bảng ghi 'trên 99%': thuyết minh ghi '99%' là biến số ước lượng thành số chính xác.
        items = [{"status": "can_xac_minh", "data": {"ma": "moi_1", "ten": "Tỷ lệ học sinh đến lớp", "ky_nay": "trên 99%",
                                                      "ky_truoc": "trên 99%", "so_sanh": "—"}}]
        bad = core.draft_misplaced([{"tieu_de": "I", "noi_dung": "Tỷ lệ học sinh đến lớp 99% [Cần xác minh]."}], items)
        self.assertTrue(any("phải giữ chữ 'trên'" in e for e in bad), bad)
        self.assertEqual(core.draft_misplaced([{"tieu_de": "I", "noi_dung": "Tỷ lệ học sinh đến lớp đạt trên 99% [Cần xác minh]."}], items), [])

    def test_pick_outside_candidates_rejected(self):
        _, cands = self.run_mock()
        bad = {"chon": [{"ma": "tthc_tiep_nhan", "ky": "nay", "ma_o": "VHXH_T10.xlsx · Sheet9!Z9"}]}
        with self.assertRaises(ValueError):
            ChonNhieu.model_validate(bad, context={"cands": cands})

    def test_missing_rule_means_no_calculation(self):
        targets = [skill.ChiTieuList.model_validate({"ky_bao_cao": "x", "thang": 10, "nam": 2026, "chi_tieu": [{"ten_goc": "Chỉ tiêu lạ"}]}).chi_tieu[0]]
        item = skill.build_items(targets, [], {}, [])[0]
        self.assertEqual((item["status"], item["data"]["ky_nay"]), ("can_xac_minh", "Chưa có"))


class GeminiSet(unittest.TestCase):
    """Bộ 5 tệp văn xuôi do Gemini sinh: đề cương có chỉ tiêu chưa có quy tắc."""

    NN = "Bao_cao_Nong_nghiep_Dia_chinh_Thang_10.docx · đoạn 4"
    TC = "Bao_cao_Tai_chinh_Ke_toan_Thang_10.docx · đoạn 4"
    GD = "Bao_cao_Van_hoa_Xa_hoi_Thang_10.docx · đoạn 5"

    def build(self, chi_tieu, chon):
        folder = ROOT / "tests" / "fixtures" / "bao_cao_gemini"
        files = [{"name": p.name, "path": str(p)} for p in sorted(folder.iterdir())]
        chunks = readers.read_all(files, lambda *a, **k: "")
        for i, c in enumerate(chunks):
            c["id"] = i
        targets = skill.ChiTieuList.model_validate({"ky_bao_cao": "tháng 10/2026", "thang": 10, "nam": 2026, "chi_tieu": chi_tieu}).chi_tieu
        reqs, cands = skill.plan(targets, chunks, 10)
        picks = ChonNhieu.model_validate({"chon": chon}, context={"cands": cands}).chon
        return skill.build_items(targets, picks, cands, files), reqs

    def test_wrong_quantity_is_flagged(self):
        """Năng suất 58 tạ/ha bị gán nhầm vào chỉ tiêu diện tích (ha) thì không được ghi là đã đối chiếu."""
        items, _ = self.build([{"ten_goc": "Năng suất thu hoạch lúa vụ Mùa", "ma": "dien_tich_lua"}],
                              [{"ma": "dien_tich_lua", "ky": "nay", "ma_o": self.NN, "quote": "năng suất bình quân ước đạt 58 tạ/ha", "gia_tri": "58"}])
        self.assertEqual(items[0]["status"], "can_xac_minh")
        self.assertIn("Đơn vị", items[0]["note"])

    def test_no_rule_still_found_but_never_verified(self):
        items, reqs = self.build(
            [{"ten_goc": "Tổng thu ngân sách xã tháng 10"}, {"ten_goc": "Tỷ lệ học sinh đến lớp tại các trường"},
             {"ten_goc": "Tình hình an ninh chính trị, trật tự an toàn xã hội"}],
            [{"ma": "moi_1", "ky": "nay", "ma_o": self.TC, "quote": "Tổng thu ngân sách xã tháng 10 ước đạt: 1.250.000.000 đồng", "gia_tri": "1.250.000.000"},
             {"ma": "moi_2", "ky": "nay", "ma_o": self.GD, "quote": "tỷ lệ chuyên cần (học sinh đến lớp) đạt trên 99%", "gia_tri": "99"}])
        thu, hs, an_ninh = items
        self.assertEqual((thu["data"]["ky_nay"], thu["data"]["don_vi"], thu["data"]["nguon"]), ("1.250.000.000", "đồng", self.TC))
        self.assertEqual((hs["data"]["ky_nay"], hs["data"]["don_vi"]), ("99", "%"))
        self.assertEqual(an_ninh["data"]["ky_nay"], "Chưa có")
        self.assertTrue(all(i["status"] == "can_xac_minh" and i["data"]["so_sanh"] == "—" for i in items))
        self.assertFalse(any(r["ky"] == "truoc" for r in reqs), "báo cáo tháng 10 không được làm nguồn cho tháng 9")


class CsttMode(unittest.TestCase):
    """Chế độ Cơ sở tri thức: trợ lý dán đoạn tìm được, kn1 kiểm. Không dòng nào được 'Đã đối chiếu'."""
    Y_TE = ("## Y te\n| Y TẾ THÁNG {m}/2026 (Dữ liệu giả lập) | | | | |\n| --- | --- | --- | --- | --- |\n"
            "| STT | Chỉ tiêu | Đơn vị tính | Tháng {p} | Tháng {m} |\n"
            "| 1 | Tổng lượt khám chữa bệnh tại Trạm Y tế | lượt | {a} | {b} |\n| 2 | Trong đó: lượt khám BHYT | lượt | {c} | {d} |")
    DOAN = [
        {"tep": "De_cuong_Bao_cao_Thang_10.docx", "doan": "ĐỀ CƯƠNG BÁO CÁO THÁNG 10/2026\n1\\. Lượt khám BHYT (lượt)\n2\\. Số hộ cận nghèo đang rà soát (hộ)"},
        {"tep": "VHXH_Y_te_Thang_10.xlsx", "doan": Y_TE.format(m=10, p=9, a=407, b=534, c=316, d=424)},
        {"tep": "VHXH_Y_te_Thang_09.xlsx", "doan": Y_TE.format(m=9, p=8, a=515, b=407, c=421, d=316)},
    ]

    # Trợ lý đã tìm lại chỉ tiêu trống cả hai kỳ (hộ cận nghèo) mà không thấy.
    NONE = [{"cho": "moi_2/nay", "khong_tim_thay": True}, {"cho": "moi_2/truoc", "khong_tim_thay": True}]

    def kn1(self, *args):
        import subprocess
        import sys
        r = subprocess.run([sys.executable, str(ROOT / "skill" / "tong-hop-bao-cao" / "scripts" / "kn1.py"), *args],
                           capture_output=True, text=True, encoding="utf-8", env={**os.environ, "KN1_WORK_DIR": self.work})
        return r.returncode, r.stdout + r.stderr

    def setUp(self):
        import tempfile
        self.tmp = tempfile.TemporaryDirectory()
        self.work = self.tmp.name
        Path(self.work, "doan.json").write_text(json.dumps(self.DOAN, ensure_ascii=False), encoding="utf-8")
        Path(self.work, "t.json").write_text(json.dumps({"ky_bao_cao": "tháng 10/2026", "thang": 10, "chi_tieu": [
            {"ten_goc": "Lượt khám BHYT", "ma": "kham_bhyt"}, {"ten_goc": "Số hộ cận nghèo đang rà soát", "ma": None}]},
            ensure_ascii=False), encoding="utf-8")

    def tearDown(self):
        self.tmp.cleanup()

    def test_markdown_table_becomes_cells(self):
        cells = [c for c in readers.read_cstt(self.DOAN[1:2]) if c["kind"] == "cell"]
        bhyt = next(c for c in cells if "BHYT" in c["meta"]["row_label"] and c["meta"]["col_label"] == "Tháng 10")
        self.assertEqual((bhyt["meta"]["raw"], bhyt["meta"]["unit"], bhyt["meta"]["cstt"]), ("424", "lượt", True))

    def test_flow_never_verified_and_lists_missing_searches(self):
        code, text = self.kn1("ingest", "--cstt", str(Path(self.work, "doan.json")))
        self.assertEqual(code, 0, text)
        self.assertIn("Lượt khám BHYT", text)
        code, text = self.kn1("candidates", "--targets", str(Path(self.work, "t.json")))
        res = json.loads(text)
        req = {(r["ma"], r["ky"]): r for r in res["yeu_cau"]}
        # Mỗi kỳ chỉ thấy ô của đúng tháng: kỳ trước không thể chọn ô 'Tháng 10'.
        self.assertTrue(all("Tháng 10" in u["noi_dung"] for u in req[("kham_bhyt", "nay")]["ung_vien"]))
        self.assertTrue(all("Tháng 9" in u["noi_dung"] for u in req[("kham_bhyt", "truoc")]["ung_vien"]))
        self.assertIn("moi_2", {x["ma"] for x in res["can_tim_them"]})  # hộ nghèo chưa có đoạn nào -> phải tìm thêm
        pick = lambda ky: next(u["ma_o"] for u in req[("kham_bhyt", ky)]["ung_vien"] if "BHYT" in u["noi_dung"])
        Path(self.work, "p.json").write_text(json.dumps([{"ma": "kham_bhyt", "ky": "nay", "ma_o": pick("nay")},
                                                         {"ma": "kham_bhyt", "ky": "truoc", "ma_o": pick("truoc")}]), encoding="utf-8")
        choices = [{"ma": "kham_bhyt", "ky": "nay", "ma_o": pick("nay")}, {"ma": "kham_bhyt", "ky": "truoc", "ma_o": pick("truoc")}]
        code, text = self.kn1("build", "--picks", str(Path(self.work, "p.json")))
        self.assertNotEqual(code, 0)  # hộ nghèo chưa tìm, chưa khai -> không cho build
        self.assertIn("moi_2", text)
        missing = [x for x in res["can_tim_them"]]
        Path(self.work, "p.json").write_text(json.dumps({"chon": choices, "da_tim_khong_thay": missing}), encoding="utf-8")
        code, text = self.kn1("build", "--picks", str(Path(self.work, "p.json")))
        self.assertEqual(code, 0, text)
        self.assertEqual(text.count("chưa đối chiếu tự động"), 1)  # ghi một lần dưới bảng, không lặp mỗi dòng
        self.assertRegex(text, r"Dấu KN1: [0-9A-F]{8} · 2 chỉ tiêu")
        # Cột Câu trích: nguyên văn hàng bảng CSTT của cả hai kỳ, kèm tên tệp.
        trich = next(i for i in json.loads(Path(self.work, "items.json").read_text(encoding="utf-8"))
                     if i["data"]["ma"] == "kham_bhyt")["trich"]
        self.assertIn("Kỳ này (VHXH_Y_te_Thang_10.xlsx): | STT | Chỉ tiêu | Đơn vị tính | Tháng 9 | Tháng 10 | "
                      "| 2 | Trong đó: lượt khám BHYT | lượt | 316 | 424 |", trich)
        self.assertIn("Kỳ trước (", trich)
        items = json.loads(Path(self.work, "items.json").read_text(encoding="utf-8"))
        bhyt = next(i for i in items if i["data"]["ma"] == "kham_bhyt")
        self.assertEqual((bhyt["data"]["ky_nay"], bhyt["data"]["ky_truoc"], bhyt["data"]["so_sanh"]), ("424", "316", "+108"))
        self.assertNotIn("ok", {i["status"] for i in items})
        self.assertIn("chưa đối chiếu tự động", bhyt["note"])

    def test_run_autopicks_and_asks_only_whats_missing(self):
        # Trợ lý bỏ sót chỉ tiêu của đề cương: từ chối, nêu đúng dòng thiếu.
        Path(self.work, "t1.json").write_text(json.dumps({"ky_bao_cao": "tháng 10/2026", "thang": 10, "chi_tieu": [
            {"ten_goc": "Lượt khám BHYT", "ma": "kham_bhyt"}]}, ensure_ascii=False), encoding="utf-8")
        code, text = self.kn1("run", "--cstt", str(Path(self.work, "doan.json")), "--targets", str(Path(self.work, "t1.json")))
        self.assertEqual(code, 1, text)
        self.assertIn("thiếu 1 chỉ tiêu có trong đề cương: Số hộ cận nghèo đang rà soát", text)
        args = ["run", "--cstt", str(Path(self.work, "doan.json")), "--targets", str(Path(self.work, "t.json"))]
        code, text = self.kn1(*args)
        self.assertEqual(code, 3, text)
        res = json.loads(text)
        self.assertEqual([m["chon"] for m in res["can_tim"]], ["moi_2/nay", "moi_2/truoc"])  # hộ nghèo: không có đoạn
        self.assertEqual(res["can_chon"], [])  # BHYT khớp tên, cùng giá trị -> tự chọn, không hỏi
        Path(self.work, "c.json").write_text(json.dumps({"moi_2/nay": 0, "moi_2/truoc": 0}), encoding="utf-8")
        code, text = self.kn1(*args, "--chon", str(Path(self.work, "c.json")))
        self.assertEqual(code, 3, text)  # chưa trình bảng khi chưa rà soát toàn văn
        res = json.loads(text)
        self.assertEqual((res["buoc"], res["can_doc"], res["chon_lai"]), ("RA_SOAT", ["VHXH_Y_te_Thang_10.xlsx"], []))
        Path(self.work, "tv.json").write_text(json.dumps([self.DOAN[1], *self.NONE], ensure_ascii=False), encoding="utf-8")
        code, text = self.kn1(*args, "--chon", str(Path(self.work, "c.json")), "--kiem", str(Path(self.work, "tv.json")))
        self.assertEqual(code, 0, text)
        bhyt = next(i for i in json.loads(Path(self.work, "items.json").read_text(encoding="utf-8")) if i["data"]["ma"] == "kham_bhyt")
        self.assertEqual((bhyt["data"]["ky_nay"], bhyt["data"]["ky_truoc"], bhyt["status"]), ("424", "316", "can_xac_minh"))
        self.assertEqual(bhyt["ra_soat"], {"nay": "khop", "truoc": "khop"})
        self.assertIn("Dấu KN1", text)
        self.assertIn("| STT | Chỉ tiêu |", text)
        self.assertNotIn("Câu trích |", text)  # bảng chat ngắn; câu trích xem theo STT
        code, src = self.kn1("source", "--ma", "1")
        self.assertEqual(code, 0, src)
        self.assertIn("| 2 | Trong đó: lượt khám BHYT | lượt | 316 | 424 |", json.loads(src)["cau_trich"])
        self.after_table()

    def after_table(self):
        """Sau bảng: sửa theo STT/kỳ trước, kiểm bản nháp (số lạ, số đặt sai chỗ, ngược chiều, thiếu nhãn, lời đánh giá), xuất khi duyệt."""
        draft = lambda s: (Path(self.work, "dr.json").write_text(json.dumps({"muc": [{"tieu_de": "I", "noi_dung": s}]}, ensure_ascii=False),
                                                              encoding="utf-8"), self.kn1("check", "--draft", str(Path(self.work, "dr.json"))))[1]
        self.assertIn("thiếu nhãn", draft("Lượt khám BHYT đạt 424 lượt.")[1])  # dòng Cần xác minh
        # Trợ lý tự sửa (không có câu người dùng chứa số) hoặc quên --ky: từ chối.
        self.assertEqual(self.kn1("edit", "--ma", "1", "--ky", "truoc", "--value", "316", "--loi-can-bo", "chọn lại cho khớp")[0], 1)
        self.assertEqual(self.kn1("edit", "--ma", "1", "--value", "300", "--loi-can-bo", "300")[0], 2)
        code, text = self.kn1("edit", "--ma", "1", "--ky", "truoc", "--value", "300", "--loi-can-bo", "Kỳ trước BHYT là 300 lượt")
        self.assertEqual(code, 0, text)
        self.assertIn("| 300 | 424 | +124 |", text)  # so sánh tính lại
        self.assertIn("Cán bộ đã sửa kỳ trước", text)
        self.assertIn("'425' trong câu \"Lượt khám BHYT 425 lượt.\"", draft("Lượt khám BHYT 425 lượt.")[1])  # lỗi chỉ đúng câu
        for bad in ("Lượt khám BHYT 425 lượt.", "Lượt khám BHYT giảm 124 lượt.", "Số hộ nghèo 424 hộ.",
                    "Lượt khám BHYT đạt 424 lượt, kết quả tích cực."):
            self.assertEqual(draft(bad)[0], 1, bad)
        self.assertEqual(self.kn1("export")[0], 2)  # chưa duyệt
        code, text = draft("Lượt khám BHYT đạt 424 lượt, tăng 124 lượt [Cần xác minh].")
        self.assertEqual(code, 0, text)
        code, text = self.kn1("export", "--approved", "--output", str(Path(self.work, "out")))
        self.assertEqual(code, 0, text)
        xlsx = openpyxl.load_workbook(json.loads(text)["da_xuat"][1]).active
        self.assertEqual([c.value for c in xlsx[4]][:5], [1, "Lượt khám BHYT", "lượt", "300", "424"])
        from docx import Document  # dự thảo theo thể thức NĐ 30/2020, toàn bộ Times New Roman, bảng ở Phụ lục
        doc = Document(json.loads(text)["da_xuat"][0])
        texts = [p.text for p in doc.paragraphs]
        self.assertIn("BÁO CÁO (dự thảo)", texts)
        self.assertIn("(Có phụ lục kèm theo)", texts)
        self.assertTrue(any(t.endswith("./.") for t in texts))
        self.assertEqual({r.font.name for p in doc.paragraphs for r in p.runs if r.text.strip()}, {"Times New Roman"})
        self.assertEqual([c.text for c in doc.tables[-1].rows[1].cells][:5], ["1", "Lượt khám BHYT", "lượt", "300", "424"])

    def run_with_review(self, doan, kiem, chon=None, chon_lai=None):
        Path(self.work, "d.json").write_text(json.dumps(doan, ensure_ascii=False), encoding="utf-8")
        Path(self.work, "tv.json").write_text(json.dumps([*kiem, *self.NONE], ensure_ascii=False), encoding="utf-8")
        Path(self.work, "c.json").write_text(json.dumps(chon if chon is not None else {"moi_2/nay": 0, "moi_2/truoc": 0}), encoding="utf-8")
        Path(self.work, "cl.json").write_text(json.dumps(chon_lai or {}), encoding="utf-8")
        return self.kn1("run", "--cstt", str(Path(self.work, "d.json")), "--targets", str(Path(self.work, "t.json")),
                        "--chon", str(Path(self.work, "c.json")), "--kiem", str(Path(self.work, "tv.json")),
                        "--chon-lai", str(Path(self.work, "cl.json")))

    def test_review_flags_number_that_full_text_contradicts(self):
        # Đoạn tìm kiếm ghi 424, toàn văn tệp ghi 425: code tự chọn lại trên toàn văn -> LỆCH, không tự sửa số.
        full = {**self.DOAN[1], "doan": self.DOAN[1]["doan"].replace("| 424 |", "| 425 |")}
        code, text = self.run_with_review(self.DOAN, [full])
        self.assertEqual(code, 0, text)
        bhyt = next(i for i in json.loads(Path(self.work, "items.json").read_text(encoding="utf-8")) if i["data"]["ma"] == "kham_bhyt")
        self.assertEqual((bhyt["data"]["ky_nay"], bhyt["ra_soat"]["nay"]), ("424", "lech"))
        self.assertIn("CẢNH BÁO", text)
        self.assertIn("425", bhyt["note"])
        # Còn ô LỆCH: không cho soạn thuyết minh cho đến khi cán bộ sửa/xác nhận ô đó.
        Path(self.work, "dr.json").write_text(json.dumps({"muc": [{"tieu_de": "I", "noi_dung": "Lượt khám BHYT 424 lượt [Cần xác minh]."}]},
                                                         ensure_ascii=False), encoding="utf-8")
        code, err = self.kn1("check", "--draft", str(Path(self.work, "dr.json")))
        self.assertEqual(code, 1)
        self.assertIn("LỆCH", err)
        self.kn1("edit", "--ma", "kham_bhyt", "--ky", "nay", "--value", "425", "--loi-can-bo", "Số đúng là 425")
        self.assertEqual(self.kn1("check", "--draft", str(Path(self.work, "dr.json")))[0], 1)  # 424 không còn trong bảng
        Path(self.work, "dr.json").write_text(json.dumps({"muc": [{"tieu_de": "I", "noi_dung": "Lượt khám BHYT 425 lượt."}]},
                                                         ensure_ascii=False), encoding="utf-8")
        code, text = self.kn1("check", "--draft", str(Path(self.work, "dr.json")))
        self.assertEqual(code, 0, text)

    def test_review_flags_assistant_changing_its_answer(self):
        doan = self.DOAN + [{"tep": "VHXH_Y_te_Thang_10.xlsx", "doan": "Số hộ cận nghèo đang rà soát là 21 hộ, giảm 3 hộ."},
                            {"tep": "VHXH_Y_te_Thang_09.xlsx", "doan": "Số hộ cận nghèo đang rà soát là 24 hộ."}]
        # Lần 1 chọn '3' (sai). Lần 2 trên danh sách đảo thứ tự [3, 21] chọn 2 -> 21: khác số -> LỆCH, hiện cả hai.
        code, text = self.run_with_review(doan, doan[1:], {"moi_2/nay": 2}, {"moi_2/nay": 2})
        self.assertEqual(code, 0, text)
        ngheo = next(i for i in json.loads(Path(self.work, "items.json").read_text(encoding="utf-8")) if i["data"]["ma"] == "moi_2")
        self.assertEqual((ngheo["data"]["ky_nay"], ngheo["ra_soat"]["nay"]), ("3", "lech"))
        self.assertIn("[số 21]", ngheo["note"])
        # Lần 2 chọn đúng lại số cũ -> khớp.
        code, text = self.run_with_review(doan, doan[1:], {"moi_2/nay": 2}, {"moi_2/nay": 1})
        ngheo = next(i for i in json.loads(Path(self.work, "items.json").read_text(encoding="utf-8")) if i["data"]["ma"] == "moi_2")
        self.assertEqual(ngheo["ra_soat"]["nay"], "khop")

    def test_review_requires_every_source_file(self):
        code, text = self.run_with_review(self.DOAN, [])
        self.assertNotEqual(code, 0)
        self.assertIn("VHXH_Y_te_Thang_10.xlsx", text)

    # Kết quả read_document thật của MSagent: đoạn 2 mất hàng tiêu đề cột, lấy hàng tên biểu làm tiêu đề markdown.
    WEKNORA = ("<retrieval><document><chunk index=\"0\"><content>## Y te\n\n| | | | | |\n| --- | --- | --- | --- | --- |\n"
               "| Y TẾ THÁNG 10/2026 (Dữ liệu giả lập) | | | | |\n| STT | Chỉ tiêu | Đơn vị tính | Tháng 9 | Tháng 10 |\n"
               "| 1 | Tổng lượt khám chữa bệnh tại Trạm Y tế | lượt | 407 | 534 |\n</content></chunk>"
               "<chunk index=\"1\"><content>| Y TẾ THÁNG 10/2026 (Dữ liệu giả lập) | | | | |\n| --- | --- | --- | --- | --- |\n"
               "| 2 | Trong đó: lượt khám BHYT | lượt | 316 | 424 |\n</content></chunk></document></retrieval>")

    def test_scan_ocr_kept_ai_caption_dropped(self):
        x = ('<chunk type="image_ocr"><content>Kinh phí chi trả trợ cấp xã hội trong tháng 10\nlà 224 triệu đồng.</content>'
             ' ![Tóm tắt AI: chi 999 triệu đồng](resource://a)</chunk>'
             '<chunk type="image_caption"><content>Tóm tắt: chi 888 triệu đồng.</content></chunk>')
        texts = [c["text"] for c in readers.read_cstt([{"tep": "LDTBXH_Thang_10_scan.pdf", "doan": x}])]
        self.assertEqual(texts, ["Kinh phí chi trả trợ cấp xã hội trong tháng 10 là 224 triệu đồng."])  # dòng ngắt được nối

    def test_continuation_chunk_gets_column_header_back(self):
        cells = [c for c in readers.read_cstt([{"tep": "VHXH_Thang_10.xlsx", "doan": self.WEKNORA}]) if c["kind"] == "cell"]
        got = {(c["meta"]["row_label"], c["meta"]["col_label"]): c["meta"]["raw"] for c in cells}
        self.assertEqual(got[("Trong đó: lượt khám BHYT", "Tháng 10")], "424")
        self.assertEqual(got[("Trong đó: lượt khám BHYT", "Tháng 9")], "316")
        # Chỉ có đoạn 2 (tìm kiếm trả về riêng): không biết cột nào -> đánh dấu, không bao giờ tự chọn.
        alone = self.WEKNORA[self.WEKNORA.index("<chunk index=\"1\">"):]
        cells = [c for c in readers.read_cstt([{"tep": "VHXH_Thang_10.xlsx", "doan": alone}]) if c["kind"] == "cell"]
        self.assertTrue(cells and all(c["meta"]["khong_ro_cot"] for c in cells))

    VP = ("| VĂN PHÒNG THÁNG {m} | | |\n| --- | --- | --- |\n| Chỉ tiêu | Số lượng | Đơn vị |\n"
          "| Hồ sơ TTHC tiếp nhận | {a} | hồ sơ |\n| Hồ sơ giải quyết đúng hạn | {b} | hồ sơ |")

    @staticmethod
    def outline(*names):
        """Đoạn đề cương chỉ gồm các chỉ tiêu của test (kn1 run bắt targets phủ đủ đề cương)."""
        return {"tep": "De_cuong_Bao_cao_Thang_10.docx",
                "doan": "ĐỀ CƯƠNG BÁO CÁO THÁNG 10/2026\n" + "\n".join(f"{i}\\. {n}" for i, n in enumerate(names, 1))}

    def rate_run(self, ten, chon=None, chon_lai=None):
        doan = [self.outline(ten), {"tep": "Van_phong_TTHC_Thang_10.xlsx", "doan": self.VP.format(m=10, a=444, b=435)},
                {"tep": "Van_phong_TTHC_Thang_09.xlsx", "doan": self.VP.format(m=9, a=441, b=430)}]
        Path(self.work, "t.json").write_text(json.dumps({"ky_bao_cao": "tháng 10/2026", "thang": 10, "chi_tieu": [
            {"ten_goc": ten, "ma": "tthc_dung_han"}]}, ensure_ascii=False), encoding="utf-8")
        code, text = self.run_with_review(doan, doan[1:], chon or {}, chon_lai or {})
        self.assertEqual(code, 0, text)
        return json.loads(Path(self.work, "items.json").read_text(encoding="utf-8"))[0]

    def test_rate_previous_period_is_computed_never_a_count(self):
        # Kỳ trước không có ô %: code tính 430/441, không lấy số hồ sơ 430 làm tỷ lệ.
        it = self.rate_run("Tỷ lệ hồ sơ giải quyết đúng hạn")
        self.assertEqual((it["data"]["ky_truoc"], it["data"]["ky_nay"]), ("97,5%", "98%"))
        self.assertEqual(it["status"], "can_xac_minh")  # tính từ số CSTT: không bao giờ 'Đã đối chiếu'

    def original_files(self, bhyt_now=424):
        """Tệp gốc cán bộ đính kèm: Excel thật, cùng tên tệp với CSTT."""
        import openpyxl
        src = Path(self.work, "goc")
        src.mkdir(exist_ok=True)
        for m, p, a, b, c, d in ((10, 9, 407, 534, 316, bhyt_now), (9, 8, 515, 407, 421, 316)):
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append([f"Y TẾ THÁNG {m}/2026 (Dữ liệu giả lập)"])
            ws.append(["STT", "Chỉ tiêu", "Đơn vị tính", f"Tháng {p}", f"Tháng {m}"])
            ws.append([1, "Tổng lượt khám chữa bệnh tại Trạm Y tế", "lượt", a, b])
            ws.append([2, "Trong đó: lượt khám BHYT", "lượt", c, d])
            (src / f"h{m}").mkdir(exist_ok=True)  # MSagent: mỗi tệp đính kèm một thư mục con
            wb.save(src / f"h{m}" / f"VHXH_Y_te_Thang_{m:02d}.xlsx")
        return src

    def test_doi_chieu_upgrades_rule_rows_that_match_original(self):
        code, text = self.run_with_review(self.DOAN, self.DOAN[1:])
        self.assertEqual(code, 0, text)
        code, text = self.kn1("doi_chieu", "--input", str(self.original_files()))
        self.assertEqual(code, 0, text)
        items = {i["data"]["ma"]: i for i in json.loads(Path(self.work, "items.json").read_text(encoding="utf-8"))}
        self.assertEqual(items["kham_bhyt"]["status"], "ok")  # có quy tắc, khớp tệp gốc cả hai kỳ
        self.assertEqual(items["kham_bhyt"]["doi_chieu"], {"kham_bhyt/nay": "khop", "kham_bhyt/truoc": "khop"})
        self.assertIn("Đã đối chiếu", text)
        self.assertIn("Đối chiếu tệp gốc:** khớp: 2", text)
        self.assertIn("Khớp tệp gốc (VHXH_Y_te_Thang_10.xlsx).", items["kham_bhyt"]["note"])
        self.assertIn("(Đã đối chiếu 1 · Cần xác minh 1)", text)  # số đếm trạng thái đi liền Dấu KN1
        self.assertIn("**Bước tiếp theo:**", text)

    def test_run_cross_checks_when_originals_already_attached(self):
        src = self.original_files()
        os.environ["WEKNORA_SESSION_INPUT_DIR"] = str(src)
        try:
            code, text = self.run_with_review(self.DOAN, self.DOAN[1:])
        finally:
            del os.environ["WEKNORA_SESSION_INPUT_DIR"]
        self.assertEqual(code, 0, text)
        self.assertIn("Đối chiếu tệp gốc:** khớp: 2", text)  # cùng lượt, không cần lệnh thứ hai

    def test_doi_chieu_without_table_says_rerun(self):
        code, text = self.kn1("doi_chieu", "--input", str(self.original_files()))
        self.assertNotEqual(code, 0)
        self.assertIn("Chạy lại TOÀN BỘ", text)
        self.assertIn("KHÔNG tự đọc tệp", text)

    def test_doi_chieu_flags_mismatch_and_missing_file(self):
        self.run_with_review(self.DOAN, self.DOAN[1:])
        src = self.original_files(bhyt_now=425)
        (src / "h9" / "VHXH_Y_te_Thang_09.xlsx").unlink()
        code, text = self.kn1("doi_chieu", "--input", str(src))
        self.assertEqual(code, 0, text)
        bhyt = next(i for i in json.loads(Path(self.work, "items.json").read_text(encoding="utf-8")) if i["data"]["ma"] == "kham_bhyt")
        self.assertEqual(bhyt["status"], "can_xac_minh")
        self.assertIn("ghi 425", bhyt["note"])  # tệp gốc ghi 425, bảng 424 -> LỆCH, không tự sửa
        self.assertEqual(bhyt["data"]["ky_nay"], "424")

    def test_rate_code_dropped_when_outline_asks_for_a_count(self):
        it = self.rate_run("Hồ sơ TTHC giải quyết đúng hạn", {"moi_1/nay": 1, "moi_1/truoc": 1}, {"moi_1/nay": 2, "moi_1/truoc": 2})
        self.assertEqual((it["data"]["ma"], it["data"]["ky_nay"], it["data"]["ky_truoc"]), ("moi_1", "435", "430"))

    def test_auto_code_and_fill_missing_previous_period_from_sibling_file(self):
        t10 = {"tep": "Van_phong_TTHC_Thang_10.xlsx", "doan": self.VP.format(m=10, a=444, b=435)}
        t09 = {"tep": "Van_phong_TTHC_Thang_09.xlsx", "doan": self.VP.format(m=9, a=441, b=430)}
        Path(self.work, "t.json").write_text(json.dumps({"ky_bao_cao": "tháng 10/2026", "thang": 10, "chi_tieu": [
            {"ten_goc": "Hồ sơ TTHC tiếp nhận", "ma": None}]}, ensure_ascii=False), encoding="utf-8")
        Path(self.work, "d.json").write_text(json.dumps([self.outline("Hồ sơ TTHC tiếp nhận"), t10], ensure_ascii=False), encoding="utf-8")
        Path(self.work, "c.json").write_text(json.dumps({"tthc_tiep_nhan/truoc": 0}), encoding="utf-8")  # trợ lý lười: "không có"
        args = ["run", "--cstt", str(Path(self.work, "d.json")), "--targets", str(Path(self.work, "t.json")),
                "--chon", str(Path(self.work, "c.json"))]
        code, text = self.kn1(*args)
        self.assertEqual(code, 3, text)
        self.assertIn("Van_phong_TTHC_Thang_09.xlsx", json.loads(text)["can_doc"])  # bắt đọc tệp cùng bộ phận tháng 9
        Path(self.work, "tv.json").write_text(json.dumps([t10, t09], ensure_ascii=False), encoding="utf-8")
        code, text = self.kn1(*args, "--kiem", str(Path(self.work, "tv.json")))
        self.assertEqual(code, 0, text)
        it = json.loads(Path(self.work, "items.json").read_text(encoding="utf-8"))[0]
        self.assertEqual((it["data"]["ma"], it["data"]["ky_truoc"], it["data"]["ky_nay"], it["data"]["so_sanh"]),
                         ("tthc_tiep_nhan", "441", "444", "+3"))  # code tự gán mã, tự bổ sung kỳ trước
        self.assertEqual(it["ra_soat"]["truoc"], "bo_sung")
        self.assertIn("bổ sung từ toàn văn Van_phong_TTHC_Thang_09.xlsx", it["note"])

    def test_both_periods_missing_forces_search_then_fills(self):
        qp = lambda m, n: {"tep": f"Bao_cao_Quoc_phong_An_ninh_Thang_{m:02d}.docx",
                           "doan": f"2. An ninh: xảy ra {n} vụ việc gây mất trật tự công cộng, đã giải quyết dứt điểm."}
        Path(self.work, "t.json").write_text(json.dumps({"ky_bao_cao": "tháng 10/2026", "thang": 10, "chi_tieu": [
            {"ten_goc": "Số vụ việc mất trật tự công cộng", "ma": None}]}, ensure_ascii=False), encoding="utf-8")
        Path(self.work, "d.json").write_text(json.dumps([self.outline("Số vụ việc mất trật tự công cộng")], ensure_ascii=False), encoding="utf-8")
        Path(self.work, "c.json").write_text(json.dumps({"vu_an_ninh/nay": 0, "vu_an_ninh/truoc": 0}), encoding="utf-8")
        args = ["run", "--cstt", str(Path(self.work, "d.json")), "--targets", str(Path(self.work, "t.json")),
                "--chon", str(Path(self.work, "c.json"))]
        code, text = self.kn1(*args)
        self.assertEqual(code, 3, text)
        self.assertEqual([t["chon"] for t in json.loads(text)["tim_lai"]], ["vu_an_ninh/nay", "vu_an_ninh/truoc"])
        Path(self.work, "tv.json").write_text("[]", encoding="utf-8")
        code, text = self.kn1(*args, "--kiem", str(Path(self.work, "tv.json")))
        self.assertNotEqual(code, 0)  # không cho bỏ qua bước tìm lại
        self.assertIn("vu_an_ninh/nay", text)
        Path(self.work, "tv.json").write_text(json.dumps([{**qp(10, 2), "cho": "vu_an_ninh/nay"}, {**qp(9, 3), "cho": "vu_an_ninh/truoc"}],
                                                         ensure_ascii=False), encoding="utf-8")
        code, text = self.kn1(*args, "--kiem", str(Path(self.work, "tv.json")))
        self.assertEqual(code, 0, text)
        it = json.loads(Path(self.work, "items.json").read_text(encoding="utf-8"))[0]
        self.assertEqual((it["data"]["ky_truoc"], it["data"]["ky_nay"], it["data"]["so_sanh"]), ("3", "2", "-1"))
        self.assertEqual(it["ra_soat"], {"nay": "bo_sung", "truoc": "bo_sung"})

    def test_rule_code_kept_only_for_same_quantity(self):
        import sys
        sys.path.insert(0, str(ROOT / "skill" / "tong-hop-bao-cao" / "scripts"))
        try:
            import kn1
        finally:
            sys.path.pop(0)
        self.assertTrue(kn1.same_quantity(BY_MA["kham_bhyt"], "Lượt khám BHYT"))
        self.assertFalse(kn1.same_quantity(BY_MA["kham_bhyt"], "Tổng lượt khám chữa bệnh tại Trạm Y tế"))
        self.assertTrue(kn1.same_quantity(BY_MA["tthc_dung_han"], "Tỷ lệ hồ sơ giải quyết đúng hạn (%)"))
        self.assertFalse(kn1.same_quantity(BY_MA["tthc_dung_han"], "Hồ sơ TTHC giải quyết đúng hạn"))

    def test_two_level_header_split_across_chunks(self):
        top = ("| BIỂU KTXH (ĐVT: triệu đồng) | | | | | |\n| --- | --- | --- | --- | --- | --- |\n"
               "| STT | Chỉ tiêu | Tháng 9 | | Tháng 10 | |")
        rest = ("| BIỂU KTXH (ĐVT: triệu đồng) | | | | | |\n| --- | --- | --- | --- | --- | --- |\n"
                "| | | Kế hoạch | Thực hiện | Kế hoạch | Thực hiện |\n| 1 | Thu ngân sách xã | 1500 | 1528 | 1500 | 1425 |")
        tail = "| BIỂU KTXH (ĐVT: triệu đồng) | | | | | |\n| --- | --- | --- | --- | --- | --- |\n| 2 | Chi khác | 20 | 15 | 20 | 18 |"
        doan = [{"tep": "Bieu.xlsx", "doan": d} for d in (tail, rest, top)]  # thứ tự tìm kiếm bất kỳ
        got = {(c["meta"]["row_label"], c["meta"]["col_label"]): (c["meta"]["raw"], c["meta"]["unit"])
               for c in readers.read_cstt(doan) if c["kind"] == "cell"}
        self.assertEqual(got[("Thu ngân sách xã", "Tháng 10 · Thực hiện")], ("1425", "triệu đồng"))
        self.assertEqual(got[("Chi khác", "Tháng 10 · Thực hiện")], ("18", "triệu đồng"))
        self.assertEqual(got[("Chi khác", "Tháng 9 · Kế hoạch")], ("20", "triệu đồng"))

    def test_drafts_are_never_sources(self):
        doan = [{"tep": "Du_thao_BC_thang_10_ban_nhap.docx", "doan": "Lượt khám BHYT đạt 999 lượt."}]
        chunks = readers.read_cstt(doan)
        self.assertEqual(filter_candidates(BY_MA["kham_bhyt"], chunks, 10), [])

    def test_stamp_changes_with_numbers_and_goes_into_excel(self):
        import sys
        import openpyxl
        from app.skills.bao_cao import core, excel_appendix
        sys.path.insert(0, str(ROOT / "skill" / "tong-hop-bao-cao" / "scripts"))
        try:
            import kn1
        finally:
            sys.path.pop(0)
        it = lambda v: [{"status": "can_xac_minh", "note": "x", "trich": "đoạn", "data": {"ma": "a", "ten": "A", "don_vi": "hộ",
                         "ky_nay": v, "ky_truoc": "1", "so_sanh": "+1", "nguon": "f"}}]
        self.assertEqual(kn1.stamp(it("2")), kn1.stamp(it("2")))
        self.assertNotEqual(kn1.stamp(it("2")), kn1.stamp(it("3")))
        path = Path(self.work, "p.xlsx")
        excel_appendix.write(core.export_rows(it("2")), "tháng 10", path, kn1.stamp(it("2")))
        cells = [c.value for row in openpyxl.load_workbook(path).active.iter_rows() for c in row if c.value]
        self.assertIn("đoạn", cells)
        self.assertIn(kn1.stamp(it("2")), cells)

    def test_same_source_for_both_periods_is_flagged(self):
        from types import SimpleNamespace as N
        sys_path = str(ROOT / "skill" / "tong-hop-bao-cao" / "scripts")
        import sys
        sys.path.insert(0, sys_path)
        try:
            import kn1
        finally:
            sys.path.remove(sys_path)
        chunks = [{"locator": "A · CSTT 1", "text": "hộ nghèo 21 hộ", "meta": {"cstt": True}}]
        items = [{"status": "ok", "note": None, "data": {"ma": "x"}}]
        picks = [N(ma="x", ky="nay", ma_o="A · CSTT 1"), N(ma="x", ky="truoc", ma_o="A · CSTT 1")]
        self.assertEqual(kn1.cstt_flags(items, picks, chunks)[0]["note"], kn1.SAME_NOTE)


class Guards(unittest.TestCase):
    def test_external_blocked_without_synthetic(self):
        old = {k: os.environ.get(k) for k in ("LLM_BASE_URL", "DATA_MODE")}
        try:
            os.environ["LLM_BASE_URL"] = "https://api.example.com/v1"
            os.environ["DATA_MODE"] = "real"
            with self.assertRaises(RuntimeError):
                config.assert_data_allowed()
            os.environ["DATA_MODE"] = "synthetic"
            config.assert_data_allowed()
            os.environ["LLM_BASE_URL"] = "http://localhost:11434/v1"
            os.environ["DATA_MODE"] = "real"
            config.assert_data_allowed()
        finally:
            for k, v in old.items():
                os.environ[k] = v or ""

    def test_access(self):
        run = {"user_id": 1}
        self.assertTrue(auth.can_access({"id": 1, "role": "chuyen_mon"}, run))
        self.assertFalse(auth.can_access({"id": 2, "role": "chuyen_mon"}, run))
        self.assertTrue(auth.can_access({"id": 2, "role": "van_phong"}, run))
        self.assertFalse(auth.can_access({"id": 2, "role": "chuyen_mon"}, None))

    def test_password(self):
        h = auth.hash_password("abc")
        self.assertTrue(auth.verify_password("abc", h))
        self.assertFalse(auth.verify_password("abd", h))


class Pctn(unittest.TestCase):
    """Báo cáo phòng, chống tham nhũng, tiêu cực năm (Biểu 01/PCTN, TT 06/2025/TT-TTCP)."""

    def test_catalog_matches_bieu_01(self):
        from app.skills.bao_cao.rules import PCTN
        ms = [r["ms"] for r in PCTN if r["ms"]]
        self.assertEqual(len(PCTN), 123)  # 108 MS chính + 13 mục con + 2 dòng 'Trong đó' không MS
        self.assertEqual(ms[:3] + ms[-1:], ["1", "2", "3", "108"])
        self.assertEqual(BY_MA["pctn_43"]["con"], ["pctn_43_1", "pctn_43_2"])
        self.assertEqual(BY_MA["pctn_39"]["don_vi"], "%")
        self.assertEqual(len({r["nhom_cha"] for r in PCTN}), 9)  # 9 nhóm in hoa của biểu
        # Tên ngắn đứng một mình vô nghĩa: bảng/thuyết minh dùng tên kèm nhóm hoặc dòng cha; biểu giữ nguyên văn.
        self.assertEqual(BY_MA["pctn_10"]["ten_day_du"], "Kiến nghị xử lý hành chính: Tập thể")
        self.assertTrue(BY_MA["pctn_82_1"]["ten_day_du"].endswith(": Khiển trách"))
        self.assertIn("thu hồi, bồi thường: Đất đai", BY_MA["pctn_92"]["ten_day_du"])
        self.assertEqual(BY_MA["pctn_1"]["ten_day_du"], BY_MA["pctn_1"]["ten"])
        from app.skills.bao_cao.core import bieu_pctn
        self.assertEqual(bieu_pctn([{"ma": "pctn_10", "ten": BY_MA["pctn_10"]["ten_day_du"]}])[-1][2]["ten"], "Tập thể")

    def test_noi_nhan_from_cong_van(self):
        from app.skills.bao_cao.bao_cao_docx import noi_nhan
        self.assertEqual(noi_nhan(["Thanh tra thành phố"])[0], "Thanh tra thành phố (b/c);")
        self.assertEqual(noi_nhan()[0], "[Cơ quan yêu cầu báo cáo] (b/c);")
        self.assertEqual(noi_nhan(["Thanh tra thành phố"])[-1], "Lưu: VT.")

    def test_year_period_and_ms_matching(self):
        from app.skills.bao_cao.candidates import _period_ok, filter_candidates, prev_period
        cell = lambda col, ms, label="Đất đai": {"kind": "cell", "locator": f"x{ms}{col}", "text": "", "meta": {
            "file": "Thanh_tra_PCTN_Nam_2026.xlsx", "row_label": label, "col_label": col, "raw": 5, "unit": "", "ms": ms}}
        self.assertEqual(prev_period(2026), 2025)
        self.assertTrue(_period_ok(cell("Năm 2026", "90"), 2026))
        self.assertFalse(_period_ok(cell("Năm 2025", "90"), 2026))
        # 'Đất đai' có ở MS 90, 92, 94: chỉ lấy đúng MS.
        found = filter_candidates(BY_MA["pctn_92"], [cell("Năm 2026", m) for m in ("90", "92", "94")], 2026)
        self.assertEqual([c["meta"]["ms"] for c in found], ["92"])
        # Dòng "Trong đó" (không có MS) không được lấy ô của MS 52.
        td = BY_MA["pctn_52_td"]
        self.assertEqual(filter_candidates(td, [cell("Năm 2026", "52", td["ten"])], 2026), [])

    def test_readers_keep_ms_column(self):
        cells = readers.read_cstt([{"tep": "Noi_vu_PCTN_Nam_2026.xlsx", "doan":
                                   "| MS | Nội dung | ĐVT | Năm 2025 | Năm 2026 |\n|---|---|---|---|---|\n"
                                   "| 43.1 | Số người bị kỷ luật do kê khai tài sản, thu nhập không trung thực | Người | 0 | 1 |"}])
        self.assertEqual({c["meta"]["ms"] for c in cells if c["kind"] == "cell"}, {"43.1"})

    def test_children_must_add_up(self):
        mk = lambda ma, v: {"status": "ok", "note": None, "data": {"ma": ma, "gia_tri": v}}
        items = core.check_sums([mk("pctn_43", 3), mk("pctn_43_1", 1), mk("pctn_43_2", 1)])
        self.assertEqual({i["status"] for i in items}, {"can_xac_minh"})
        self.assertIn("43.1 + 43.2", items[0]["note"])
        ok = core.check_sums([mk("pctn_43", 2), mk("pctn_43_1", 1), mk("pctn_43_2", 1)])
        self.assertEqual({i["status"] for i in ok}, {"ok"})

    def test_excel_keeps_bieu_01_layout(self):
        import tempfile
        from app.skills.bao_cao import excel_appendix
        mk = lambda ma, v, st: {"status": st, "note": None, "trich": "", "data": {
            "ma": ma, "ten": BY_MA[ma]["ten"], "don_vi": BY_MA[ma]["don_vi"], "gia_tri": v, "ky_nay": "Chưa có" if v is None else str(v),
            "ky_truoc": "—", "so_sanh": "—", "nguon": "x"}}
        rows = core.export_rows([mk("pctn_1", 2, "can_xac_minh"), mk("pctn_2", None, "chua_co"), mk("pctn_10", 0, "can_xac_minh")])
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp, "b.xlsx")
            excel_appendix.write_pctn(rows, "năm 2026", path)
            wb = openpyxl.load_workbook(path)
            self.assertEqual(wb.sheetnames, ["01.PCTN", "Kiem tra nguon", "02.PCTN", "03.PCTN"])
            body = [[c.value for c in r] for r in wb["01.PCTN"].iter_rows(min_row=4)]
        self.assertEqual(body[0], ["MS", "NỘI DUNG", "ĐVT", "SỐ LIỆU"])
        self.assertEqual(body[1][1], "CHÍNH SÁCH, PHÁP LUẬT")  # dòng tên nhóm: không MS, không số
        self.assertEqual(body[2], ["1", BY_MA["pctn_1"]["ten"], "Văn bản", 2])
        self.assertEqual(body[3][3], None)  # Chưa có -> ô trống, không tự điền 0
        self.assertIn("Kiến nghị xử lý hành chính", [r[1] for r in body])

    def test_end_to_end_on_fake_samples(self):
        import subprocess
        import sys
        r = subprocess.run([sys.executable, str(ROOT / "tools" / "eval_pctn.py")], capture_output=True, text=True, encoding="utf-8")
        self.assertIn("sai 0 ô · Chưa có 61 (đúng ra 61)", r.stdout, r.stdout + r.stderr)


if __name__ == "__main__":
    unittest.main()
