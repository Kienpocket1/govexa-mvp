"""Chạy: python -m unittest tests.test_kn3 (cần sinh mẫu bằng tools/make_samples_kn3.py)."""
import copy
import json
import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from app import readers
from app.skills.tiep_cong_dan import core

ROOT = Path(__file__).resolve().parent.parent
SAMPLES = ROOT / "data" / "samples" / "tiep_cd_01"
DAP_AN = json.loads((ROOT / "data" / "samples" / "tiep_cd_01_dap_an.json").read_text(encoding="utf-8"))
PICKS = json.loads((ROOT / "tests" / "fixtures" / "kn3_picks.json").read_text(encoding="utf-8"))
KN3 = ROOT / "skill" / "chuan-bi-tiep-cong-dan" / "scripts" / "kn3.py"


def chunks():
    files = [{"name": p.name, "path": str(p)} for p in sorted(SAMPLES.iterdir())]
    cs = readers.read_all(files, lambda png, name: "")
    for i, c in enumerate(cs):
        c["id"] = i
    return cs


class Parse(unittest.TestCase):
    def test_dates(self):
        self.assertEqual([core.fmt(d) for d in core.dates_in("Ngày 25/9/2026 trả lời; đo đạc ngày 10 tháng 9 năm 2026")],
                         ["25/09/2026", "10/09/2026"])
        self.assertEqual(core.dates_in("ngày 31/02/2026"), [])

    def test_so_van_ban(self):
        self.assertEqual(core.so_van_ban("Số: 112/UBND-ĐC, ngày 25/9/2026; thửa đất số 112."), ["112/UBND-ĐC"])

    def test_mask(self):
        self.assertEqual(core.mask("CCCD số 027068001234, điện thoại 0912345678"), "CCCD số 0270xxxxxx34, điện thoại 0912xxxx78")
        self.assertEqual(core.mask("1.528.000.000 đồng, ngày 05/8/2026"), "1.528.000.000 đồng, ngày 05/8/2026")


class Build(unittest.TestCase):
    def setUp(self):
        self.cs = chunks()

    def test_sample_matches_answer(self):
        v = core.view(core.build(self.cs, PICKS))
        self.assertEqual([e["ngay"] for e in v["su_kien"]], DAP_AN["ngay"])
        issues = " | ".join(r["gia_tri"] for r in v["van_de"])
        self.assertIn(f"đã gửi {DAP_AN['so_don']} đơn", issues)
        self.assertIn(f"là {DAP_AN['qua_han_ngay']} ngày", issues)
        self.assertIn(f"Đơn ngày {DAP_AN['chua_tra_loi']} chưa thấy", issues)
        self.assertTrue(all(r["status"] == "can_xac_minh" for r in v["van_de"]))
        self.assertEqual(next(r for r in v["ho_so"] if r["truong"] == "loai_don")["gia_tri"], "khiếu nại")

    def bad(self, mutate):
        p = copy.deepcopy(PICKS)
        mutate(p)
        with self.assertRaises(ValueError) as e:
            core.build(self.cs, p)
        return " ".join(e.exception.args[0])

    def test_rejects_invented_quote(self):
        self.assertIn("không khớp", self.bad(lambda p: p["ho_so"][3].update(quote="Tôi đề nghị bồi thường thiệt hại cho gia đình.")))

    def test_rejects_date_in_mo_ta(self):
        self.assertIn("mo_ta có số", self.bad(lambda p: p["su_kien"][2].update(mo_ta="Gửi đơn ngày 06/8")))

    def test_rejects_wrong_event_type(self):
        # Ngày xây tường gắn loai 'don' làm code đếm thành 3 đơn (lỗi thấy trên MSagent).
        self.assertIn("loai 'don'", self.bad(lambda p: p["su_kien"][1].update(loai="don", mo_ta="Ông Bình phát hiện ông Cường xây tường rào lấn đất")))

    def test_thu_ly_needs_document_number(self):
        # Lỗi thấy trên MSagent (CSTT): trích "Ngày 05/8/2026, UBND xã ... nhận được đơn" làm ngày thụ lý -> tính sai 51 ngày.
        self.assertIn("số và ngày ban hành", self.bad(lambda p: p["su_kien"][3].update(
            ma_doan=27, quote="Ngày 05/8/2026, UBND xã Đại Lai nhận được đơn khiếu nại")))

    def test_rejects_date_not_in_quote(self):
        self.assertIn("không nằm trong câu trích", self.bad(lambda p: p["su_kien"][2].update(ngay="06/08/2026")))

    def test_missing_field_is_chua_co(self):
        p = copy.deepcopy(PICKS)
        p["ho_so"] = p["ho_so"][:2]
        v = core.view(core.build(self.cs, p))
        self.assertEqual(next(r for r in v["ho_so"] if r["truong"] == "loai_don")["status"], "chua_co")
        self.assertTrue(any("Chưa có quy tắc" in r["note"] for r in v["van_de"]))

    def test_cstt_never_doi_chieu(self):
        cs = readers.read_cstt([{"tep": "Don.docx", "doan": "Đại Lai, ngày 05 tháng 8 năm 2026\n\nĐƠN KHIẾU NẠI"}])
        for i, c in enumerate(cs):
            c["id"] = i
        st = core.build(cs, {"ho_so": [{"truong": "loai_don", "ma_doan": 1, "quote": "ĐƠN KHIẾU NẠI"}],
                             "su_kien": [{"loai": "don", "ma_doan": 0, "quote": "ngày 05 tháng 8 năm 2026", "mo_ta": "Gửi đơn"}]})
        self.assertFalse([r for r in st["ho_so"] + st["su_kien"] if r["status"] == "ok"])

    def test_edit_needs_officer_words(self):
        st = core.build(self.cs, PICKS)
        with self.assertRaises(ValueError):
            core.apply_edit(st, "S2", "06/08/2026", "sửa giúp ngày đơn")
        core.apply_edit(st, "S2", "06/08/2026", "Ngày gửi đơn đúng là 06/08/2026")
        self.assertEqual(core.find_row(st, "S2")["status"], "da_sua")


NOTES = (ROOT / "data" / "samples" / "tiep_cd_01_ghi_chep.txt").read_text(encoding="utf-8")
BB = json.loads((ROOT / "tests" / "fixtures" / "kn3_bien_ban.json").read_text(encoding="utf-8"))


class BienBan(unittest.TestCase):
    def setUp(self):
        self.cs = core.read_notes(NOTES)
        for i, c in enumerate(self.cs):
            c["id"] = i

    def bad(self, mutate):
        p = copy.deepcopy(BB)
        mutate(p)
        with self.assertRaises(ValueError) as e:
            core.build_bien_ban(self.cs, p)
        return " ".join(e.exception.args[0])

    def test_sample(self):
        bb = core.build_bien_ban(self.cs, BB)
        self.assertEqual([r["han"] for r in bb["viec"]], DAP_AN["han_viec"])
        self.assertTrue(all(r["status"] == "ghi_chep" for r in bb["muc"] if r["truong"] != "dia_chi"))
        self.assertIn("[Cần bổ sung: Địa chỉ]", next(r["gia_tri"] for r in bb["muc"] if r["truong"] == "dia_chi"))

    def test_address_from_phase1(self):
        state = core.build(chunks(), PICKS)
        bb = core.build_bien_ban(self.cs, BB, state)
        r = next(r for r in bb["muc"] if r["truong"] == "dia_chi")
        self.assertEqual(r["status"], "ok")
        self.assertIn("hồ sơ", r["note"])

    def test_rejects_invented_quote(self):
        self.assertIn("không khớp", self.bad(lambda p: p["muc"][6].update(quote="UBND xã chấp nhận toàn bộ yêu cầu của ông Bình.")))

    def test_rejects_new_number(self):
        self.assertIn("noi_dung có số", self.bad(lambda p: p["muc"][5].update(noi_dung="05 ảnh chụp mốc giới cũ")))

    def test_rejects_conclusion(self):
        self.assertIn("đánh giá", self.bad(lambda p: p["muc"][6].update(noi_dung="Việc đo đạc trước đây đúng quy định.")))

    def test_needs_notes_loaded(self):
        # Không nạp ghi chép mà trích hồ sơ cũ: từ chối, chỉ đúng lệnh ghi_chep.
        with self.assertRaises(ValueError) as e:
            core.build_bien_ban(chunks(), BB)
        self.assertIn("ghi_chep --file", e.exception.args[0][0])

    def test_rejects_names_not_in_quote(self):
        # Ghi chép dòng 6 chỉ có "Ông Bình"; tên đầy đủ, thôn lấy từ hồ sơ không được gắn nguồn dòng này.
        self.assertIn("có tên không có", self.bad(lambda p: p["muc"][4].update(
            noi_dung="Ông Trần Văn Bình, thôn Đông Thịnh không đồng ý Văn bản số 112/UBND-ĐC.")))

    def test_placeholder_rejected_empty_address_filled_from_dossier(self):
        # Lỗi thấy trên MSagent: trợ lý ghi "[từ hồ sơ]" vào Địa chỉ. Ngoặc vuông bị chặn; để trống thì code lấy từ hồ sơ.
        self.assertIn("ngoặc vuông", self.bad(lambda p: p["muc"].append(
            {"truong": "dia_chi", "ma_doan": 4, "quote": "thôn Đông Thịnh", "noi_dung": "[từ hồ sơ]"})))
        p = copy.deepcopy(BB)
        p["muc"].append({"truong": "dia_chi", "ma_doan": 4, "quote": "thôn Đông Thịnh", "noi_dung": ""})
        r = next(x for x in core.build_bien_ban(self.cs, p, core.build(chunks(), PICKS))["muc"] if x["truong"] == "dia_chi")
        self.assertIn("Đông Thịnh", r["gia_tri"])

    def test_abbreviation_is_not_a_name(self):
        self.assertEqual(core.new_names("Văn bản số 112/UBND-ĐC", "văn bản 112"), [])

    def test_rejects_deadline_not_in_quote(self):
        self.assertIn("không nằm trong câu trích", self.bad(lambda p: p["viec_sau_tiep"][0].update(han="10/12/2026")))

    def test_missing_deadline_is_chua_co(self):
        p = copy.deepcopy(BB)
        p["viec_sau_tiep"][0]["quote"] = "Giao công chức Địa chính - Xây dựng tổ chức đo đạc lại"
        r = core.build_bien_ban(self.cs, p)["viec"][0]
        self.assertEqual(r["han"], "Chưa có")
        self.assertIn("hạn", r["note"])


class ExportLabels(unittest.TestCase):
    def test_strip_repeated_label(self):
        # Trợ lý hay viết "Thời gian tiếp công dân: ..." trong khi mẫu Word đã có nhãn "1. Thời gian:".
        sys.path.insert(0, str(KN3.parent))
        import kn3
        self.assertEqual(kn3._bo_nhan("Thời gian tiếp công dân: 8 giờ 30"), "8 giờ 30")
        self.assertEqual(kn3._bo_nhan("Ông Bình trình bày: không đồng ý"), "Ông Bình trình bày: không đồng ý")


class CliGuards(unittest.TestCase):
    def test_notes_via_ingest_and_export_without_bien_ban(self):
        # Lỗi thấy trên MSagent: trợ lý nạp ghi chép bằng ingest rồi xuất biên bản khi chưa chạy bien_ban.
        with tempfile.TemporaryDirectory() as w:
            env = {**os.environ, "KN3_WORK_DIR": w, "PYTHONIOENCODING": "utf8"}
            run = lambda *a: subprocess.run([sys.executable, str(KN3), *a], env=env, capture_output=True, text=True, encoding="utf-8")
            doan = Path(w) / "d.json"
            doan.write_text('[{"tep": "bien_ban_ghi_chep", "doan": "8h30 ngày 20/11/2026"}]', encoding="utf-8")
            self.assertIn("ghi_chep --file", run("ingest", "--cstt", str(doan)).stderr)
            r = run("export", "--approved", "--bien-ban", "--output", w)
            self.assertEqual(r.returncode, 1)
            self.assertIn("Chưa có biên bản", r.stderr)


class Cli(unittest.TestCase):
    def test_bien_ban_flow(self):
        with tempfile.TemporaryDirectory() as w:
            env = {**os.environ, "KN3_WORK_DIR": w, "PYTHONIOENCODING": "utf8"}
            run = lambda *a: subprocess.run([sys.executable, str(KN3), *a], env=env, capture_output=True, text=True, encoding="utf-8")
            notes, picks = Path(w) / "ghi_chep.txt", Path(w) / "bb.json"
            notes.write_text(NOTES, encoding="utf-8")
            picks.write_text(json.dumps(BB, ensure_ascii=False), encoding="utf-8")
            self.assertEqual(run("ghi_chep", "--file", str(notes)).returncode, 0)
            r = run("bien_ban", "--picks", str(picks))
            self.assertEqual(r.returncode, 0, r.stderr)
            self.assertIn("Dấu KN3:", r.stdout)
            self.assertNotIn("027068001234", r.stdout)
            self.assertIn("0270xxxxxx34", run("source", "--dong", "B4").stdout)
            self.assertEqual(run("export", "--bien-ban", "--output", w).returncode, 2)
            self.assertEqual(run("export", "--approved", "--output", w).returncode, 0)  # quên --bien-ban vẫn ra biên bản
            from docx import Document
            text = "\n".join(p.text for p in Document(str(Path(w) / "Bien_ban_tiep_cong_dan.docx")).paragraphs)
            self.assertIn("DIỄN TIẾN BUỔI TIẾP XÚC", text)  # đúng mẫu cán bộ cung cấp
            doc = Document(str(Path(w) / "Bien_ban_tiep_cong_dan.docx"))
            fonts = {r.font.name for p in doc.paragraphs for r in p.runs if r.text.strip()}
            self.assertEqual(fonts, {"Times New Roman"})
            self.assertIn("1. Thời gian: 8 giờ 30 ngày 20/11/2026", text)
            self.assertIn("05/12/2026", text)
            self.assertNotIn("027068001234", text)

    def test_flow_and_export_gate(self):
        with tempfile.TemporaryDirectory() as w:
            env = {**os.environ, "KN3_WORK_DIR": w, "PYTHONIOENCODING": "utf8"}
            run = lambda *a: subprocess.run([sys.executable, str(KN3), *a], env=env, capture_output=True, text=True, encoding="utf-8")
            doan = Path(w) / "doan.json"
            doan.write_text('[{"tep": "a.docx", "doan": "x"}]', encoding="utf-8")
            r = subprocess.run([sys.executable, str(KN3), "ingest", "--cstt", str(doan)], capture_output=True, text=True,
                               encoding="utf-8", env={**env, "WEKNORA_SESSION_INPUT_DIR": str(SAMPLES)})
            self.assertIn("kn3 extract", r.stderr)  # có tệp đính kèm thì không cho đi đường CSTT
            self.assertEqual(run("extract", "--input", str(SAMPLES)).returncode, 0)
            picks = Path(w) / "picks.json"
            picks.write_text(json.dumps(PICKS, ensure_ascii=False), encoding="utf-8")
            r = run("build", "--picks", str(picks))
            self.assertEqual(r.returncode, 0, r.stderr)
            self.assertIn("Dấu KN3:", r.stdout)
            self.assertNotIn("027068001234", r.stdout)
            self.assertEqual(run("export", "--output", w).returncode, 2)
            self.assertEqual(run("export", "--approved", "--output", w).returncode, 0)
            self.assertTrue((Path(w) / "Ho_so_chuan_bi_tiep_cong_dan.docx").exists())


if __name__ == "__main__":
    unittest.main()
