"""Đóng gói skill zip: chép lõi từ app/ vào từng skill rồi nén.

Chạy: python tools/build_skill.py  ->  dist/tong-hop-bao-cao.zip, dist/chuan-bi-tiep-cong-dan.zip
"""
import shutil
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
# skill dir -> (tệp ở app/, gói con ở app/skills/<pkg>, tệp trong gói con, bộ mẫu)
SKILLS = {
    "tong-hop-bao-cao": (["readers.py", "verifier.py", "word.py"], "bao_cao",
                         ["core.py", "candidates.py", "rules.py", "rules_pctn.py", "math_verifier.py", "excel_appendix.py", "bao_cao_docx.py", "template.docx"],
                         ROOT / "data" / "samples" / "bao_cao_T10"),
    "chuan-bi-tiep-cong-dan": (["readers.py", "verifier.py"], "tiep_cong_dan", ["core.py", "rules.py", "mau_bien_ban.docx"],
                               ROOT / "data" / "samples" / "tiep_cd_01"),
}


def build(name, core, pkg, files, samples):
    skill = ROOT / "skill" / name
    mirror = skill / "scripts" / "app"
    shutil.rmtree(mirror, ignore_errors=True)
    shutil.rmtree(skill / "samples", ignore_errors=True)
    dest = mirror / "skills" / pkg
    dest.mkdir(parents=True)
    for p in (mirror, mirror / "skills", dest):
        (p / "__init__.py").write_text("", encoding="utf-8")
    for f in core:
        shutil.copy(ROOT / "app" / f, mirror / f)
    for f in files:
        shutil.copy(ROOT / "app" / "skills" / pkg / f, dest / f)
    shutil.copytree(samples, skill / "samples")
    shutil.copy(ROOT / "NOTICE", skill / "NOTICE")

    zip_skill(name)


def zip_skill(name):
    skill = ROOT / "skill" / name
    out = ROOT / "dist" / f"{name}.zip"
    out.parent.mkdir(exist_ok=True)
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for p in sorted(skill.rglob("*")):
            if p.is_file() and "__pycache__" not in p.parts and not {".kn1", ".kn3"} & set(p.parts):
                z.write(p, p.relative_to(skill).as_posix())
    print(out, out.stat().st_size, "bytes")


# Skill chỉ có SKILL.md (không script, không lõi app/): nén nguyên thư mục.
PLAIN = ["tro-ly-cuoc-hop"]


def main():
    for name, spec in SKILLS.items():
        build(name, *spec)
    for name in PLAIN:
        zip_skill(name)


if __name__ == "__main__":
    main()
