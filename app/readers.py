"""Đọc Word/Excel/PDF thành chunk có địa chỉ nguồn (locator).

Chunk: {"locator", "kind": cell|para|page, "text", "meta"}.
Chunk "cell" có meta: row_label, col_label, unit, raw (giá trị gốc).
"""
import re
from pathlib import Path

import pymupdf as fitz
import openpyxl
from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph
from openpyxl.utils import get_column_letter

SECTION_RE = re.compile(r"^\s*(?:Mục\s+)?([IVXLC]+(?:\.\d+)*)[.\s:-]", re.I)
UNIT_HEADER_RE = re.compile(r"đơn\s*vị|^đvt$", re.I)
NUM_TEXT_RE = re.compile(r"\d")
MIN_PAGE_CHARS = 30


def _uniq(chunks):
    """Bảo đảm locator không trùng trong một lần chạy."""
    seen = {}
    for c in chunks:
        n = seen.get(c["locator"], 0) + 1
        seen[c["locator"]] = n
        if n > 1:
            c["locator"] = f'{c["locator"]} ({n})'
    return chunks


def read_xlsx(path, name):
    wb = openpyxl.load_workbook(path, data_only=True)
    out = []
    for ws in wb.worksheets:
        # Ô gộp: chép giá trị ô đầu cho các ô còn lại để lấy nhãn.
        merged = {}
        for rng in ws.merged_cells.ranges:
            top = ws.cell(rng.min_row, rng.min_col).value
            for row in ws.iter_rows(min_row=rng.min_row, max_row=rng.max_row, min_col=rng.min_col, max_col=rng.max_col):
                for c in row:
                    merged[c.coordinate] = top
        value = lambda r, c: merged.get(f"{get_column_letter(c)}{r}", ws.cell(r, c).value)
        is_label = lambda v: isinstance(v, str) and v.strip() != ""

        # ponytail: chỉ hỗ trợ 1 hàng tiêu đề; biểu mẫu tiêu đề 2 tầng thì ghép nhiều hàng.
        header_row = next((r for r in range(1, ws.max_row + 1)
                           if len({v for c in range(1, ws.max_column + 1) if is_label(v := value(r, c))}) >= 2), None)
        if header_row is None:
            continue
        col_label = lambda c: value(header_row, c).strip() if is_label(value(header_row, c)) else ""

        for r in range(header_row + 1, ws.max_row + 1):
            cols = range(1, ws.max_column + 1)
            unit = next((value(r, c).strip() for c in cols if is_label(value(r, c)) and UNIT_HEADER_RE.search(col_label(c))), "")
            row_label, ms = "", ""
            for c in cols:
                v = value(r, c)
                if is_label(v):
                    if not row_label and MS_RE.fullmatch(v.strip()):
                        ms = v.strip()  # cột MS/STT ghi dạng chữ ('43.1')
                    elif not row_label and not UNIT_HEADER_RE.search(col_label(c)):
                        row_label = v.strip()
                    continue
                if not row_label and isinstance(v, (int, float)) and not isinstance(v, bool):
                    ms = ms or _ms_text(v)  # số đứng trước nhãn hàng: cột MS/STT
                    continue
                if v is None or isinstance(v, bool) or not isinstance(v, (int, float)) or not row_label:
                    continue
                col = col_label(c)
                coord = f"{get_column_letter(c)}{r}"
                out.append({
                    "locator": f"{name} · {ws.title}!{coord}", "kind": "cell",
                    "text": f"{row_label} | {col} | {v}" + (f" {unit}" if unit else ""),
                    "meta": {"file": name, "row_label": row_label, "col_label": col, "unit": unit, "raw": v, "ms": ms},
                })
    return out


MS_RE = re.compile(r"\d{1,3}(?:\.\d{1,2})?")  # mã số chỉ tiêu trong biểu ('43', '43.1')


def _ms_text(v):
    return str(int(v)) if float(v).is_integer() else str(v)


def _ms_before(row, at):
    """Mã số ở ô ngay trước nhãn hàng (cột MS/STT của biểu)."""
    x = row[at - 1].strip() if at else ""
    return x if MS_RE.fullmatch(x) else ""


def _table_chunks(table, name, table_no):
    return _row_cells([[c.text.strip() for c in r.cells] for r in table.rows], f"{name} · Bảng {table_no}", name)


def _row_cells(rows, where, name):
    """Bảng dạng danh sách hàng -> chunk cell. Hàng tiêu đề = hàng đầu có >= 2 ô khác nhau (bỏ hàng tên biểu gộp ô)."""
    start = next((k for k, r in enumerate(rows) if len({x for x in r if x}) >= 2), None)
    if start is None or len(rows) - start < 2:
        return []
    header, out = rows[start], []
    for i, row in enumerate(rows[start + 1:], start=start + 2):
        at = next((j for j, x in enumerate(row) if x and not re.fullmatch(r"[\d.,%—-]+", x)), None)
        label = row[at] if at is not None else ""
        unit = next((x for h, x in zip(header, row) if UNIT_HEADER_RE.search(h)), "")
        for j, cell in enumerate(row):
            col = header[j] if j < len(header) else ""
            # Như Excel: chỉ lấy ô nằm sau nhãn hàng (bỏ cột STT).
            if not label or j <= at or not NUM_TEXT_RE.search(cell) or UNIT_HEADER_RE.search(col):
                continue
            out.append({
                "locator": f"{where}, Dòng {i}, Cột {j + 1}", "kind": "cell",
                "text": f"{label} | {col} | {cell}" + (f" {unit}" if unit else ""),
                "meta": {"file": name, "row_label": label, "col_label": col, "unit": unit, "raw": cell,
                         "row": i, "header_row": start + 1, "ms": _ms_before(row, at)},
            })
    return out


def read_docx(path, name):
    doc = Document(path)
    out, section, para_no, table_no = [], None, 0, 0
    for el in doc.element.body.iterchildren():
        if el.tag.endswith("}p"):
            text = Paragraph(el, doc).text.strip()
            if not text:
                continue
            para_no += 1
            m = SECTION_RE.match(text)
            if m:
                section = m.group(1)
            where = f"mục {section}" if section else f"đoạn {para_no}"
            out.append({"locator": f"{name} · {where}", "kind": "para", "text": text,
                        "meta": {"file": name, "para": para_no, "section": section}})
        elif el.tag.endswith("}tbl"):
            table_no += 1
            out.extend(_table_chunks(Table(el, doc), name, table_no))
    return out


def read_pdf(path, name, ocr):
    out = []
    with fitz.open(path) as doc:
        for i, page in enumerate(doc, start=1):
            text = page.get_text().strip()
            scanned = len(re.sub(r"\s", "", text)) < MIN_PAGE_CHARS
            if scanned:
                text = ocr(page.get_pixmap(dpi=200).tobytes("png"), name=f"{name}#{i}").strip()
            if text:
                out.append({"locator": f"{name} · tr.{i}", "kind": "page", "text": text,
                            "meta": {"file": name, "page": i, "ocr": scanned}})
    return out


CONTENT_RE = re.compile(r"<content>(.*?)</content>", re.S)
TAG_RE = re.compile(r"^</?[a-z]+[\s>]")
TITLE_UNIT_RE = re.compile(r"(?:đvt|đơn\s*vị(?:\s*tính)?)\s*[:：]\s*([^()\[\]|,;]+)", re.I)
PURE_NUM_RE = re.compile(r"[\d.,%\s—-]*\d[\d.,%\s—-]*")
YEAR_RE = re.compile(r"(?:19|20)\d\d")


def _cstt_blocks(text):
    """Văn bản CSTT -> [("table", [(ô, dòng gốc)]) | ("para", dòng)]. Bỏ vỏ XML khi trợ lý dán nguyên kết quả read_document."""
    # Mô tả ảnh do AI viết (image_caption, ![...](resource://...)) không phải nguồn số liệu: bỏ.
    text = re.sub(r'<chunk[^>]*type="image_caption".*?</chunk>', "", text, flags=re.S)
    text = re.sub(r"!\[[^\]]*\]\([^)]*\)", "", text)
    parts = CONTENT_RE.findall(text)
    text = "\n\n".join(parts) if parts else text
    out, rows, joinable = [], [], False
    for line in text.splitlines() + [""]:
        s = line.strip()
        if s.startswith("|"):
            cells = [re.sub(r"\\(.)", r"\1", x).strip() for x in s.strip("|").split("|")]
            if not all(re.fullmatch(r":?-{3,}:?", x) for x in cells if x):
                rows.append((cells, s))
            joinable = False
            continue
        if rows:
            out.append(("table", rows))
            rows = []
        if s and not TAG_RE.match(s):
            s = re.sub(r"\\(.)", r"\1", s)
            if joinable and not s.startswith("#"):
                # Dòng bị ngắt giữa câu (bản scan/OCR, PDF): nối vào dòng trước để số đi cùng tên chỉ tiêu.
                out[-1] = ("para", f"{out[-1][1]} {s}")
            else:
                out.append(("para", s))
            joinable = not re.search(r"[.;:!?]$", out[-1][1]) and not out[-1][1].startswith("#")
        else:
            joinable = False
    return out


def _is_data(cells):
    return any(PURE_NUM_RE.fullmatch(x) and not YEAR_RE.fullmatch(x.strip()) for x in cells if x)


def _split(rows):
    """Bảng -> (tên biểu, hàng tiêu đề, hàng dữ liệu). Tên biểu: hàng chỉ có <= 1 ô khác nhau (CSTT hay dùng nó làm
    hàng tiêu đề markdown ở các đoạn sau). Tiêu đề 2 tầng: hàng 1 có ô trống (ô gộp) và hàng 2 không phải dữ liệu."""
    k = 0
    while k < len(rows) and len({x for x in rows[k][0] if x}) <= 1:
        k += 1
    titles, head = rows[:k], []
    if k < len(rows) and not _is_data(rows[k][0]):
        head.append(rows[k])
        k += 1
        if k < len(rows) and "" in head[0][0][1:] and not _is_data(rows[k][0]):
            head.append(rows[k])
            k += 1
    return " ".join(x for r, _ in titles for x in r if x), head, rows[k:]


def _labels(a, b=None):
    """Ghép tiêu đề 2 tầng: chép ô gộp ngang sang phải ('Tháng 10', '' -> 'Tháng 10'), nối với hàng dưới."""
    if b is None:
        return list(a)
    filled, last = [], ""
    for x in a:
        last = x or last
        filled.append(last)
    b = list(b) + [""] * (len(a) - len(b))
    return [" · ".join(dict.fromkeys(v for v in (f, y) if v)) for f, y in zip(filled, b)]


def read_cstt(doan):
    """Đoạn văn bản do trợ lý dán từ Cơ sở tri thức (markdown): [{"tep", "doan"}] -> chunk.

    CSTT cắt bảng thành đoạn ~512 ký tự; chỉ đoạn đầu giữ hàng tiêu đề cột, đoạn sau lấy hàng tên biểu làm tiêu đề.
    Vì vậy tiêu đề cột được tìm lại trong cùng tệp (cùng tên biểu, cùng số cột). Không tìm được và hàng có >= 2 số
    thì ô bị đánh dấu khong_ro_cot: không bao giờ tự chọn. meta.cstt=True: số chưa đối chiếu với tệp gốc.
    """
    tables, paras, seen = [], [], set()
    for k, d in enumerate(doan, 1):
        name, text = d["tep"].strip(), d["doan"].strip()
        if (name, text) in seen:
            continue
        seen.add((name, text))
        row_no = 0
        for kind, body in _cstt_blocks(text):
            if kind == "para":
                paras.append({"locator": f"{name} · CSTT {k}", "kind": "para", "text": body, "meta": {"file": name}})
                continue
            title, head, data = _split(body)
            first = row_no + len(body) - len(data) + 1
            row_no += len(body)
            unit = m.group(1).strip() if (m := TITLE_UNIT_RE.search(title)) else ""
            tables.append({"name": name, "where": f"{name} · CSTT {k}", "title": title, "head": head, "data": data,
                           "n": len(body[0][0]), "first": first, "unit": unit})

    # Tiêu đề đã biết theo tệp: hàng tiêu đề con (ô đầu trống) ghép với hàng tiêu đề có ô gộp của cùng tệp, cùng số cột.
    for t in tables:
        h = t["head"]
        if len(h) == 2:
            t["labels"], t["raw"] = _labels(h[0][0], h[1][0]), f"{h[0][1]} {h[1][1]}"
        elif len(h) == 1 and not h[0][0][0]:
            top = next((u["head"][0] for u in tables if u["name"] == t["name"] and u["n"] == t["n"] and u["head"]
                        and u["head"][0][0][0] and "" in u["head"][0][0][1:]), None)
            t["labels"], t["raw"] = (_labels(top[0], h[0][0]), f"{top[1]} {h[0][1]}") if top else (h[0][0], h[0][1])
        elif h:
            t["labels"], t["raw"] = h[0][0], h[0][1]
    # Hàng tiêu đề tầng trên (có ô gộp) đứng riêng một đoạn, còn tầng dưới ở đoạn sau: chỉ dùng bản đã ghép.
    subs = {(t["name"], t["n"]) for t in tables if len(t["head"]) == 1 and not t["head"][0][0][0]}
    for t in tables:
        h = t["head"]
        if len(h) == 1 and h[0][0][0] and "" in h[0][0][1:] and (t["name"], t["n"]) in subs:
            t["labels"] = None
    known = [t for t in tables if t.get("labels")]
    for t in tables:
        if t.get("labels"):
            continue
        same = [u for u in known if u["name"] == t["name"] and u["n"] == t["n"]]
        by_title = [u for u in same if t["title"] and u["title"] == t["title"]]
        pool = by_title or same
        if pool and len({tuple(u["labels"]) for u in pool}) == 1:
            t["labels"], t["raw"], t["inherited"] = pool[0]["labels"], pool[0]["raw"], True

    for t in tables:  # ĐVT ghi ở tên biểu chỉ có trong đoạn đầu: dùng cho cả bảng nếu tệp chỉ có một ĐVT cho cỡ bảng này
        units = {u["unit"] for u in tables if u["name"] == t["name"] and u["n"] == t["n"] and u["unit"]}
        if not t["unit"] and len(units) == 1:
            t["unit"] = units.pop()

    out, dup = [], set()
    for t in tables:
        labels = t.get("labels")
        unit_default = t["unit"]
        for i, (row, raw) in enumerate(t["data"], start=t["first"]):
            at = next((j for j, x in enumerate(row) if x and not re.fullmatch(r"[\d.,%—-]+", x)), None)
            if at is None:
                continue
            label = row[at]
            hdr = labels or [""] * len(row)
            unit = next((x for h, x in zip(hdr, row) if UNIT_HEADER_RE.search(h)), "") or unit_default
            nums = [j for j, x in enumerate(row) if j > at and NUM_TEXT_RE.search(x) and not UNIT_HEADER_RE.search(hdr[j] if j < len(hdr) else "")]
            for j in nums:
                col = hdr[j] if j < len(hdr) else ""
                blind = not labels and len(nums) >= 2
                if blind:
                    col = f"cột {j + 1} (KHÔNG RÕ TIÊU ĐỀ)"
                key = (t["name"], label, col, row[j])
                if key in dup:
                    continue
                dup.add(key)
                head_raw = t.get("raw") or ""
                note = " (tiêu đề cột lấy từ đoạn khác của cùng tệp)" if t.get("inherited") else ""
                out.append({
                    "locator": f'{t["where"]}, Dòng {i}, Cột {j + 1}', "kind": "cell",
                    "text": f"{label} | {col} | {row[j]}" + (f" {unit}" if unit else ""),
                    "meta": {"file": t["name"], "row_label": label, "col_label": col, "unit": unit, "raw": row[j],
                             "khong_ro_cot": blind, "nguyen_van": f"{head_raw}{note} {raw}".strip(), "ms": _ms_before(row, at)},
                })
    for c in out + paras:
        c["meta"]["cstt"] = True
    return _uniq(out + paras)


def read_all(files, ocr):
    """files: danh sách {"name", "path"}. ocr(png_bytes, name=...) -> str."""
    out = []
    for f in files:
        ext = Path(f["name"]).suffix.lower()
        if ext == ".xlsx":
            out += read_xlsx(f["path"], f["name"])
        elif ext == ".docx":
            out += read_docx(f["path"], f["name"])
        elif ext == ".pdf":
            out += read_pdf(f["path"], f["name"], ocr)
    return _uniq(out)
