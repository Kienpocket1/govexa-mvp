"""Phụ lục Excel: bảng tổng hợp kèm nguồn và trạng thái."""
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

STATUS = {"ok": "Đã đối chiếu", "chua_co": "Chưa có", "can_xac_minh": "Cần xác minh", "da_sua": "Cán bộ đã sửa"}
WARN = PatternFill("solid", fgColor="FDEBDC")


def write(rows, ky, path, dau=None) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Phu luc"
    ws["A1"] = f"PHỤ LỤC TỔNG HỢP CHỈ TIÊU {ky} - DỰ THẢO"
    ws["A1"].font = Font(bold=True)
    head = ["STT", "Chỉ tiêu", "Đơn vị", "Kỳ trước", "Kỳ này", "So sánh", "Nguồn", "Trạng thái", "Ghi chú", "Đoạn nguồn"]
    ws.append([])
    ws.append(head)
    for c in ws[3]:
        c.font = Font(bold=True)
    for n, r in enumerate(rows, 1):  # STT khớp bảng trong khung chat
        ws.append([n, r["ten"], r["don_vi"], r["ky_truoc"], r["ky_nay"], r["so_sanh"], r["nguon"], STATUS.get(r["status"], r["status"]),
                   r["note"] or "", r.get("trich") or ""])
        if r["status"] in ("chua_co", "can_xac_minh"):
            for c in ws[ws.max_row]:
                c.fill = WARN
    for col, width in zip("ABCDEFGHIJ", (5, 38,12, 11, 11, 14, 44, 16, 50, 70)):
        ws.column_dimensions[col].width = width
    if dau:
        ws.append([])
        ws.append([dau])
    wb.save(path)


BORDER = Border(*(Side(style="thin"),) * 4)


def _grid(ws, row, cols, bold=False, wrap_col=None):
    for c in range(1, cols + 1):
        cell = ws.cell(row, c)
        cell.border, cell.font = BORDER, Font(name="Times New Roman", size=12, bold=bold)
        cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="left" if c == wrap_col else "center")


def _print(ws, landscape=False, head_row=None) -> None:
    """In vừa khổ A4 theo chiều ngang (nhiều trang theo chiều dọc), lặp hàng tiêu đề bảng ở mỗi trang."""
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.page_margins.left = ws.page_margins.right = 0.5
    if head_row:
        ws.print_title_rows = f"{head_row}:{head_row}"


def write_pctn(rows, ky, path, dau=None) -> None:
    """Biểu 01/PCTN đúng mẫu cấp trên (MS | NỘI DUNG | ĐVT | SỐ LIỆU, không sửa nội dung tiêu chí), kèm sheet kiểm tra nguồn,
    và khung Biểu 02, 03 để cán bộ điền (danh sách vụ việc, văn bản: không phải số liệu, KN1 không tự điền)."""
    from .core import bieu_pctn
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "01.PCTN"
    for text, bold, italic in (("Biểu số: 01/PCTN", True, False),
                               (f"TỔNG HỢP KẾT QUẢ VỀ CÔNG TÁC PHÒNG, CHỐNG THAM NHŨNG, TIÊU CỰC {ky.upper()}", True, False),
                               ("(Kèm theo Báo cáo số:        ngày     tháng     năm      của UBND xã) - DỰ THẢO", False, True)):
        ws.append([text])
        ws.merge_cells(start_row=ws.max_row, start_column=1, end_row=ws.max_row, end_column=4)
        c = ws.cell(ws.max_row, 1)
        c.font, c.alignment = Font(name="Times New Roman", size=12, bold=bold, italic=italic), Alignment(horizontal="center")
    ws.append(["MS", "NỘI DUNG", "ĐVT", "SỐ LIỆU"])
    _grid(ws, ws.max_row, 4, bold=True)
    for kind, *rest in bieu_pctn(rows):
        if kind == "ct":
            ms, r = rest
            ws.append([ms, r["ten"], r["don_vi"], r.get("gia_tri")])  # 'Chưa có' -> ô trống, không tự điền 0
            _grid(ws, ws.max_row, 4, wrap_col=2)
            if r["status"] in ("chua_co", "can_xac_minh"):
                ws.cell(ws.max_row, 4).fill = WARN
        else:
            ws.append(["", rest[0], "", ""])
            _grid(ws, ws.max_row, 4, bold=True, wrap_col=2)
    for col, w in zip("ABCD", (7, 70, 12, 12)):
        ws.column_dimensions[col].width = w
    unsure = sum(r["status"] in ("chua_co", "can_xac_minh") for r in rows)
    for text in ([f"Ghi chú: ô SỐ LIỆU tô màu cam là {unsure} chỉ tiêu Cần xác minh hoặc Chưa có (ô trống = chưa có số liệu "
                  "nguồn, cán bộ bổ sung hoặc ghi 0); nguồn từng dòng xem sheet \"Kiem tra nguon\"."] if unsure else []) + \
            ([dau] if dau else []):
        ws.append([text])
        ws.merge_cells(start_row=ws.max_row, start_column=1, end_row=ws.max_row, end_column=4)
        c = ws.cell(ws.max_row, 1)
        c.font, c.alignment = Font(name="Times New Roman", size=11, italic=True), Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[ws.max_row].height = 30
    _print(ws, head_row=4)

    kt = wb.create_sheet("Kiem tra nguon")
    kt.append(["MS", "Chỉ tiêu", "ĐVT", "Năm trước", "Năm nay", "So sánh", "Nguồn", "Trạng thái", "Ghi chú", "Đoạn nguồn"])
    for c in kt[1]:
        c.font = Font(bold=True)
    for kind, *rest in bieu_pctn(rows):
        if kind == "ct":
            ms, r = rest
            from .rules import BY_MA
            kt.append([ms, BY_MA.get(r["ma"], {}).get("ten_day_du", r["ten"]), r["don_vi"], r["ky_truoc"], r["ky_nay"], r["so_sanh"], r["nguon"],
                       STATUS.get(r["status"], r["status"]), r["note"] or "", r.get("trich") or ""])
            if r["status"] in ("chua_co", "can_xac_minh"):
                for c in kt[kt.max_row]:
                    c.fill = WARN
    # Tổng bề rộng ~190 ký tự: in khổ ngang A4 vẫn đọc được (trước đây ~290, chữ bị thu quá nhỏ).
    for col, w in zip("ABCDEFGHIJ", (5, 34, 9, 8, 8, 8, 22, 11, 30, 55)):
        kt.column_dimensions[col].width = w
    for row in kt.iter_rows():
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
            c.font = Font(name="Times New Roman", size=10, bold=c.row == 1)
    head_row = 1
    if dau:  # dòng đầu sheet (để cuối bảng hay tràn sang một trang trắng) và ở chân mọi trang in
        kt.insert_rows(1)
        kt.cell(1, 1, dau).font = Font(name="Times New Roman", size=10, italic=True)
        kt.cell(1, 1).alignment = Alignment(wrap_text=False)
        kt.oddFooter.left.text = dau
        kt.oddFooter.left.size = 8
        head_row = 2
    _print(kt, landscape=True, head_row=head_row)

    for name, title, head in (
            ("02.PCTN", "DANH SÁCH CÁC VỤ THAM NHŨNG, TIÊU CỰC ĐƯỢC PHÁT HIỆN TRONG KỲ",
             ["TT", "Tên vụ", "Tên cơ quan, tổ chức, đơn vị xảy ra sự việc", "Cơ quan thụ lý, giải quyết vụ việc",
              "Tóm tắt nội dung vụ việc", "Ghi chú"]),
            ("03.PCTN", "KẾT QUẢ PHÁT HIỆN, KHẮC PHỤC CÁC VĂN BẢN CÒN SƠ HỞ, DỄ BỊ LỢI DỤNG GÂY RA THAM NHŨNG, TIÊU CỰC",
             ["TT", "Tên, số, ngày, tháng, năm", "Cơ quan ban hành văn bản", "Nội dung sơ hở, dễ bị lợi dụng để tham nhũng, tiêu cực",
              "Đã được khắc phục theo thẩm quyền", "Chưa khắc phục xong", "Nguyên nhân của việc chưa khắc phục xong", "Ghi chú"])):
        s = wb.create_sheet(name)
        for text, bold, italic in ((f"Biểu số: {name[:2]}/PCTN", True, False), (title, True, False),
                                   ("(Cán bộ điền: danh sách vụ việc / văn bản lấy từ hồ sơ, KN1 không tự điền. "
                                    "Không có thì ghi 'Không có'.)", False, True)):
            s.append([text])
            s.merge_cells(start_row=s.max_row, start_column=1, end_row=s.max_row, end_column=len(head))
            c = s.cell(s.max_row, 1)
            c.font = Font(name="Times New Roman", size=12, bold=bold, italic=italic)
            c.alignment = Alignment(horizontal="center", wrap_text=True)
        s.append(head)
        _grid(s, s.max_row, len(head), bold=True)
        for tt in ("1", "2", "...", "Tổng số:"):
            s.append([tt] + [""] * (len(head) - 1))
            _grid(s, s.max_row, len(head))
        for i, w in enumerate((10, 30, 28, 28, 40, 16, 16, 30)[:len(head)]):  # cột TT đủ cho "Tổng số:"
            s.column_dimensions[chr(65 + i)].width = w
        _print(s, landscape=True, head_row=4)
    wb.save(path)
