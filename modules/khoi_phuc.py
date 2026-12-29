"""Tách Thời gian / Tên / Mã từ file Lịch sử thao tác để khôi phục dữ liệu đã xóa."""
import re
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

LOAI = {  # loại: (từ khóa cột Tính năng, cột Tên, cột Mã, tên file)
    "hh": ("hàng hóa", "Tên hàng", "Mã hàng", "Khoi_phuc_hang_hoa"),
    "kh": ("khách hàng", "Tên khách hàng", "Mã khách hàng", "Khoi_phuc_khach_hang"),
    "ncc": ("nhà cung cấp", "Tên nhà cung cấp", "Mã nhà cung cấp", "Khoi_phuc_nha_cung_cap"),
}
TEN = re.compile(r",\s*tên\s*:\s*", re.I)
MA = re.compile(r"mã\s*:\s*", re.I)
KE = re.compile(r"^(.*?)(?:\s*-\s*|\s+)mã\s*:\s*(.*)$", re.I | re.S)   # "...tên- Mã: xxx"


def tach(chi_tiet):
    """Trả về danh sách (tên, mã) trong một ô Chi tiết; một ô có thể chứa nhiều mục."""
    text = str(chi_tiet or "").replace("\xa0", " ")
    parts = TEN.split(text)
    first = MA.search(parts[0])
    if len(parts) < 2 or not first:
        return []
    code, out = parts[0][first.end():], []
    for i, part in enumerate(parts[1:], 1):
        nxt = ""
        m = KE.match(part)
        if m:
            part, nxt = m.group(1), m.group(2)
        elif i < len(parts) - 1 and " - " in part:       # "tên đơn vị 1 - MÃ2, tên: ..."
            part, nxt = part.rsplit(" - ", 1)
        ma = re.sub(r"^\s*-\s+", "", code).split(",")[0].strip()
        out.append((part.strip(), ma))
        code = nxt
    return out


def run(loai, source, out_dir, log=print):
    keyword, col_ten, col_ma, fname = LOAI[loai]
    wb = openpyxl.load_workbook(source, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    for h, row in enumerate(rows[:20]):
        heads = [str(v or "").strip().lower() for v in row]
        if "thời gian" in heads and "chi tiết" in heads:
            break
    else:
        raise ValueError("Không tìm thấy cột 'Thời gian' và 'Chi tiết'. Hãy chọn file Lịch sử thao tác.")
    ti, ci = heads.index("thời gian"), heads.index("chi tiết")
    fi = heads.index("tính năng") if "tính năng" in heads else None

    data, skipped, matched = [], 0, 0
    for row in rows[h + 1:]:
        if not any(row):
            continue
        if fi is not None and keyword not in str(row[fi] or "").lower():
            continue
        matched += 1
        items = tach(row[ci])
        if not items:
            skipped += 1
        data.extend((row[ti], ten, ma) for ten, ma in items)
    if not matched:
        raise ValueError(f"File này không có dòng nào thuộc tính năng '{keyword}'. Bạn kiểm tra lại đã chọn đúng file.")
    if not data:
        raise ValueError("Không có dòng nào chứa đủ 'Mã:' và 'tên:' trong cột Chi tiết.")

    out = openpyxl.Workbook()
    s = out.active
    s.title = "Khôi phục"
    s.append(["Thời gian", col_ten, col_ma])
    for r, (tg, ten, ma) in enumerate(data, 2):
        for c, v in enumerate((tg, ten, ma), 1):
            cell = s.cell(r, c, v)
            if isinstance(v, str):
                cell.data_type = "s"          # giữ nguyên chữ, không hiểu thành công thức
            elif isinstance(v, datetime):
                cell.number_format = "dd/mm/yyyy hh:mm:ss"
    for c in s[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="2563EB")
        c.alignment = Alignment(horizontal="center")
    for col, width in zip("ABC", (22, 65, 24)):
        s.column_dimensions[col].width = width
    s.freeze_panes = "A2"
    s.auto_filter.ref = s.dimensions
    path = Path(out_dir) / f"{fname}_{datetime.now():%d-%m-%Y_%H%M%S}.xlsx"
    out.save(path)
    log(f"Đọc {matched:,} dòng lịch sử, tách được {len(data):,} mục.")
    if skipped:
        log(f"Lưu ý: bỏ qua {skipped:,} dòng không có 'Mã:' và 'tên:' (ví dụ: xóa ảnh).")
    return path, len(data), skipped
