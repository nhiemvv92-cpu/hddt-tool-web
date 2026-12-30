import csv
import os
import queue
import re
import subprocess
import sys
import threading
import traceback
import unicodedata
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import openpyxl
from modules.gui_helpers import PAD_FLAT, file_field
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference
try:
    from modules import ui_common as _ui
except Exception:  # noqa: BLE001 - chạy độc lập vẫn được
    _ui = None
ACCENT = getattr(_ui, "ACCENT", "#12263f")
BG = getattr(_ui, "BG", "#ffffff")
FONT = getattr(_ui, "FONT", "Arial")
PRIMARY = getattr(_ui, "PRIMARY", "#2563eb")
PRIMARY_DARK = getattr(_ui, "PRIMARY_DARK", "#1d4ed8")


# ==============================================================================
# 1. XỬ LÝ DỮ LIỆU & SẮP XẾP TĂNG DẦN
# ==============================================================================
def natural_sort_key(val):
    """Khóa sắp xếp tăng dần tự nhiên (Natural Ascending), ô trống xếp cuối."""
    if val is None or str(val).strip() == "":
        return (1, [])
    s = str(val).strip()
    parts = re.split(r"(\d+)", s)
    key = []
    for p in parts:
        if p.isdigit():
            key.append((0, int(p), p))
        else:
            key.append((1, 0, p.upper()))
    return (0, key)


def norm(val):
    if val is None:
        return ""
    return str(val).strip()


def code_key(val):
    """Khóa so khớp mã: bỏ khoảng trắng thừa, viết hoa, số nguyên dạng float (123.0) -> '123'."""
    if val is None:
        return ""
    if isinstance(val, float) and val.is_integer():
        val = int(val)
    return re.sub(r"\s+", "", str(val)).upper()


def fold(text):
    """Chuẩn hóa để so khớp tiêu đề: bỏ dấu tiếng Việt, hạ chữ thường, gọn khoảng trắng."""
    if text is None:
        return ""
    s = unicodedata.normalize("NFD", str(text))
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn")
    s = s.replace("đ", "d").replace("Đ", "d").lower()
    return re.sub(r"\s+", " ", s).strip()


# Các tên cột mã cần tìm (đã bỏ dấu), ưu tiên từ trên xuống dưới
CODE_HEADER_KEYS = ["ma hoa don", "ma giao dich", "so hoa don"]
MAX_HEADER_SCAN = 40
MONEY_HEADER_RE = re.compile(r"\b(tien|gia|thue|tong|phi|giam|thu khac|cod|doanh thu|thanh tien)\b")


def detect_money_cols(headers):
    """Các cột (index 0) có tiêu đề dạng tiền -> định dạng #,##0."""
    return {i for i, h in enumerate(headers) if h and MONEY_HEADER_RE.search(fold(h))}


def _col_to_idx(ref):
    letters = re.match(r"[A-Za-z]+", ref or "")
    if not letters:
        return None
    n = 0
    for ch in letters.group(0).upper():
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def _read_xlsx_raw(filepath):
    """
    Đọc .xlsx bằng cách đọc thẳng XML, dùng khi openpyxl không mở được
    (vd. file xuất từ KiotViet 'Tổng quan KVS fnb' có bảng style lỗi -> openpyxl báo 'list index out of range').
    Hỗ trợ inlineStr / sharedStrings / số / ô không có thuộc tính r.
    """
    import zipfile
    import xml.etree.ElementTree as ET

    def local(tag):
        return tag.rsplit("}", 1)[-1]

    def text_of(el):
        return "".join(t.text or "" for t in el.iter() if local(t.tag) == "t")

    with zipfile.ZipFile(filepath) as z:
        names = z.namelist()
        shared = []
        for n in names:
            if n.lower().endswith("sharedstrings.xml"):
                root = ET.fromstring(z.read(n))
                shared = [text_of(si) for si in root if local(si.tag) == "si"]
        sheet_files = sorted(
            (n for n in names if re.match(r"xl/worksheets/[^/]+\.xml$", n, re.I)),
            key=lambda s: [int(p) if p.isdigit() else p for p in re.split(r"(\d+)", s)],
        )
        result = []
        for sf in sheet_files:
            root = ET.fromstring(z.read(sf))
            grid = []
            for row_el in root.iter():
                if local(row_el.tag) != "row":
                    continue
                r_attr = row_el.get("r")
                r_idx = int(r_attr) - 1 if r_attr and r_attr.isdigit() else len(grid)
                while len(grid) <= r_idx:
                    grid.append([])
                row = grid[r_idx]
                col = 0
                for c in row_el:
                    if local(c.tag) != "c":
                        continue
                    ci = _col_to_idx(c.get("r"))
                    col = ci if ci is not None else col
                    t = c.get("t")
                    v_el = next((x for x in c if local(x.tag) == "v"), None)
                    v = v_el.text if v_el is not None else None
                    if t == "inlineStr":
                        is_el = next((x for x in c if local(x.tag) == "is"), None)
                        val = text_of(is_el) if is_el is not None else None
                    elif t == "s":
                        val = shared[int(v)] if v not in (None, "") and int(v) < len(shared) else None
                    elif t in ("str", "d", "e"):
                        val = v
                    elif t == "b":
                        val = (v == "1")
                    else:
                        val = None
                        if v not in (None, ""):
                            try:
                                f = float(v)
                                val = int(f) if f.is_integer() else f
                            except ValueError:
                                val = v
                    while len(row) <= col:
                        row.append(None)
                    row[col] = val
                    col += 1
            result.append((os.path.basename(sf), grid))
        return result


def _read_sheet_rows(filepath):
    """Trả về danh sách các (tên_sheet, list_of_rows) của file .xlsx/.xlsm/.csv."""
    ext = os.path.splitext(filepath)[1].lower()
    if ext == ".csv":
        for enc in ("utf-8-sig", "utf-8", "cp1258", "latin-1"):
            try:
                with open(filepath, newline="", encoding=enc) as f:
                    return [("csv", [list(r) for r in csv.reader(f)])]
            except UnicodeDecodeError:
                continue
        raise ValueError("Không đọc được file CSV (sai mã hóa ký tự).")
    if ext == ".xls":
        raise ValueError("Định dạng .xls cũ chưa được hỗ trợ. Hãy mở bằng Excel và Lưu thành .xlsx.")
    try:
        wb = openpyxl.load_workbook(filepath, data_only=True, read_only=True)
        try:
            sheets = []
            for ws in wb.worksheets:
                grid = [[c for c in row] for row in ws.iter_rows(values_only=True)]
                sheets.append((ws.title, grid))
        finally:
            wb.close()
        return sheets
    except PermissionError:
        raise
    except Exception:
        # openpyxl không mở được (style lỗi, v.v.) -> đọc thẳng XML
        try:
            return _read_xlsx_raw(filepath)
        except Exception as exc:
            raise ValueError(f"Không đọc được file Excel:\n{os.path.basename(filepath)}\n({exc})")


def _find_code_header(grid):
    """Tìm (dòng_tiêu_đề, cột_mã) trong MAX_HEADER_SCAN dòng đầu. Không thấy -> None."""
    best = None  # (độ ưu tiên, dòng, cột)
    for r in range(min(MAX_HEADER_SCAN, len(grid))):
        row = grid[r]
        for pri, key in enumerate(CODE_HEADER_KEYS):
            for c, v in enumerate(row):
                if fold(v) == key:
                    cand = (pri, r, c)
                    if best is None or cand < best:
                        best = cand
                    break
        if best is not None and best[1] == r and best[0] == 0:
            break
    if best is None:
        return None
    return best[1], best[2]


def _is_text_only(vals):
    return all(isinstance(v, str) for v in vals)


def _is_index_row(vals):
    """Dòng đánh số cột kiểu A, B, C, 1, 6, 7..."""
    for v in vals:
        if isinstance(v, str):
            if len(v.strip()) > 1:
                return False
        elif isinstance(v, (int, float)):
            if v > 30:
                return False
        else:
            return False
    return True


def _is_structural(row, code_idx):
    """Dòng tiêu đề nhóm / tổng cộng / thuế / chữ ký... không phải dữ liệu."""
    if code_key(row[code_idx]) != "":
        return False
    non_empty = [v for v in row if v is not None and str(v).strip() != ""]
    if len(non_empty) <= 2:
        return True
    for v in row[:4]:
        if isinstance(v, str):
            f = fold(v)
            if re.match(r"^(tong|thue|ngay \.|nguoi dai dien|\d+\. )", f):
                return True
    return False


def load_invoice_file(filepath):
    """
    Đọc BẤT KỲ file Excel/CSV hóa đơn nào (KVS, KVE, SỔ hoặc định dạng khác) - tự nhận dạng:
      - Tự tìm dòng tiêu đề và cột 'Mã hóa đơn' / 'Mã giao dịch' (không phụ thuộc vị trí).
      - Hỗ trợ tiêu đề 2 dòng (gộp ô) như file SỔ.
      - Đọc HẾT dữ liệu đến cuối file, kể cả khi có nhiều nhóm (1), (2), (3), (4) có dòng Tổng cộng xen giữa;
        các dòng tiêu đề nhóm / Tổng cộng / Thuế / chữ ký được bỏ qua chứ không dừng đọc.
    Trả về (headers, rows, code_idx) đã sắp xếp tăng dần theo mã.
    """
    found = None
    for name, grid in _read_sheet_rows(filepath):
        pos = _find_code_header(grid)
        if pos:
            found = (name, grid, pos)
            break
    if not found:
        raise ValueError(
            "Không tìm thấy cột 'Mã hóa đơn' hoặc 'Mã giao dịch' trong file:\n"
            + os.path.basename(filepath)
        )
    _, grid, (hdr_r, code_idx) = found
    ncols = max(len(r) for r in grid)
    grid = [list(r) + [None] * (ncols - len(r)) for r in grid]

    top = grid[hdr_r]
    headers = [str(v).strip() if v is not None else "" for v in top]

    # Dòng tiêu đề phụ (gộp 2 dòng) + dòng đánh số cột: bỏ qua ở đầu vùng dữ liệu
    r = hdr_r + 1
    while r < len(grid):
        row = grid[r]
        vals = [v for v in row if v is not None and str(v).strip() != ""]
        if not vals:
            r += 1
            continue
        if code_key(row[code_idx]) == "" and _is_text_only(vals) and len(vals) >= 2 \
                and not _is_structural(row, code_idx):
            # dòng tiêu đề phụ: ghép vào tiêu đề chính
            for c, v in enumerate(row):
                if v is not None and str(v).strip():
                    sub = str(v).strip()
                    headers[c] = f"{headers[c]} - {sub}" if headers[c] and fold(headers[c]) != fold(sub) else sub
            r += 1
            continue
        if _is_index_row(vals):
            r += 1
            continue
        break
    headers = [h if h else f"Cột {i + 1}" for i, h in enumerate(headers)]

    rows = []
    for rr in range(r, len(grid)):
        row = grid[rr]
        if not any(v is not None and str(v).strip() != "" for v in row):
            continue
        if _is_structural(row, code_idx):
            continue
        rows.append(row)

    rows.sort(key=lambda x: natural_sort_key(x[code_idx]))
    return headers, rows, code_idx


def inspect_invoice_file(filepath):
    """Kiểm tra nhanh file có cột mã hay không. Trả về tên cột mã tìm được; không có -> raise ValueError."""
    headers, rows, code_idx = load_invoice_file(filepath)
    if not rows:
        raise ValueError(f"File không có dòng dữ liệu nào dưới cột \"{headers[code_idx]}\":\n{os.path.basename(filepath)}")
    return headers[code_idx]


# ==============================================================================
# 2. XUẤT FILE EXCEL KẾT QUẢ (TÔ MÀU XANH / ĐỎ & THỐNG KÊ)
# ==============================================================================
def export_comparison_excel(selected_pairs, loaded_data, output_path):
    """
    selected_pairs: list các cặp được chọn, vd ['KVS-KVE', 'KVS-SO', 'KVE-SO']
    loaded_data: dict chứa dữ liệu đã đọc {'KVS': (headers, rows, code_idx), ...}
    Dùng chế độ write_only để tiết kiệm RAM tối đa (phù hợp server 512 MB).
    """
    import gc
    from openpyxl.cell import WriteOnlyCell

    out_wb = openpyxl.Workbook(write_only=True)

    FONT_FAMILY = "Arial"
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    center_align = Alignment(horizontal="center")
    title_font = Font(name=FONT_FAMILY, size=13, bold=True, color="1F4E78")
    subtitle_font = Font(name=FONT_FAMILY, size=10, italic=True, color="595959")
    regular_font = Font(name=FONT_FAMILY, size=10, color="000000")
    bold_font = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")

    # Màu xanh cho dòng TRÙNG, màu đỏ cho dòng KHÔNG TRÙNG (tạo sẵn ngoài vòng lặp để giảm RAM)
    green_fill = PatternFill(start_color="D9EAD3", end_color="D9EAD3", fill_type="solid")
    green_font = Font(name=FONT_FAMILY, size=10, color="1E4620")
    green_font_bold = Font(name=FONT_FAMILY, size=10, bold=True, color="1E4620")
    red_fill = PatternFill(start_color="F4CCCC", end_color="F4CCCC", fill_type="solid")
    red_font = Font(name=FONT_FAMILY, size=10, color="7F0000")
    red_font_bold = Font(name=FONT_FAMILY, size=10, bold=True, color="7F0000")
    zebra_fill = PatternFill(start_color="F9FAFC", end_color="F9FAFC", fill_type="solid")

    thin_side = Side(style="thin", color="D9D9D9")
    med_bottom = Side(style="medium", color="1F4E78")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    header_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=med_bottom)

    def make_cell(ws, val, font=None, fill=None, border=None, align=None, num_fmt=None):
        c = WriteOnlyCell(ws, value=val)
        if font is not None:
            c.font = font
        if fill is not None:
            c.fill = fill
        if border is not None:
            c.border = border
        if align is not None:
            c.alignment = align
        if num_fmt is not None:
            c.number_format = num_fmt
        return c

    def calc_widths(headers, rows, extra_widths=None):
        widths = {}
        sample = rows[:200]
        for idx in range(len(headers)):
            max_len = max(10, min(len(str(headers[idx])) if headers[idx] is not None else 0, 42))
            for r in sample:
                if idx < len(r) and r[idx] is not None:
                    ln = min(len(str(r[idx])), 42)
                    if ln > max_len:
                        max_len = ln
            if extra_widths and (idx + 1) in extra_widths:
                max_len = extra_widths[idx + 1]
            widths[idx + 1] = max_len + 4
        return widths

    def apply_widths(ws, widths):
        for col_idx, w in widths.items():
            ws.column_dimensions[get_column_letter(col_idx)].width = w

    display_name_map = {
        "KVS": "KVS",
        "KVE": "KVE",
        "SO": "SỔ",
    }

    # Tạo tập mã duy nhất cho từng file có mặt
    code_sets = {}
    for key, (headers, rows, code_idx) in loaded_data.items():
        code_sets[key] = {code_key(r[code_idx]) for r in rows if code_key(r[code_idx]) != ""}

    # Xác định các file cần đưa vào sheet dữ liệu gốc đã sắp xếp
    involved_keys = []
    for pair in selected_pairs:
        a, b = pair.split("-")
        if a not in involved_keys:
            involved_keys.append(a)
        if b not in involved_keys:
            involved_keys.append(b)

    # Xây dựng các chiều so sánh từ các cặp được chọn
    comparisons = []
    for pair in selected_pairs:
        left_k, right_k = pair.split("-")
        pair_label = f"{display_name_map[left_k]} - {display_name_map[right_k]}"
        comparisons.append((pair_label, left_k, right_k))
        comparisons.append((pair_label, right_k, left_k))

    # Sheet Tổng hợp đối chiếu
    ws_sum = out_wb.create_sheet(title="Tong_Hop_Doi_Chieu")
    ws_sum.views.sheetView[0].showGridLines = True
    apply_widths(ws_sum, {1: 10, 2: 20, 3: 32, 4: 19, 5: 24, 6: 26, 7: 20})

    ws_sum.append([make_cell(ws_sum, "BÁO CÁO TỔNG HỢP SẮP XẾP & ĐỐI CHIẾU LỌC TRÙNG HÓA ĐƠN", font=title_font)])
    ws_sum.append([make_cell(ws_sum, "Nguyên tắc sắp xếp: Tăng dần tự nhiên theo Mã hóa đơn / Mã giao dịch (dòng trống mã xếp cuối)", font=subtitle_font)])
    ws_sum.append([])
    ws_sum.append([
        make_cell(ws_sum, "QUY ƯỚC MÀU SẮC:", font=bold_font),
        make_cell(ws_sum, "Màu xanh = TRÙNG KHỚP", font=green_font, fill=green_fill, border=cell_border),
        make_cell(ws_sum, "Màu đỏ = KHÔNG TRÙNG", font=red_font, fill=red_fill, border=cell_border),
    ])
    ws_sum.append([])

    sum_headers = [
        "STT",
        "Cặp đối chiếu",
        "Chiều đối chiếu",
        "Tổng số dòng",
        "Dòng TRÙNG (Xanh)",
        "Dòng KHÔNG TRÙNG (Đỏ)",
        "Tỷ lệ trùng (%)",
    ]
    header_row = 6
    ws_sum.row_dimensions[header_row].height = 28
    ws_sum.append([make_cell(ws_sum, h, font=header_font, fill=header_fill, border=header_border, align=header_align) for h in sum_headers])

    for idx, (pair_label, src_k, tgt_k) in enumerate(comparisons):
        r = header_row + 1 + idx
        _src_headers, src_rows, _src_code_idx = loaded_data[src_k]
        sheet_name = f"SS_{display_name_map[src_k]}_vs_{display_name_map[tgt_k]}"
        end_r = 4 + len(src_rows)
        row_bg = zebra_fill if idx % 2 == 1 else None

        ws_sum.append([
            make_cell(ws_sum, idx + 1, font=regular_font, fill=row_bg, border=cell_border, align=center_align),
            make_cell(ws_sum, pair_label, font=regular_font, fill=row_bg, border=cell_border, align=center_align),
            make_cell(ws_sum, f"{display_name_map[src_k]} đối chiếu sang {display_name_map[tgt_k]}", font=regular_font, fill=row_bg, border=cell_border),
            make_cell(ws_sum, f"=COUNTA('{sheet_name}'!A5:A{end_r})", font=regular_font, fill=row_bg, border=cell_border, num_fmt="#,##0"),
            make_cell(ws_sum, f"=COUNTIF('{sheet_name}'!A5:A{end_r}, \"TRÙNG\")", font=green_font, fill=green_fill, border=cell_border, num_fmt="#,##0"),
            make_cell(ws_sum, f"=COUNTIF('{sheet_name}'!A5:A{end_r}, \"KHÔNG TRÙNG\")", font=red_font, fill=red_fill, border=cell_border, num_fmt="#,##0"),
            make_cell(ws_sum, f"=IF(D{r}>0, E{r}/D{r}, 0)", font=regular_font, fill=row_bg, border=cell_border, num_fmt="0.0%"),
        ])

    # Biểu đồ cột xếp chồng trên sheet Tổng hợp
    last_sum_row = header_row + len(comparisons)
    if comparisons:
        chart = BarChart()
        chart.type = "col"
        chart.style = 10
        chart.grouping = "stacked"
        chart.overlap = 100
        chart.title = "Thống kê lọc trùng theo các cặp đối chiếu"
        chart.y_axis.title = "Số lượng dòng"
        chart.x_axis.title = "Chiều đối chiếu"
        data_ref = Reference(ws_sum, min_col=5, min_row=header_row, max_col=6, max_row=last_sum_row)
        cats_ref = Reference(ws_sum, min_col=3, min_row=header_row + 1, max_row=last_sum_row)
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(cats_ref)
        if len(chart.series) >= 2:
            chart.series[0].graphicalProperties.solidFill = "6AA84F"
            chart.series[1].graphicalProperties.solidFill = "CC0000"
        chart.width = 18
        chart.height = 10
        ws_sum.add_chart(chart, f"A{last_sum_row + 3}")

    # Tạo các sheet dữ liệu đã sắp xếp tăng dần
    for k in involved_keys:
        headers, rows, code_idx = loaded_data[k]
        lbl = display_name_map[k]
        ws = out_wb.create_sheet(title=f"{lbl}_SapXep")
        ws.views.sheetView[0].showGridLines = True
        apply_widths(ws, calc_widths(headers, rows))
        ws.freeze_panes = "A5"
        ws.auto_filter.ref = f"A4:{get_column_letter(len(headers))}{4 + len(rows)}"

        ws.append([make_cell(ws, f"DỮ LIỆU {lbl} ĐÃ SẮP XẾP TĂNG DẦN", font=title_font)])
        ws.append([make_cell(ws, f"Tổng số dòng: {len(rows):,} | Sắp xếp tăng dần theo cột '{headers[code_idx]}'", font=subtitle_font)])
        ws.append([])
        ws.row_dimensions[4].height = 26
        ws.append([make_cell(ws, h, font=header_font, fill=header_fill, border=header_border, align=header_align) for h in headers])

        m_cols = detect_money_cols(headers)
        for r_offset, row_data in enumerate(rows):
            row_bg = zebra_fill if r_offset % 2 == 1 else None
            out_row = [
                make_cell(
                    ws, val, font=regular_font, fill=row_bg, border=cell_border,
                    num_fmt="#,##0" if (c_idx in m_cols and isinstance(val, (int, float))) else None,
                )
                for c_idx, val in enumerate(row_data)
            ]
            ws.append(out_row)

    # Tạo các sheet đối chiếu tô màu xanh / đỏ
    for pair_label, src_k, tgt_k in comparisons:
        headers, rows, code_idx = loaded_data[src_k]
        target_set = code_sets[tgt_k]
        src_lbl = display_name_map[src_k]
        tgt_lbl = display_name_map[tgt_k]

        full_headers = ["Trạng thái lọc trùng", f"Ghi chú đối chiếu ({tgt_lbl})"] + headers
        ws = out_wb.create_sheet(title=f"SS_{src_lbl}_vs_{tgt_lbl}")
        ws.views.sheetView[0].showGridLines = True
        apply_widths(ws, calc_widths(full_headers, [([None, None] + list(r)) for r in rows[:200]], {1: 20, 2: 28}))
        ws.freeze_panes = "C5"
        ws.auto_filter.ref = f"A4:{get_column_letter(len(full_headers))}{4 + len(rows)}"

        ws.append([make_cell(ws, f"SO SÁNH CẶP [{pair_label}]: {src_lbl} ĐỐI CHIẾU SANG {tgt_lbl}", font=title_font)])
        ws.append([make_cell(ws, f"Màu xanh = TRÙNG (Có trong {tgt_lbl}) | Màu đỏ = KHÔNG TRÙNG (Không có trong {tgt_lbl})", font=subtitle_font)])
        ws.append([])
        ws.row_dimensions[4].height = 26
        ws.append([make_cell(ws, h, font=header_font, fill=header_fill, border=header_border, align=header_align) for h in full_headers])

        m_cols = detect_money_cols(headers)
        for row_data in rows:
            code_val = code_key(row_data[code_idx])
            is_dup = (code_val != "" and code_val in target_set)

            status_text = "TRÙNG" if is_dup else "KHÔNG TRÙNG"
            if code_val == "":
                note_text = f"Trống mã - Không khớp {tgt_lbl}"
            elif is_dup:
                note_text = f"Trùng mã trên {tgt_lbl}"
            else:
                note_text = f"Không có trên {tgt_lbl}"

            row_fill = green_fill if is_dup else red_fill
            row_font = green_font if is_dup else red_font
            row_font_b = green_font_bold if is_dup else red_font_bold

            out_row = [
                make_cell(ws, status_text, font=row_font_b, fill=row_fill, border=cell_border, align=center_align),
                make_cell(ws, note_text, font=row_font, fill=row_fill, border=cell_border),
            ]
            for c_idx, val in enumerate(row_data):
                out_row.append(make_cell(
                    ws, val, font=row_font, fill=row_fill, border=cell_border,
                    num_fmt="#,##0" if (c_idx in m_cols and isinstance(val, (int, float))) else None,
                ))
            ws.append(out_row)

    out_wb.save(output_path)
    out_wb.close()
    gc.collect()


# ==============================================================================
# 3. GIAO DIỆN DESKTOP (TKINTER)
# ==============================================================================
class InvoiceCompareApp(tk.Frame):
    def __init__(self, parent):
        super().__init__(parent, bg=BG)

        self.path_kvs = tk.StringVar()
        self.path_kve = tk.StringVar()
        self.path_so = tk.StringVar()

        self.opt_kvs_kve = tk.BooleanVar(value=True)
        self.opt_kvs_so = tk.BooleanVar(value=False)
        self.opt_kve_so = tk.BooleanVar(value=False)

        self._build_ui()

    def _build_ui(self):
        # Không gọi style.theme_use(): theme ttk do main.py / ui_common.apply_styles quản lý chung cho mọi module.

        # Banner tiêu đề
        header_frame = tk.Frame(self, bg=ACCENT, height=68)
        header_frame.pack(fill="x")
        header_frame.pack_propagate(False)

        tk.Label(
            header_frame,
            text="CÔNG CỤ SẮP XẾP & LỌC TRÙNG HÓA ĐƠN (KVS – KVE – SỔ)",
            font=(FONT, 13, "bold"),
            fg="white",
            bg=ACCENT,
        ).pack(pady=(12, 2))
        tk.Label(
            header_frame,
            text="Tự động sắp xếp tăng dần • Tô màu Xanh (Trùng) / Đỏ (Không trùng) • Hỗ trợ chạy độc lập từng cặp",
            font=(FONT, 9),
            fg="#D9E1F2",
            bg=ACCENT,
        ).pack()

        # Khung 1: Chọn file đầu vào (dùng chung kiểu ô chọn file với các module khác)
        file_frame = tk.Frame(self, bg=BG)
        file_frame.pack(fill="x", padx=PAD_FLAT, pady=(10, 6))

        tk.Label(
            file_frame,
            text="Chọn các file Excel đầu vào (chỉ cần chọn các file thuộc cặp muốn so sánh)",
            font=(FONT, 10), fg="#555555", bg=BG, anchor="w",
        ).pack(anchor="w")
        self._create_file_row(file_frame, "FILE KVS (CÓ CỘT MÃ HÓA ĐƠN)", self.path_kvs)
        self._create_file_row(file_frame, "FILE KVE (CÓ CỘT MÃ HÓA ĐƠN)", self.path_kve)
        self._create_file_row(file_frame, "FILE SỔ (MÃ GIAO DỊCH)", self.path_so)

        tk.Label(
            file_frame,
            text=(
                "Các file chấp nhận (chỉ cần có cột \"Mã hóa đơn\" hoặc \"Mã giao dịch\", tự nhận dạng vị trí cột):\n"
                "  • KVS: Chi tiết KVS Retail · Tổng quan KVS Retail · Chi tiết KVS Fnb · Tổng quan KVS Fnb\n"
                "  • KVE: Tổng hợp KVE · Bảng kê tổng hợp · Bảng kê chi tiết\n"
                "  • SỔ: Sổ chi tiết doanh thu (đọc hết mọi nhóm đến cuối file)   |   Định dạng: .xlsx .xlsm .csv"
            ),
            font=(FONT, 9), fg="#555555", bg=BG, justify="left", anchor="w",
        ).pack(anchor="w", pady=(8, 0))

        # Khung 2: Tùy chọn cặp đối chiếu
        opt_frame = tk.LabelFrame(
            self,
            text=" 2. Tùy chọn các cặp file cần đối chiếu & xuất kết quả ",
            font=(FONT, 10, "bold"),
            fg=ACCENT,
            bg=BG,
            padx=14,
            pady=10,
        )
        opt_frame.pack(fill="x", padx=PAD_FLAT, pady=8)

        cb_style = {"font": (FONT, 10), "bg": BG, "activebackground": BG, "cursor": "hand2"}
        tk.Checkbutton(
            opt_frame,
            text="Cặp KVS – KVE   (Yêu cầu có file KVS và file KVE)",
            variable=self.opt_kvs_kve,
            **cb_style,
        ).grid(row=0, column=0, sticky="w", pady=3)

        tk.Checkbutton(
            opt_frame,
            text="Cặp KVS – SỔ    (Yêu cầu có file KVS và file SỔ)",
            variable=self.opt_kvs_so,
            **cb_style,
        ).grid(row=1, column=0, sticky="w", pady=3)

        tk.Checkbutton(
            opt_frame,
            text="Cặp KVE – SỔ    (Yêu cầu có file KVE và file SỔ)",
            variable=self.opt_kve_so,
            **cb_style,
        ).grid(row=2, column=0, sticky="w", pady=3)

        # Nút chọn nhanh tất cả
        btn_select_all = tk.Button(
            opt_frame,
            text="Chọn tất cả 3 cặp",
            font=(FONT, 9),
            bg="#E7EEF8",
            fg=ACCENT,
            relief="flat", bd=0,
            cursor="hand2",
            command=self._select_all_pairs,
        )
        btn_select_all.grid(row=0, column=1, rowspan=3, padx=(60, 0), ipadx=10, ipady=6)

        # Khung 3: Trạng thái & Nút chạy
        action_frame = tk.Frame(self, bg=BG)
        action_frame.pack(side="bottom", fill="x", padx=PAD_FLAT, pady=(8, 8))   # sát đáy như các module khác

        self.status_label = tk.Label(
            action_frame,
            text="Sẵn sàng. Vui lòng chọn file và tích chọn cặp đối chiếu.",
            font=(FONT, 9, "italic"),
            fg="#333333",
            bg=BG,
        )
        self.status_label.pack(anchor="w", pady=(0, 8))

        self.progress = ttk.Progressbar(action_frame, mode="indeterminate", length=680)
        self.progress.pack(fill="x", pady=(0, 12))

        # Hàng nút ở đáy, cùng thứ tự/vị trí với các module khác: [Chạy] [Mở thư mục kết quả] [Thoát] (căn phải)
        btns = tk.Frame(action_frame, bg=BG)
        btns.pack(fill="x")
        ttk.Button(btns, text="Thoát", style="Std.TButton",
                   command=lambda: self.winfo_toplevel().destroy()).pack(side="right")
        self.open_btn = ttk.Button(btns, text="Mở thư mục kết quả", style="Std.TButton", state="disabled",
                                   command=self._open_result_folder)
        self.open_btn.pack(side="right", padx=(0, 8))
        self.run_btn = ttk.Button(btns, text="SO SÁNH & XUẤT FILE EXCEL", style="Start.TButton",
                                  command=self._on_run_clicked)
        self.run_btn.pack(side="right", padx=(0, 8))
        self._last_dir = None

    def _open_result_folder(self):
        path = self._last_dir
        if not path:
            return
        try:
            if sys.platform.startswith("win"):
                os.startfile(path)  # type: ignore[attr-defined]
            elif sys.platform == "darwin":
                subprocess.Popen(["open", str(path)])
            else:
                subprocess.Popen(["xdg-open", str(path)])
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror("Lỗi", f"Không mở được thư mục:\n{exc}")

    def _create_file_row(self, parent, label_text, var):
        file_field(parent, label_text, var, lambda v=var: self._browse_file(v), readonly=True,
                   clear_command=lambda v=var: self._clear_file(v))

    def _browse_file(self, target_var):
        path = filedialog.askopenfilename(
            title="Chọn file Excel",
            filetypes=[("Excel/CSV files", "*.xlsx *.xlsm *.csv"), ("All files", "*.*")],
        )
        if path:
            try:
                info = inspect_invoice_file(path)
            except Exception as exc:
                messagebox.showerror("File không hợp lệ", str(exc))
                return
            target_var.set(path)
            self.status_label.config(text=f"File hợp lệ: {os.path.basename(path)} - cột mã: \"{info}\"")
            # Tự động gợi ý tích chọn cặp phù hợp dựa trên các file đã chọn
            has_kvs = bool(self.path_kvs.get().strip())
            has_kve = bool(self.path_kve.get().strip())
            has_so = bool(self.path_so.get().strip())
            self.opt_kvs_kve.set(has_kvs and has_kve)
            self.opt_kvs_so.set(has_kvs and has_so)
            self.opt_kve_so.set(has_kve and has_so)

    def _clear_file(self, target_var):
        target_var.set("")
        has_kvs = bool(self.path_kvs.get().strip())
        has_kve = bool(self.path_kve.get().strip())
        has_so = bool(self.path_so.get().strip())
        if not (has_kvs and has_kve):
            self.opt_kvs_kve.set(False)
        if not (has_kvs and has_so):
            self.opt_kvs_so.set(False)
        if not (has_kve and has_so):
            self.opt_kve_so.set(False)

    def _select_all_pairs(self):
        self.opt_kvs_kve.set(True)
        self.opt_kvs_so.set(True)
        self.opt_kve_so.set(True)

    def _on_run_clicked(self):
        selected_pairs = []
        if self.opt_kvs_kve.get():
            selected_pairs.append("KVS-KVE")
        if self.opt_kvs_so.get():
            selected_pairs.append("KVS-SO")
        if self.opt_kve_so.get():
            selected_pairs.append("KVE-SO")

        if not selected_pairs:
            messagebox.showwarning("Thiếu tùy chọn", "Vui lòng tích chọn ít nhất 1 cặp file cần đối chiếu!")
            return

        # Kiểm tra các file bắt buộc tương ứng với các cặp đã tích chọn
        need_kvs = any("KVS" in p for p in selected_pairs)
        need_kve = any("KVE" in p for p in selected_pairs)
        need_so = any("SO" in p for p in selected_pairs)

        missing_msgs = []
        if need_kvs and not self.path_kvs.get().strip():
            missing_msgs.append("- File KVS (cần cho cặp có chứa KVS)")
        if need_kve and not self.path_kve.get().strip():
            missing_msgs.append("- File KVE (cần cho cặp có chứa KVE)")
        if need_so and not self.path_so.get().strip():
            missing_msgs.append("- File SỔ (cần cho cặp có chứa SỔ)")

        if missing_msgs:
            messagebox.showerror(
                "Thiếu file đầu vào",
                "Các cặp bạn chọn yêu cầu bổ sung file sau:\n\n" + "\n".join(missing_msgs),
            )
            return

        default_name = "Ket_Qua_Doi_Chieu_" + "_va_".join(selected_pairs) + ".xlsx"
        save_path = filedialog.asksaveasfilename(
            title="Lưu file kết quả đối chiếu",
            defaultextension=".xlsx",
            initialfile=default_name,
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not save_path:
            return

        self.run_btn.config(state="disabled")
        self.open_btn.config(state="disabled")
        self.progress.start(12)
        self.status_label.config(text="Đang đọc dữ liệu, sắp xếp tăng dần và lọc trùng... Vui lòng chờ.")

        # Lấy đường dẫn ở luồng chính (không đọc biến tkinter trong luồng phụ)
        paths = {}
        if need_kvs:
            paths["KVS"] = self.path_kvs.get().strip()
        if need_kve:
            paths["KVE"] = self.path_kve.get().strip()
        if need_so:
            paths["SO"] = self.path_so.get().strip()

        self._result_q = queue.Queue()
        thread = threading.Thread(
            target=self._process_worker,
            args=(selected_pairs, paths, save_path, self._result_q),
            daemon=True,
        )
        thread.start()
        self.after(150, self._poll_worker)

    def _process_worker(self, selected_pairs, paths, save_path, result_q):
        """Chạy ở luồng phụ: KHÔNG đụng tới widget/biến tkinter, chỉ đẩy kết quả vào queue."""
        try:
            loaded_data = {}
            for key, path in paths.items():
                loaded_data[key] = load_invoice_file(path)
            export_comparison_excel(selected_pairs, loaded_data, save_path)
            result_q.put(("ok", save_path))
        except PermissionError:
            result_q.put(("err", "Không ghi/đọc được file. Nếu file kết quả hoặc file nguồn đang mở trong Excel, "
                                 "hãy đóng lại rồi chạy lại."))
        except BaseException as exc:  # noqa: BLE001 - không để luồng phụ chết im lặng
            traceback.print_exc()
            result_q.put(("err", str(exc) or exc.__class__.__name__))

    def _poll_worker(self):
        """Chạy ở luồng chính: kiểm tra kết quả của luồng phụ."""
        try:
            kind, payload = self._result_q.get_nowait()
        except queue.Empty:
            self.after(150, self._poll_worker)
            return
        if kind == "ok":
            self._on_success(payload)
        else:
            self._on_error(payload)

    def _on_success(self, save_path):
        self.progress.stop()
        self.run_btn.config(state="normal")
        self._last_dir = os.path.dirname(os.path.abspath(save_path))
        self.open_btn.config(state="normal")
        self.status_label.config(text=f"Hoàn tất! Đã lưu tại: {save_path}")
        if messagebox.askyesno("Thành công", f"Đã xuất file đối chiếu thành công!\n\nĐường dẫn: {save_path}\n\nBạn có muốn mở file ngay bây giờ không?"):
            try:
                os.startfile(save_path)
            except Exception:
                pass

    def _on_error(self, err_msg):
        self.progress.stop()
        self.run_btn.config(state="normal")
        self.status_label.config(text="Có lỗi xảy ra trong quá trình xử lý.")
        messagebox.showerror("Lỗi xử lý file", f"Không thể hoàn tất đối chiếu:\n\n{err_msg}")


def build_gui(parent):
    app = InvoiceCompareApp(parent)
    app.pack(fill="both", expand=True)
    return app
