#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
CÔNG CỤ NHẬP TÁCH FILE HDDT  -  by NT_VK

Một tool, hai chế độ (hai tab):
  - HÓA ĐƠN BÁN HÀNG (HDBH): nhập Bảng kê vào file mẫu 1.xlsx (24 cột).
  - BẢNG KÊ GTGT          : nhập Bảng kê GTGT vào "File mẫu GTGT.xlsx" (có % VAT, Tiền VAT).

Mỗi chế độ chạy 2 bước:
  BƯỚC 1 - NHẬP : đưa dữ liệu bảng kê vào sheet "Mẫu import" của file mẫu
                  (giữ nguyên tất cả sheet và 4 dòng đầu; ngày hóa đơn = ngày chạy tool;
                   điền "TM/CK" và "Hàng hóa, dịch vụ").
  BƯỚC 2 - TÁCH : chia kết quả thành nhiều file, mỗi file DƯỚI 1000 dòng (gồm cả dòng 1-4), dòng 1-4
                  luôn có ở đầu mỗi file, các dòng cùng Mã hóa đơn không bao giờ bị tách sang 2 file.

Chạy:
  python Cong_cu_nhap_tach_file_HDDT.py                                     -> mở giao diện
  python Cong_cu_nhap_tach_file_HDDT.py hdbh|gtgt bangke.xlsx [mau.xlsx] [thu_muc_ra]  -> dòng lệnh

Yêu cầu: Python 3.10+ và openpyxl  (pip install openpyxl)
"""
import os
import queue
import shutil
import subprocess
import sys
import tempfile
import threading
import traceback
from copy import copy
from datetime import date
from pathlib import Path

try:
    from openpyxl import load_workbook
except ImportError:
    load_workbook = None

APP_TITLE = "Công cụ nhập tách file HDDT by NT_VK"
HDBH_TEMPLATE_NAME = "1.xlsx"
GTGT_TEMPLATE_NAME = "File mẫu GTGT.xlsx"
SHEET_NAME = "Mẫu import"
HEADER_ROW = 3            # (HDBH) dòng tiêu đề cột trong file mẫu
FIRST_DATA_ROW = 5        # dòng dữ liệu đầu tiên (dòng 1-4 là phần đầu giữ nguyên)
KEEP_TOP_ROWS = 4         # số dòng đầu giữ lại ở mỗi file tách
MAX_ROWS_PER_FILE = 999   # "dưới 1000 dòng", gồm cả 4 dòng đầu
INVOICE_HEADER = "Mã hóa đơn *"   # (GTGT)

# ---------------------------------------------------------------- HDBH: hằng số
DEST_HEADERS = [
    "Mã hóa đơn", "Ngày hóa đơn", "Kênh bán", "Mã khách hàng", "Mã số thuế", "Tên khách hàng",
    "Họ tên người mua", "Số CCCD", "Địa chỉ", "Điện thoại", "Email nhận HĐ",
    "Hình thức thanh toán", "Tên ngân hàng", "Mã hàng", "Tính chất hàng hóa, dịch vụ",
    "Tên hàng hóa, dịch vụ", "Đơn vị tính", "Số lượng", "Đơn giá", "Thành tiền trước CK",
    "Chiết khấu (%)", "Tiền chiết khấu", "Thành tiền", "Tiền giảm thuế", "Tổng tiền",
]

# Tên cột chấp nhận trong file Bảng kê cho từng cột đích
SOURCE_ALIASES = {
    "Mã hóa đơn": ["Mã hóa đơn"],
    "Kênh bán": ["Kênh bán"],
    "Mã khách hàng": ["Mã khách hàng"],
    "Mã số thuế": ["Mã số thuế"],
    "Tên khách hàng": ["Tên khách hàng"],
    "Họ tên người mua": ["Họ tên người mua"],
    "Số CCCD": ["Số CCCD", "CCCD"],
    "Địa chỉ": ["Địa chỉ"],
    "Điện thoại": ["Số điện thoại", "Điện thoại"],
    "Email nhận HĐ": ["Email", "Email nhận HĐ"],
    "Tên ngân hàng": ["Tên ngân hàng"],
    "Mã hàng": ["Mã hàng"],
    "Tên hàng hóa, dịch vụ": ["Tên hàng", "Tên hàng hóa, dịch vụ"],
    "Đơn vị tính": ["Đơn vị tính"],
    "Số lượng": ["Số lượng"],
    "Đơn giá": ["Đơn giá"],
    "Thành tiền": ["Thành tiền"],
    "Chiết khấu (%)": ["Tỉ lệ chiết khấu", "Tỷ lệ chiết khấu", "Chiết khấu (%)"],
    "Tiền chiết khấu": ["Tiền chiết khấu"],
    "Tiền giảm thuế": ["Số tiền giảm thuế", "Tiền giảm thuế"],
    "Tổng tiền": ["Tổng tiền"],
}

# ---------------------------------------------------------------- GTGT: hằng số
# Tên cột trong Bảng kê -> tên cột trong sheet "Mẫu import"
COLUMN_MAP = {
    "Mã hóa đơn": "Mã hóa đơn *",
    "Kênh bán": "Kênh bán",
    "Mã khách hàng": "Mã khách hàng",
    "Mã số thuế": "Mã số thuế",
    "Tên khách hàng": "Tên khách hàng",
    "Họ tên người mua": "Họ tên người mua",
    "Số CCCD": "Số CCCD",
    "Địa chỉ": "Địa chỉ",
    "Số điện thoại": "Điện thoại",
    "Email": "Email nhận HĐ",
    "Tên ngân hàng": "Tên ngân hàng",
    "Mã hàng": "Mã hàng",
    "Tên hàng": "Tên hàng hóa, dịch vụ *",
    "Đơn vị tính": "Đơn vị tính",
    "Số lượng": "Số lượng",
    "Đơn giá": "Đơn giá",
    "Tỉ lệ chiết khấu": "Chiết khấu (%)",
    "Tiền chiết khấu": "Tiền chiết khấu",
    "Thành tiền": "Thành tiền",
    "Thuế suất": "% VAT",
    "Tiền thuế GTGT": "Tiền VAT",
    "Tổng tiền": "Tổng tiền *",
}
FIXED_VALUES = {
    "Hình thức thanh toán *": "TM/CK",
    "Tính chất hàng hóa, dịch vụ *": "Hàng hóa, dịch vụ",
}


def app_dir():
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


# =============================================================================
# BƯỚC 1A: NHẬP BẢNG KÊ HDBH
# =============================================================================
def hdbh_norm(value):
    if value is None:
        return ""
    return " ".join(str(value).strip().lower().replace("\n", " ").replace("*", "").split())


def hdbh_find_header_row(ws):
    for r in range(1, min(ws.max_row, 30) + 1):
        vals = [hdbh_norm(ws.cell(r, c).value) for c in range(1, ws.max_column + 1)]
        if "mã hóa đơn" in vals and ("mã hàng" in vals or "tên hàng" in vals):
            return r
    raise ValueError("Không tìm thấy hàng tiêu đề có 'Mã hóa đơn' và 'Mã hàng' (hoặc 'Tên hàng') trong file Bảng kê.")


def hdbh_build_header_map(ws, header_row):
    result = {}
    for c in range(1, ws.max_column + 1):
        key = hdbh_norm(ws.cell(header_row, c).value)
        if key:
            result[key] = c
    return result


def hdbh_get_source_value(ws, row, header_map, dest_header):
    for alias in SOURCE_ALIASES.get(dest_header, []):
        col = header_map.get(hdbh_norm(alias))
        if col:
            return ws.cell(row, col).value
    return None


def hdbh_is_data_row(ws, row, header_map):
    keys = ["Mã hóa đơn", "Mã hàng", "Tên hàng hóa, dịch vụ"]
    return any(hdbh_get_source_value(ws, row, header_map, k) not in (None, "") for k in keys)


def copy_row_style(ws, source_row, target_row, max_col):
    ws.row_dimensions[target_row].height = ws.row_dimensions[source_row].height
    for c in range(1, max_col + 1):
        src, dst = ws.cell(source_row, c), ws.cell(target_row, c)
        if src.has_style:
            dst._style = copy(src._style)
        if src.number_format:
            dst.number_format = src.number_format
        if src.alignment:
            dst.alignment = copy(src.alignment)
        if src.protection:
            dst.protection = copy(src.protection)


def warn_columns(log, src_missing, tpl_missing, tpl_unknown):
    """Cột thiếu / cột lạ chỉ CẢNH BÁO (không dừng): trường tương ứng để trống, phần còn lại vẫn chạy bình thường."""
    if src_missing:
        log("! Cảnh báo: Bảng kê KHÔNG có cột: " + ", ".join(src_missing) + " -> để trống các trường này.")
    if tpl_missing:
        log("! Cảnh báo: Mẫu import KHÔNG có cột: " + ", ".join(tpl_missing) + " -> bỏ qua dữ liệu cột này.")
    if tpl_unknown:
        log("! Cảnh báo: Mẫu import có cột tool CHƯA hỗ trợ: " + ", ".join(tpl_unknown) + " -> để trống.")


def hdbh_find_template_header(ws):
    """Dòng tiêu đề của sheet 'Mẫu import' (thường là dòng 3): dòng có cột 'Mã hóa đơn'."""
    for r in range(1, min(ws.max_row, 8) + 1):
        if any(hdbh_norm(ws.cell(r, c).value) == "mã hóa đơn" for c in range(1, ws.max_column + 1)):
            return r
    raise ValueError("Không nhận diện được dòng tiêu đề trong sheet 'Mẫu import' (cần có cột 'Mã hóa đơn').")


def import_hdbh(source_path, template_path, output_path, log=print):
    """Nhập bảng kê vào file mẫu -> lưu output_path. Trả về (số dòng, ngày, danh sách sheet, cột Mã hóa đơn).
    Cột của file mẫu được nhận theo TÊN tiêu đề (không phụ thuộc vị trí): cột nào tool chưa biết thì để trống."""
    if not os.path.isfile(source_path):
        raise FileNotFoundError("Không tìm thấy file Bảng kê.")
    if not os.path.isfile(template_path):
        raise FileNotFoundError(f"Không tìm thấy file mẫu '{HDBH_TEMPLATE_NAME}'. "
                                "Hãy đặt file 1.xlsx cùng thư mục với chương trình hoặc chọn lại file mẫu.")
    ap = lambda p: os.path.abspath(p)
    if ap(source_path) == ap(template_path):
        raise ValueError("File Bảng kê và file mẫu không được là cùng một file.")
    if ap(output_path) in (ap(source_path), ap(template_path)):
        raise ValueError("File kết quả phải có tên/đường dẫn khác file đầu vào và file mẫu.")

    src_wb = load_workbook(source_path, data_only=True, read_only=False)
    try:
        src_ws = src_wb.active
        src_header_row = hdbh_find_header_row(src_ws)
        src_headers = hdbh_build_header_map(src_ws, src_header_row)

        out_wb = load_workbook(template_path)
        try:
            if SHEET_NAME not in out_wb.sheetnames:
                raise ValueError(f"File mẫu không có sheet '{SHEET_NAME}'.")
            out_ws = out_wb[SHEET_NAME]
            tpl_header_row = hdbh_find_template_header(out_ws)
            last_col = out_ws.max_column

            # tiêu đề cột của mẫu: tên đã chuẩn hóa -> số cột
            tpl_cols, tpl_titles = {}, {}
            for c in range(1, last_col + 1):
                raw = out_ws.cell(tpl_header_row, c).value
                k = hdbh_norm(raw)
                if k and k not in tpl_cols:
                    tpl_cols[k] = c
                    tpl_titles[k] = str(raw).replace("*", "").strip()
            key_col = tpl_cols.get(hdbh_norm("Mã hóa đơn"))

            # cảnh báo cột thiếu / cột lạ
            known = {hdbh_norm(h) for h in DEST_HEADERS}
            src_missing = [h for h in DEST_HEADERS
                           if h in SOURCE_ALIASES and not any(hdbh_norm(a) in src_headers for a in SOURCE_ALIASES[h])]
            tpl_missing = [h for h in DEST_HEADERS if hdbh_norm(h) not in tpl_cols]
            tpl_unknown = [tpl_titles[k] for k in tpl_cols if k not in known]
            warn_columns(log, src_missing, tpl_missing, tpl_unknown)

            # Xóa dữ liệu cũ (từ dòng 5, mọi cột của mẫu); giữ nguyên dòng 1-4
            for row in out_ws.iter_rows(min_row=FIRST_DATA_ROW, max_row=out_ws.max_row,
                                        min_col=1, max_col=last_col):
                for cell in row:
                    cell.value = None

            date_col = tpl_cols.get(hdbh_norm("Ngày hóa đơn"))
            rows_written = 0
            today = date.today()
            for src_row in range(src_header_row + 1, src_ws.max_row + 1):
                if not hdbh_is_data_row(src_ws, src_row, src_headers):
                    continue
                dest_row = FIRST_DATA_ROW + rows_written
                if dest_row > out_ws.max_row:
                    copy_row_style(out_ws, FIRST_DATA_ROW, dest_row, last_col)

                vals = {h: hdbh_get_source_value(src_ws, src_row, src_headers, h) for h in DEST_HEADERS}
                amount, discount = vals.get("Thành tiền"), vals.get("Tiền chiết khấu")
                before_discount = None
                if isinstance(amount, (int, float)) and isinstance(discount, (int, float)):
                    before_discount = amount + discount

                out = {h: vals.get(h) for h in DEST_HEADERS}
                out["Ngày hóa đơn"] = today
                out["Hình thức thanh toán"] = "TM/CK"
                out["Tính chất hàng hóa, dịch vụ"] = "Hàng hóa, dịch vụ"
                out["Thành tiền trước CK"] = before_discount
                for h, value in out.items():
                    col = tpl_cols.get(hdbh_norm(h))
                    if col:
                        cell = out_ws.cell(dest_row, col)
                        cell.value = value
                        if col == date_col:
                            cell.number_format = "dd/mm/yyyy"
                rows_written += 1

            if rows_written == 0:
                raise ValueError("Không tìm thấy dòng dữ liệu hàng hóa hợp lệ trong file Bảng kê.")
            if not key_col:
                raise ValueError("Mẫu import không có cột 'Mã hóa đơn' nên không thể tách file theo hóa đơn.")
            out_wb.save(output_path)
            return rows_written, today, list(out_wb.sheetnames), key_col
        finally:
            out_wb.close()
    finally:
        src_wb.close()


# =============================================================================
# BƯỚC 1B: NHẬP BẢNG KÊ GTGT
# =============================================================================
def gtgt_norm(v):
    if v is None:
        return ""
    return " ".join(str(v).replace("\n", " ").replace("*", "").strip().split()).casefold()


def gtgt_find_source_sheet(wb):
    needed = {gtgt_norm(x) for x in ("Mã hóa đơn", "Tên hàng")}
    for ws in wb.worksheets:
        for idx, row in enumerate(ws.iter_rows(min_row=1, max_row=min(ws.max_row or 30, 30), values_only=True), start=1):
            vals = {gtgt_norm(v) for v in row if v is not None}
            if needed.issubset(vals):
                return ws, row, idx
    raise ValueError("Không tìm thấy bảng kê có các cột: Mã hóa đơn, Tên hàng.")


def gtgt_find_target_header(ws):
    for r in (3, 4, 2, 5, 1):
        vals = {gtgt_norm(ws.cell(r, c).value) for c in range(1, ws.max_column + 1)}
        if gtgt_norm("Mã hóa đơn *") in vals:
            return r
    raise ValueError("Không nhận diện được dòng tiêu đề trong sheet 'Mẫu import'.")


def import_gtgt(input_path, template_path, output_path, log=print):
    """Nhập bảng kê vào file mẫu -> lưu output_path.
    Trả về (số dòng, ngày, danh sách sheet, cột Mã hóa đơn)."""
    if not Path(template_path).is_file():
        raise FileNotFoundError(f"Không thấy '{GTGT_TEMPLATE_NAME}'. Hãy đặt file mẫu cùng thư mục với "
                                "chương trình hoặc chọn lại file mẫu.")
    if Path(input_path).resolve() == Path(template_path).resolve():
        raise ValueError("File Bảng kê và file mẫu không được là cùng một file.")

    source_wb = load_workbook(input_path, data_only=True, read_only=True)
    try:
        source_ws, header, header_idx = gtgt_find_source_sheet(source_wb)
        source_cols = {}
        for col, value in enumerate(header, start=1):
            if gtgt_norm(value) and gtgt_norm(value) not in source_cols:
                source_cols[gtgt_norm(value)] = col
        for required in ("Mã hóa đơn", "Tên hàng"):
            if gtgt_norm(required) not in source_cols:
                raise ValueError(f"Bảng kê đang thiếu cột bắt buộc: {required}")

        target_wb = load_workbook(template_path)
        try:
            if SHEET_NAME not in target_wb.sheetnames:
                raise ValueError("File mẫu không có sheet 'Mẫu import'.")
            target_ws = target_wb[SHEET_NAME]
            header_row = gtgt_find_target_header(target_ws)
            target_cols = {
                gtgt_norm(target_ws.cell(header_row, c).value): c
                for c in range(1, target_ws.max_column + 1)
                if gtgt_norm(target_ws.cell(header_row, c).value)
            }
            tpl_titles = {gtgt_norm(target_ws.cell(header_row, c).value): str(target_ws.cell(header_row, c).value)
                          .replace("*", "").strip()
                          for c in range(1, target_ws.max_column + 1)
                          if gtgt_norm(target_ws.cell(header_row, c).value)}

            # Cảnh báo cột thiếu / cột lạ (không dừng): trường tương ứng để trống
            known_targets = {gtgt_norm(t) for t in COLUMN_MAP.values()} | {
                gtgt_norm(t) for t in FIXED_VALUES} | {gtgt_norm("Ngày hóa đơn"), gtgt_norm("Thành tiền trước CK")}
            src_missing = [s_ for s_ in COLUMN_MAP if gtgt_norm(s_) not in source_cols]
            tpl_missing = [t.replace(" *", "").replace("*", "") for t in
                           list(COLUMN_MAP.values()) + list(FIXED_VALUES) + ["Ngày hóa đơn", "Thành tiền trước CK"]
                           if gtgt_norm(t) not in target_cols]
            tpl_unknown = [tpl_titles[k] for k in target_cols if k not in known_targets]
            warn_columns(log, src_missing, tpl_missing, tpl_unknown)

            # Xóa dữ liệu cũ từ dòng 5, giữ nguyên toàn bộ 4 dòng đầu.
            for row in target_ws.iter_rows(min_row=FIRST_DATA_ROW, max_row=max(target_ws.max_row, FIRST_DATA_ROW),
                                           max_col=target_ws.max_column):
                for cell in row:
                    cell.value = None

            invoice_col = source_cols[gtgt_norm("Mã hóa đơn")]
            today = date.today()
            count = 0
            # Bỏ qua tiêu đề/tên bảng nằm phía trên và cả dòng tiêu đề cột
            for source_row in source_ws.iter_rows(min_row=header_idx + 1, values_only=True):
                if not source_row or invoice_col - 1 >= len(source_row):
                    continue
                invoice = source_row[invoice_col - 1]
                if invoice in (None, "") or gtgt_norm(invoice) == gtgt_norm("Mã hóa đơn"):
                    continue

                values = {}
                for source_name, target_name in COLUMN_MAP.items():
                    col = source_cols.get(gtgt_norm(source_name))
                    values[target_name] = source_row[col - 1] if col and col - 1 < len(source_row) else None

                amount = values.get("Thành tiền")
                discount = values.get("Tiền chiết khấu")
                if isinstance(amount, (int, float)) and isinstance(discount, (int, float)):
                    values["Thành tiền trước CK"] = amount + discount
                elif isinstance(amount, (int, float)):
                    values["Thành tiền trước CK"] = amount
                else:
                    values["Thành tiền trước CK"] = None

                values["Ngày hóa đơn"] = today
                values.update(FIXED_VALUES)

                out_row = FIRST_DATA_ROW + count
                for target_name, value in values.items():
                    col = target_cols.get(gtgt_norm(target_name))
                    if col:
                        target_ws.cell(out_row, col).value = value
                count += 1

            if count == 0:
                raise ValueError("Không tìm thấy dòng dữ liệu hợp lệ trong file Bảng kê.")
            target_wb.save(output_path)
            if gtgt_norm(INVOICE_HEADER) not in target_cols:
                raise ValueError("Mẫu import không có cột 'Mã hóa đơn' nên không thể tách file theo hóa đơn.")
            return count, today, list(target_wb.sheetnames), target_cols[gtgt_norm(INVOICE_HEADER)]
        finally:
            target_wb.close()
    finally:
        source_wb.close()


# =============================================================================
# BƯỚC 2: TÁCH FILE (dưới 1000 dòng, giữ dòng 1-4, không cắt đôi hóa đơn)
# =============================================================================
def plan_parts(keys, first_data_row, last_row, capacity):
    parts, warnings, start = [], [], first_data_row
    while start <= last_row:
        end = min(start + capacity - 1, last_row)
        while end >= start and end < last_row and keys[end] == keys[end + 1]:
            end -= 1
        if end < start:  # một hóa đơn dài hơn sức chứa -> giữ nguyên trong 1 file riêng
            end = start
            while end < last_row and keys[end] == keys[end + 1]:
                end += 1
            warnings.append(f"Hóa đơn {keys[start]} có {end - start + 1} dòng, vượt giới hạn "
                            f"{capacity} dòng dữ liệu -> giữ nguyên trong 1 file riêng.")
        parts.append((start, end))
        start = end + 1
    return parts, warnings


def split_file(src, out_dir, stem, key_col=1, max_rows=MAX_ROWS_PER_FILE, log=print, progress=None):
    """Tách file Excel đã nhập. progress(done, total, text)."""
    src, out_dir = Path(src), Path(out_dir)
    prog = progress or (lambda *a: None)
    capacity = max_rows - KEEP_TOP_ROWS
    if capacity < 1:
        raise ValueError("Số dòng tối đa phải lớn hơn 4.")

    wb = load_workbook(src)
    ws = wb[SHEET_NAME]
    last = ws.max_row
    while last > KEEP_TOP_ROWS and all(c.value is None for c in ws[last]):
        last -= 1
    first = KEEP_TOP_ROWS + 1

    keys, cur = {}, None
    for r in range(first, last + 1):
        v = ws.cell(r, key_col).value
        if v not in (None, ""):
            cur = str(v).strip()
        keys[r] = cur if cur is not None else f"__dong_{r}"

    seen, prev = set(), object()
    for r in range(first, last + 1):
        if keys[r] != prev:
            if keys[r] in seen:
                log(f"! Cảnh báo: hóa đơn {keys[r]} xuất hiện ở nhiều cụm dòng không liên tiếp "
                    f"(gặp lại ở dòng {r}); chỉ đảm bảo các dòng LIÊN TIẾP không bị tách.")
            seen.add(keys[r])
            prev = keys[r]

    parts, warnings = plan_parts(keys, first, last, capacity)
    out_dir.mkdir(parents=True, exist_ok=True)
    log(f"Tách {last - first + 1} dòng dữ liệu ({len(seen)} hóa đơn) thành {len(parts)} file.")
    for w in warnings:
        log("! " + w)

    outputs, total = [], len(parts)
    for i, (s, e) in enumerate(parts, 1):
        prog(i - 1, total, f"Đang ghi file {i}/{total}...")
        w = load_workbook(src)  # nạp lại để giữ nguyên mọi sheet
        t = w[SHEET_NAME]
        if t.max_row > e:
            t.delete_rows(e + 1, t.max_row - e)
        if s > first:
            t.delete_rows(first, s - first)
        n_rows = KEEP_TOP_ROWS + (e - s + 1)
        for k in [k for k in t.row_dimensions if k > n_rows]:
            del t.row_dimensions[k]
        out = out_dir / f"{stem}_phan_{i}.xlsx"
        w.save(out)
        w.close()
        outputs.append(out)
        n_inv = len({keys[r] for r in range(s, e + 1)})
        log(f"{out.name}: {n_rows} dòng (gồm {KEEP_TOP_ROWS} dòng đầu) | {n_inv} hóa đơn | dòng nguồn {s}-{e}")
        prog(i, total, f"Đã ghi {i}/{total} file")
    wb.close()
    return outputs


# =============================================================================
# CHẾ ĐỘ (HDBH / GTGT) VÀ QUY TRÌNH GỘP: NHẬP -> TÁCH
# =============================================================================
PROFILES = {
    "hdbh": dict(
        tab="  HÓA ĐƠN BÁN HÀNG (HDBH)  ",
        heading="Hóa đơn bán hàng (HDBH)",
        src_label="1. FILE BẢNG KÊ HDBH (ĐẦU VÀO)",
        src_title="Chọn file Bảng kê HDBH (đầu vào)",
        tpl_label="2. FILE MẪU IMPORT HDBH",
        tpl_title="Chọn file mẫu 1.xlsx",
        tpl_name=HDBH_TEMPLATE_NAME,
        tpl_missing="Vui lòng chọn file 1.xlsx.",
        importer=import_hdbh,
        stem=lambda src: Path(src).stem + "_da_nhap",
    ),
    "gtgt": dict(
        tab="  HÓA ĐƠN GIÁ TRỊ GIA TĂNG (GTGT)  ",
        heading="Hóa đơn giá trị gia tăng (GTGT)",
        src_label="1. FILE BẢNG KÊ GTGT (ĐẦU VÀO)",
        src_title="Chọn file Bảng kê GTGT (đầu vào)",
        tpl_label="2. FILE MẪU IMPORT GTGT",
        tpl_title="Chọn File mẫu GTGT.xlsx",
        tpl_name=GTGT_TEMPLATE_NAME,
        tpl_missing="Vui lòng chọn File mẫu GTGT.xlsx.",
        importer=import_gtgt,
        stem=lambda src: f"File_Mau_GTGT_da_nhap_{date.today():%d-%m-%Y}",
    ),
}


def run_pipeline(mode, source, template, out_dir, max_rows=MAX_ROWS_PER_FILE, keep_full=False,
                 log=print, progress=None):
    if load_workbook is None:
        raise RuntimeError("Thiếu thư viện openpyxl. Cài bằng lệnh: pip install openpyxl")
    prof = PROFILES[mode]
    prog = progress or (lambda *a: None)
    source, out_dir = Path(source), Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    stem = prof["stem"](source)

    tmp_dir = None
    if keep_full:
        full_path = out_dir / f"{stem}.xlsx"
    else:
        tmp_dir = Path(tempfile.mkdtemp(prefix="hddt_"))
        full_path = tmp_dir / f"{stem}.xlsx"
    try:
        log(f"[{prof['heading']}] BƯỚC 1/2: Nhập bảng kê vào file mẫu...")
        prog(0, 1, "Bước 1/2: đang nhập bảng kê vào file mẫu...")
        n, today, sheets, key_col = prof["importer"](str(source), str(template), str(full_path), log=log)
        log(f"Đã nhập {n:,} dòng | Ngày hóa đơn: {today:%d/%m/%Y} | Giữ nguyên các sheet: {', '.join(sheets)}")
        if keep_full:
            log(f"Đã lưu file đầy đủ (chưa tách): {full_path.name}")

        log("BƯỚC 2/2: Tách file...")
        files = split_file(full_path, out_dir, stem, key_col=key_col, max_rows=max_rows, log=log,
                           progress=lambda d, t, m: prog(d, t, "Bước 2/2: " + m))
        return n, files, (full_path if keep_full else None)
    finally:
        if tmp_dir:
            shutil.rmtree(tmp_dir, ignore_errors=True)


def open_folder(path):
    try:
        if sys.platform.startswith("win"):
            os.startfile(path)  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", str(path)])
        else:
            subprocess.Popen(["xdg-open", str(path)])
    except Exception:
        pass


# =============================================================================
# GIAO DIỆN: 1 cửa sổ chính, 2 tab (HDBH / GTGT), mỗi tab độc lập
# =============================================================================
def build_gui(parent):
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    from modules.ui_common import BG, FG, ACCENT, NOTE_BG, FONT, MONO, BORDER, PRIMARY
    from modules.gui_helpers import NB_PAD, NOTE_IMPORT, PAD_X, file_field, note

    root = parent.winfo_toplevel()

    tk.Label(parent, text="Chọn loại hóa đơn ở tab bên dưới → nhập bảng kê vào mẫu import → tách thành các file dưới 1000 dòng.",
             bg=BG, fg=FG, font=(FONT, 10)).pack(anchor="w", padx=18, pady=(8, 0))

    nb = ttk.Notebook(parent)
    nb.pack(fill="both", expand=True, padx=NB_PAD, pady=(6, 8))

    def build_panel(mode):
        prof = PROFILES[mode]
        frame = tk.Frame(nb, bg=BG)
        nb.add(frame, text=prof["tab"])
        wrap = tk.Frame(frame, bg=BG)
        wrap.pack(fill="both", expand=True, padx=PAD_X, pady=10)

        default_tpl = app_dir() / prof["tpl_name"]
        src_var = tk.StringVar()
        tpl_var = tk.StringVar(value=str(default_tpl) if default_tpl.is_file() else "")
        out_var = tk.StringVar()
        max_var = tk.StringVar(value=str(MAX_ROWS_PER_FILE))
        full_var = tk.BooleanVar(value=False)
        status_var = tk.StringVar(value="Sẵn sàng. Chọn file Bảng kê để bắt đầu.")
        msgq = queue.Queue()
        state = {"running": False, "last_dir": None}

        def field(label, var, cmd):
            file_field(wrap, label, var, cmd)

        def pick_src():
            p = filedialog.askopenfilename(title=prof["src_title"],
                                           filetypes=[("Excel", "*.xlsx *.xlsm"), ("Tất cả file", "*.*")])
            if p:
                src_var.set(p)
                if not out_var.get().strip():
                    out_var.set(str(Path(p).with_name(Path(p).stem + "_tach")))

        def pick_tpl():
            p = filedialog.askopenfilename(title=prof["tpl_title"],
                                           filetypes=[("Excel", "*.xlsx *.xlsm"), ("Tất cả file", "*.*")])
            if p:
                tpl_var.set(p)

        def pick_out():
            init = out_var.get().strip() or (str(Path(src_var.get()).parent) if src_var.get() else "")
            d = filedialog.askdirectory(title="Chọn thư mục lưu kết quả",
                                        initialdir=init if init and Path(init).exists() else None)
            if d:
                out_var.set(d)

        tk.Label(wrap, text=prof["heading"].upper(), bg=BG, fg=ACCENT, font=(FONT, 13, "bold")).pack(anchor="w")
        field(prof["src_label"], src_var, pick_src)
        field(prof["tpl_label"], tpl_var, pick_tpl)
        field("3. THƯ MỤC LƯU KẾT QUẢ (ĐẦU RA)", out_var, pick_out)

        opt = tk.Frame(wrap, bg=BG)
        opt.pack(fill="x", pady=(12, 0))
        tk.Label(opt, text="Số dòng tối đa / file:", bg=BG, fg=FG, font=(FONT, 10)).pack(side="left")
        tk.Spinbox(opt, from_=10, to=100000, textvariable=max_var, width=7, font=(FONT, 10)).pack(
            side="left", padx=(6, 18))
        tk.Checkbutton(opt, text="Lưu thêm 1 file đầy đủ (chưa tách)", variable=full_var, bg=BG, fg=FG,
                       activebackground=BG, font=(FONT, 10)).pack(side="left")

        note(wrap, NOTE_IMPORT, pady=(12, 10))

        pbar = ttk.Progressbar(wrap, mode="determinate", maximum=100)
        pbar.pack(fill="x", pady=(2, 4))
        tk.Label(wrap, textvariable=status_var, bg=BG, fg=FG, font=(FONT, 10), anchor="w").pack(fill="x")

        log_box = tk.Text(wrap, height=8, font=("Consolas" if sys.platform.startswith("win") else "TkFixedFont", 9),
                          relief="flat", bd=0, highlightthickness=1, highlightbackground=BORDER, highlightcolor=PRIMARY, state="disabled", wrap="none", bg="white")

        btns = tk.Frame(wrap, bg=BG)
        btns.pack(fill="x", side="bottom", pady=(0, 2))
        ttk.Button(btns, text="Thoát", style="Std.TButton", command=root.destroy).pack(side="right")
        btn_open = ttk.Button(btns, text="Mở thư mục kết quả", style="Std.TButton", state="disabled",
                              command=lambda: open_folder(state["last_dir"]))
        btn_open.pack(side="right", padx=(0, 8))
        btn_start = ttk.Button(btns, text="BẮT ĐẦU NHẬP VÀ TÁCH", style="Start.TButton")
        btn_start.pack(side="right", padx=(0, 8))

        log_box.pack(fill="both", expand=True, pady=(8, 8))

        def append_log(text):
            log_box.configure(state="normal")
            log_box.insert("end", text + "\n")
            log_box.see("end")
            log_box.configure(state="disabled")

        def set_running(flag):
            state["running"] = flag
            btn_start.configure(state="disabled" if flag else "normal")

        def poll():
            try:
                while True:
                    kind, a = msgq.get_nowait()
                    if kind == "log":
                        append_log(a)
                    elif kind == "progress":
                        done, total, msg = a
                        pbar["value"] = 10 + (done / total * 90 if total else 0)
                        status_var.set(msg)
                    elif kind == "done":
                        n, files, full = a
                        set_running(False)
                        pbar["value"] = 100
                        status_var.set(f"Hoàn tất: nhập {n:,} dòng, tách thành {len(files)} file.")
                        state["last_dir"] = str(Path(files[0]).parent)
                        btn_open.configure(state="normal")
                        messagebox.showinfo(
                            "Hoàn tất",
                            f"Đã nhập {n:,} dòng và tách thành {len(files)} file.\n\nNơi lưu:\n{state['last_dir']}")
                    elif kind == "error":
                        set_running(False)
                        pbar["value"] = 0
                        status_var.set("Có lỗi xảy ra.")
                        append_log("LỖI: " + a)
                        messagebox.showerror("Không thể xử lý", a)
            except queue.Empty:
                pass
            root.after(100, poll)

        def start():
            if state["running"]:
                return
            src, tpl, out = (v.get().strip().strip('"') for v in (src_var, tpl_var, out_var))
            if not src:
                messagebox.showwarning("Thiếu file", "Vui lòng chọn file Bảng kê.")
                return
            if not tpl:
                messagebox.showwarning("Thiếu file mẫu", prof["tpl_missing"])
                return
            if not out:
                messagebox.showwarning("Thiếu nơi lưu", "Vui lòng chọn thư mục lưu kết quả.")
                return
            try:
                max_rows = int(max_var.get())
                if max_rows <= KEEP_TOP_ROWS:
                    raise ValueError
            except ValueError:
                messagebox.showwarning("Sai tùy chọn", f"Số dòng tối đa phải là số lớn hơn {KEEP_TOP_ROWS}.")
                return
            if load_workbook is None:
                messagebox.showerror("Thiếu thư viện", "Chưa cài openpyxl.\nChạy lệnh: pip install openpyxl")
                return
            stem = prof["stem"](src)
            existing = list(Path(out).glob(f"{stem}*.xlsx")) if Path(out).exists() else []
            if existing and not messagebox.askyesno(
                    "Ghi đè?", f"Thư mục kết quả đã có {len(existing)} file dạng '{stem}*.xlsx'.\n"
                               "Ghi đè các file này?"):
                return

            log_box.configure(state="normal")
            log_box.delete("1.0", "end")
            log_box.configure(state="disabled")
            btn_open.configure(state="disabled")
            set_running(True)
            pbar["value"] = 5
            status_var.set("Đang xử lý... Vui lòng chờ.")

            def worker():
                try:
                    res = run_pipeline(
                        mode, src, tpl, out, max_rows=max_rows, keep_full=full_var.get(),
                        log=lambda m: msgq.put(("log", m)),
                        progress=lambda d, t, m: msgq.put(("progress", (d, t, m))))
                    msgq.put(("done", res))
                except PermissionError:
                    msgq.put(("error", "Không ghi được file. Hãy đóng các file Excel đang mở trong thư mục "
                                       "kết quả (hoặc chọn thư mục khác) rồi thử lại."))
                except Exception as ex:
                    msgq.put(("error", str(ex) if isinstance(ex, (ValueError, FileNotFoundError))
                              else f"{ex}\n\nChi tiết:\n{traceback.format_exc()}"))

            threading.Thread(target=worker, daemon=True).start()

        btn_start.configure(command=start)
        root.after(100, poll)

    build_panel("hdbh")
    build_panel("gtgt")
