# -*- coding: utf-8 -*-
"""Lõi xử lý: Thay thế hàng loạt HDBH về 0 (không có giao diện; giao diện nằm trong zero_tool_gui.py)."""
import re
import zipfile
from datetime import date
from pathlib import Path


from . import hddt_core as t1   # dùng lại: sửa XML file mẫu, tách theo hóa đơn, hằng số

APP_TITLE = "THAY THẾ HÀNG LOẠT HDBH VỀ 0 by Em Cường"
load_workbook = t1.load_workbook
TEMPLATE_NAMES = ["Mau Thay The HDBH.xlsx", "Mau_Thay_The_HDBH.xlsx", "Mau Thay The.xlsx", "Mau_Thay_The.xlsx"]

# ----------------------------------------------------------------------------- Bảng kê
SRC_ALIASES = dict(t1.SRC_ALIASES)
SRC_ALIASES["tax_red"] = ["Số tiền giảm thuế", "Tiền giảm thuế"]
REQUIRED = {"invoice": "Mã hóa đơn", "prod_name": "Tên hàng"}      # cột khác thiếu -> chỉ cảnh báo
ZERO_KEYS = ["qty", "amount", "disc_rate", "disc", "vat_rate", "vat_amt", "tax_red", "total"]


def read_bang_ke(path, log):
    wb = load_workbook(path, data_only=True)
    ws, hr = t1.find_header(wb)
    names = {}
    for c in ws[hr]:
        k = t1.norm(c.value)
        if k and k not in names:
            names[k] = c.column
    cols = {}
    for key, aliases in SRC_ALIASES.items():
        for a in aliases:
            if t1.norm(a) in names:
                cols[key] = names[t1.norm(a)]
                break
    missing = [v for k, v in REQUIRED.items() if k not in cols]
    if missing:
        raise ValueError("Bảng kê đang thiếu cột bắt buộc: " + ", ".join(missing))
    absent = [SRC_ALIASES[k][0] for k in SRC_ALIASES if k not in cols]
    if absent:
        log("! Cảnh báo: Bảng kê KHÔNG có cột: " + ", ".join(absent) + " -> để trống các trường này.")
    records, no_code = [], 0
    for r in range(hr + 1, ws.max_row + 1):
        rec = {k: (ws.cell(r, cols[k]).value if k in cols else None) for k in SRC_ALIASES}
        empty = lambda v: v in (None, "")
        if empty(rec["invoice"]) and empty(rec["series"]) and empty(rec["number"]):
            continue                      # dòng trống / dòng tổng cộng
        # hóa đơn chưa có Mã hóa đơn: nhận diện theo Ký hiệu + Số hóa đơn
        rec["group"] = rec["invoice"] if not empty(rec["invoice"]) else f"{rec['series']}|{rec['number']}"
        if empty(rec["invoice"]):
            no_code += 1
        rec["row"] = r
        records.append(rec)
    if not records:
        raise ValueError("Không tìm thấy dòng dữ liệu nào trong Bảng kê.")
    if no_code:
        log(f"Lưu ý: {no_code:,} dòng không có Mã hóa đơn - vẫn được nhập (cột Mã hóa đơn để trống), "
            "nhóm theo Ký hiệu + Số hóa đơn để không bị cắt đôi khi tách file.")
    seen, prev, split_inv = set(), object(), set()
    for rec in records:
        if rec["group"] != prev:
            if rec["group"] in seen:
                split_inv.add(rec["group"])
            seen.add(rec["group"])
            prev = rec["group"]
    if split_inv:
        log(f"! Cảnh báo: {len(split_inv)} hóa đơn nằm ở nhiều cụm dòng không liên tiếp "
            "(tool chỉ đảm bảo các dòng liên tiếp không bị tách).")
    wb.close()
    return ws.title, cols, records


def save_processed(src_path, ws_title, cols, records, out_path):
    """Lưu Bảng kê đã xử lý: giữ tất cả các cột, các cột trong ZERO_KEYS = 0, Đơn giá giữ nguyên."""
    wb = load_workbook(src_path)
    ws = wb[ws_title]
    for rec in records:
        for k in ZERO_KEYS:
            if k in cols:
                ws.cell(rec["row"], cols[k]).value = 0
    wb.save(out_path)
    wb.close()


# ----------------------------------------------------------------------------- File mẫu
# khóa -> các tiêu đề chấp nhận (so khớp không phân biệt hoa/thường, dấu *, khoảng trắng)
TPL_ALIASES = {
    "invoice": ["Mã hóa đơn"], "series": ["Ký hiệu hóa đơn gốc"], "number": ["Số hóa đơn gốc"],
    "channel": ["Kênh bán"],
    "reason": ["Lý do thay thế"], "reason_type": ["Loại lý do thay thế"], "date": ["Ngày hóa đơn"],
    "cus_code": ["Mã khách hàng"], "tax_code": ["Mã số thuế"], "cus_name": ["Tên khách hàng"],
    "buyer": ["Họ tên người mua"], "cccd": ["Số CCCD"], "address": ["Địa chỉ"], "phone": ["Điện thoại"],
    "email": ["Email nhận HĐ"], "payment": ["Hình thức thanh toán"], "bank": ["Tên ngân hàng"],
    "prod_code": ["Mã hàng"], "prod_type": ["Tính chất hàng hóa, dịch vụ"], "prod_name": ["Tên hàng hóa, dịch vụ"],
    "unit": ["Đơn vị tính"], "qty": ["Số lượng"], "price": ["Đơn giá"],
    "amount_before": ["Thành tiền trước CK"], "disc_rate": ["Chiết khấu (%)"], "disc": ["Tiền chiết khấu"],
    "amount": ["Thành tiền"], "tax_red": ["Tiền giảm thuế", "Số tiền giảm thuế"], "total": ["Tổng tiền"],
}
TPL_REQUIRED = ["invoice"]                      # cột khác thiếu trong mẫu -> chỉ cảnh báo
TPL_REQUIRED_NAMES = {"invoice": "Mã hóa đơn", "series": "Ký hiệu hóa đơn gốc", "number": "Số hóa đơn gốc",
                      "reason": "Lý do thay thế", "reason_type": "Loại lý do thay thế",
                      "prod_name": "Tên hàng hóa, dịch vụ"}
# cột để trống (nếu có trong mẫu thì được làm sạch)
TPL_BLANK = ["Nhóm ngành nghề", "Thuế TTĐB (%)", "Loại Thuế TTĐB", "Tiền thuế TTĐB"]


def read_template_layout(tpl_path, log=None):
    wb = load_workbook(tpl_path, read_only=True)
    try:
        if t1.TEMPLATE_SHEET not in wb.sheetnames:
            raise ValueError(f"File mẫu không có sheet '{t1.TEMPLATE_SHEET}'.")
        ws = wb[t1.TEMPLATE_SHEET]
        rows = list(ws.iter_rows(min_row=1, max_row=8, values_only=True))
        header_row, names = None, {}
        for r, row in enumerate(rows, 1):
            m = {t1.norm(v): i + 1 for i, v in enumerate(row) if v is not None}
            if t1.norm("Mã hóa đơn") in m and t1.norm("Ký hiệu hóa đơn gốc") in m:
                header_row, names = r, m
                orig_titles = {t1.norm(v): str(v).replace("*", "").strip() for v in row if v is not None}
                break
        if header_row is None:
            raise ValueError("Không nhận diện được dòng tiêu đề trong sheet 'Mẫu import' của file mẫu "
                             "(cần có 'Mã hóa đơn' và 'Ký hiệu hóa đơn gốc'). Bạn đã chọn đúng file "
                             "Mau Thay The HDBH chưa?")
        nxt = rows[header_row] if header_row < len(rows) else ()
        first_data = header_row + 2 if nxt and nxt[0] == "invoice_code" else header_row + 1
    finally:
        wb.close()
    cols = {}
    for key, aliases in TPL_ALIASES.items():
        for a in aliases:
            if t1.norm(a) in names:
                cols[key] = t1.col_letter(names[t1.norm(a)])
                break
    miss = [TPL_REQUIRED_NAMES[k] for k in TPL_REQUIRED if k not in cols]
    if miss:
        raise ValueError("File mẫu thiếu cột: " + ", ".join(miss))
    if log:      # cột thiếu / cột lạ chỉ cảnh báo, không dừng
        absent = [TPL_ALIASES[k][0] for k in TPL_ALIASES if k not in cols]
        if absent:
            log("! Cảnh báo: File mẫu KHÔNG có cột: " + ", ".join(absent) + " -> bỏ qua dữ liệu cột này.")
        known = {t1.norm(a) for al in TPL_ALIASES.values() for a in al} | {t1.norm(t) for t in TPL_BLANK}
        unknown = [orig_titles[k] for k in names if k not in known]
        if unknown:
            log("! Cảnh báo: File mẫu có cột tool CHƯA hỗ trợ: " + ", ".join(unknown) + " -> để trống.")
    blank_cols = [t1.col_letter(names[t1.norm(t)]) for t in TPL_BLANK if t1.norm(t) in names]
    return cols, first_data, blank_cols


def write_template(tpl_path, out_path, records, reason, today, log):
    cols, first_data, blank_cols = read_template_layout(tpl_path)
    serial = (today - date(1899, 12, 30)).days
    values = {}

    def put(key, r, v):
        if key in cols and v is not None and v != "":
            values[(cols[key], r)] = v

    for i, rec in enumerate(records):
        r = first_data + i
        put("invoice", r, rec["invoice"]); put("series", r, rec["series"]); put("number", r, rec["number"])
        put("channel", r, rec.get("channel"))
        put("reason", r, reason); put("reason_type", r, t1.REASON_TYPE); put("date", r, serial)
        for k in ("cus_code", "tax_code", "cus_name", "buyer", "cccd", "address", "phone", "email", "bank",
                  "prod_code", "prod_name", "unit", "price"):
            put(k, r, rec.get(k))
        put("payment", r, t1.PAYMENT); put("prod_type", r, t1.PRODUCT_TYPE)
        for k in ("qty", "amount_before", "disc_rate", "disc", "amount", "tax_red", "total"):
            put(k, r, 0)
    with zipfile.ZipFile(tpl_path) as zin:
        part = t1.find_sheet_part(zin, t1.TEMPLATE_SHEET)
        xml = zin.read(part).decode("utf-8")
        bom = "\ufeff" if xml.startswith("\ufeff") else ""
        new_xml = bom + t1.patch_sheet(xml.lstrip("\ufeff"), values, set(blank_cols), first_data)
        with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for it in zin.infolist():
                data = zin.read(it.filename)
                if it.filename == part:
                    data = new_xml.encode("utf-8")
                zout.writestr(it, data, compress_type=zipfile.ZIP_DEFLATED)
    last = first_data + len(records) - 1
    skipped = [TPL_ALIASES[k][0] for k in ("qty", "amount_before", "disc_rate", "disc", "amount", "tax_red", "total",
                                           "price", "unit", "prod_code") if k not in cols]
    if skipped:
        log("  (Mẫu không có cột: " + ", ".join(skipped) + " - bỏ qua)")
    return first_data, last


# ----------------------------------------------------------------------------- Quy trình
def split_by_group(records, capacity, log):
    """Chia thành các phần <= capacity dòng, không cắt đôi một hóa đơn (nhóm theo rec['group'])."""
    groups = []
    for rec in records:
        if groups and groups[-1][0] == rec["group"]:
            groups[-1][1].append(rec)
        else:
            groups.append((rec["group"], [rec]))
    parts, cur = [], []
    for inv, g in groups:
        if len(g) > capacity:
            log(f"! Hóa đơn {inv} có {len(g)} dòng, vượt {capacity} dòng - giữ nguyên trong 1 file riêng.")
            if cur:
                parts.append(cur); cur = []
            parts.append(list(g))
            continue
        if len(cur) + len(g) > capacity:
            parts.append(cur); cur = []
        cur.extend(g)
    if cur:
        parts.append(cur)
    return parts


def run_pipeline_hdbh(source, template, out_dir, reason="", save_bk=True, log=print, progress=None):
    if load_workbook is None:
        raise RuntimeError("Thiếu thư viện openpyxl. Cài bằng lệnh: pip install openpyxl")
    prog = progress or (lambda *a: None)
    source, template, out_dir = Path(source), Path(template), Path(out_dir)
    if not source.is_file():
        raise FileNotFoundError("Không tìm thấy file Bảng kê HDBH.")
    if not template.is_file():
        raise FileNotFoundError("Không tìm thấy file mẫu 'Mau Thay The HDBH'. Hãy đặt file cùng thư mục với "
                                "chương trình hoặc chọn lại.")
    if source.resolve() == template.resolve():
        raise ValueError("File Bảng kê và file mẫu không được là cùng một file.")
    out_dir.mkdir(parents=True, exist_ok=True)
    today = date.today()
    out_tpl = out_dir / f"Mau_Thay_The_HDBH_da_nhap_{today:%d-%m-%Y}.xlsx"
    out_bk = out_dir / f"{source.stem}_da_xu_ly.xlsx"
    for p in (out_tpl, out_bk):
        if p.resolve() in (source.resolve(), template.resolve()):
            raise ValueError("Thư mục kết quả không được trùng thư mục chứa file đầu vào có cùng tên file kết quả.")

    log("BƯỚC 1/3: Xử lý Bảng kê HDBH - đưa Số lượng, Thành tiền, Chiết khấu, Thuế, Giảm thuế, Tổng tiền về 0 "
        "(giữ Đơn giá)...")
    prog(1, 5, "Bước 1/3: đang đọc và xử lý Bảng kê...")
    title, cols, records = read_bang_ke(source, log)
    log(f"Đã xử lý {len(records):,} dòng, {len({r['group'] for r in records}):,} hóa đơn.")
    absent = [SRC_ALIASES[k][0] for k in ZERO_KEYS if k not in cols]
    if absent:
        log("  (Bảng kê không có cột: " + ", ".join(absent) + " - bỏ qua)")
    if save_bk:
        prog(2, 5, "Đang lưu Bảng kê đã xử lý...")
        save_processed(source, title, cols, records, out_bk)
        log(f"Đã lưu Bảng kê đã xử lý: {out_bk.name}")

    log("BƯỚC 2/3: Copy sang file mẫu Mau Thay The HDBH...")
    prog(3, 5, "Bước 2/3: đang ghi vào file mẫu...")
    _, first_data, _ = read_template_layout(template, log)
    capacity = t1.MAX_ROWS_WARN - first_data + 1
    parts = split_by_group(records, capacity, log)
    if len(parts) > 1:
        log(f"BƯỚC 3/3: Dữ liệu {len(records):,} dòng > {t1.MAX_ROWS_WARN}: tách thành {len(parts)} file "
            f"(mỗi file tối đa {t1.MAX_ROWS_WARN} dòng gồm {first_data - 1} dòng đầu, không cắt đôi hóa đơn).")
    else:
        log("BƯỚC 3/3: Dữ liệu dưới 1000 dòng - không cần tách file.")
    prog(4, 5, "Đang ghi file kết quả...")
    outs = []
    for i, part in enumerate(parts, 1):
        out_i = out_tpl if len(parts) == 1 else out_dir / f"Mau_Thay_The_HDBH_da_nhap_{today:%d-%m-%Y}_phan_{i}.xlsx"
        first, last = write_template(template, out_i, part, reason.strip(), today, log if i == 1 else (lambda m: None))
        log(f"  {out_i.name}: {len(part):,} dòng (dòng {first}-{last}) | {len({r['group'] for r in part})} hóa đơn")
        outs.append(out_i)
    log(f"Ngày hóa đơn: {today:%d/%m/%Y} | Lý do: {reason.strip() or '(để trống)'}")
    prog(5, 5, "Hoàn tất.")
    return len(records), outs[0], (out_bk if save_bk else None), len(outs)
