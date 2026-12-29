#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
CÔNG CỤ NHẬP HÓA ĐƠN THAY THẾ  -  by Em Cường

Đưa file "Bảng kê" vào, tool tự:
  BƯỚC 1 - Xử lý Bảng kê: đặt "Thuế suất" mặc định cho toàn bộ hàng hóa, tính lại
           "Tiền thuế GTGT" và "Tổng tiền":
              0 / KCT / KKKNT  -> Tiền thuế GTGT = 0
              5 / 8 / 10       -> Tiền thuế GTGT = (Thành tiền - Tiền chiết khấu) / 100 * Thuế suất
              Tổng tiền        = Thành tiền - Tiền chiết khấu + Tiền thuế GTGT
  BƯỚC 2 - Copy sang file "Mau Thay The" (sheet "Mẫu import"):
              Ngày hóa đơn = hôm nay | Hình thức thanh toán = "TM/CK"
              Tính chất hàng hóa, dịch vụ = "Hàng hóa, dịch vụ"
              Loại lý do thay thế = "13 - Điều chỉnh/thay thế cho hóa đơn do sai sót"
              Lý do thay thế = nội dung nhập trên giao diện
              Thành tiền trước CK = Thành tiền | Thành tiền = Thành tiền - Tiền chiết khấu
              Thuế TTĐB (%), Loại Thuế TTĐB, Tiền thuế TTĐB để trống
  File mẫu được sửa trực tiếp nên các danh sách chọn, ghi chú và sheet khác giữ nguyên.

Chạy:
  python Cong_cu_nhap_hoa_don_thay_the.py                        -> mở giao diện
  python Cong_cu_nhap_hoa_don_thay_the.py bangke.xlsx [mau.xlsx] [thu_muc_ra] [--vat 8] [--reason "Sai thông tin"]

Yêu cầu: Python 3.10+ và openpyxl  (pip install openpyxl)
"""
import os
import queue
import re
import subprocess
import sys
import threading
import traceback
import warnings
import zipfile
from datetime import date
from decimal import Decimal
from pathlib import Path
from xml.sax.saxutils import escape, unescape

try:
    from openpyxl import load_workbook
except ImportError:
    load_workbook = None

warnings.filterwarnings("ignore")

APP_TITLE = "Công cụ nhập hóa đơn thay thế by Em Cường"
TEMPLATE_NAMES = ["Mau Thay The.xlsx", "Mau_Thay_The.xlsx"]
TEMPLATE_SHEET = "Mẫu import"
VAT_CHOICES = ["0", "5", "8", "10", "KCT", "KKKNT"]
DEFAULT_VAT = "8"
REASON_TYPE = "13 - Điều chỉnh/thay thế cho hóa đơn do sai sót"
PAYMENT = "TM/CK"
PRODUCT_TYPE = "Hàng hóa, dịch vụ"
MAX_ROWS_WARN = 999       # hệ thống import nhận dưới 1000 dòng (gồm 4 dòng đầu của mẫu)

# Thuế suất trên Bảng kê -> giá trị trong danh sách chọn "% VAT" của file mẫu
VAT_LABEL = {"0": "0%", "5": "5%", "8": "8%", "10": "10%",
             "KCT": "Không chịu thuế", "KKKNT": "Không kê khai tính nộp thuế"}


def app_dir():
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def norm(v):
    if v is None:
        return ""
    return " ".join(str(v).replace("\n", " ").replace("*", "").strip().split()).casefold()


def col_letter(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def col_index(letters):
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n


def dec(x):
    if x in (None, ""):
        return Decimal(0)
    return Decimal(str(x))


def num(d):
    return int(d) if d == d.to_integral() else float(d)


# =============================================================================
# ĐỌC BẢNG KÊ
# =============================================================================
SRC_ALIASES = {
    "invoice": ["Mã hóa đơn"], "series": ["Ký hiệu"], "number": ["Số hóa đơn"],
    "cus_code": ["Mã khách hàng"], "tax_code": ["Mã số thuế"], "cus_name": ["Tên khách hàng"],
    "buyer": ["Họ tên người mua"], "cccd": ["Số CCCD", "CCCD"], "address": ["Địa chỉ"],
    "phone": ["Số điện thoại", "Điện thoại"], "email": ["Email"], "bank": ["Tên ngân hàng"],
    "prod_code": ["Mã hàng"], "prod_name": ["Tên hàng"], "unit": ["Đơn vị tính"],
    "qty": ["Số lượng"], "price": ["Đơn giá"], "amount": ["Thành tiền"],
    "disc_rate": ["Tỉ lệ chiết khấu", "Tỷ lệ chiết khấu"], "disc": ["Tiền chiết khấu"],
    "vat_rate": ["Thuế suất"], "vat_amt": ["Tiền thuế GTGT"], "total": ["Tổng tiền"],
    "channel": ["Kênh bán"],
}
# Cột bắt buộc duy nhất: Mã hóa đơn + Tên hàng (đã kiểm tra khi tìm dòng tiêu đề). Cột khác thiếu -> chỉ cảnh báo.
REQUIRED = ["invoice", "prod_name"]
REQUIRED_NAMES = {"invoice": "Mã hóa đơn", "series": "Ký hiệu", "number": "Số hóa đơn", "prod_name": "Tên hàng",
                  "amount": "Thành tiền", "disc": "Tiền chiết khấu", "vat_rate": "Thuế suất",
                  "vat_amt": "Tiền thuế GTGT", "total": "Tổng tiền"}


def find_header(wb):
    """Tìm sheet + dòng tiêu đề của bảng kê (có 'Mã hóa đơn' và 'Tên hàng')."""
    need = {norm("Mã hóa đơn"), norm("Tên hàng")}
    for ws in wb.worksheets:
        for r in range(1, min(ws.max_row, 30) + 1):
            vals = {norm(c.value) for c in ws[r] if c.value is not None}
            if need <= vals:
                return ws, r
    raise ValueError("Không tìm thấy bảng kê có các cột 'Mã hóa đơn' và 'Tên hàng'.")


def read_bang_ke(path, vat_choice, log):
    wb = load_workbook(path, data_only=True)
    ws, hr = find_header(wb)
    names = {}
    for c in ws[hr]:
        k = norm(c.value)
        if k and k not in names:
            names[k] = c.column
    cols = {}
    for key, aliases in SRC_ALIASES.items():
        for a in aliases:
            if norm(a) in names:
                cols[key] = names[norm(a)]
                break
    missing = [REQUIRED_NAMES[k] for k in REQUIRED if k not in cols]
    if missing:
        raise ValueError("Bảng kê đang thiếu cột bắt buộc: " + ", ".join(missing))
    absent = [SRC_ALIASES[k][0] for k in SRC_ALIASES if k not in cols]
    if absent:
        log("! Cảnh báo: Bảng kê KHÔNG có cột: " + ", ".join(absent) + " -> để trống các trường này.")

    rate_numeric = vat_choice in ("0", "5", "8", "10")
    rate = Decimal(vat_choice) if rate_numeric else Decimal(0)
    records, non_int = [], 0
    for r in range(hr + 1, ws.max_row + 1):
        inv = ws.cell(r, cols["invoice"]).value
        if inv in (None, ""):
            continue
        g = lambda k: ws.cell(r, cols[k]).value if k in cols else None
        amount, disc = dec(g("amount")), dec(g("disc"))
        base = amount - disc
        vat = base / Decimal(100) * rate if rate_numeric and rate else Decimal(0)
        total = base + vat
        if vat != vat.to_integral():
            non_int += 1
        rec = {k: g(k) for k in SRC_ALIASES}
        rec.update(row=r, base=num(base), vat_new=num(vat), total_new=num(total),
                   vat_rate_new=(int(rate) if rate_numeric else vat_choice))
        records.append(rec)
    if not records:
        raise ValueError("Không tìm thấy dòng dữ liệu nào trong Bảng kê.")
    if non_int:
        log(f"Lưu ý: {non_int} dòng có Tiền thuế GTGT lẻ (không tròn đồng) - giữ nguyên theo công thức.")
    return wb, ws, cols, records


def save_processed_bang_ke(wb_src_path, ws_title, cols, records, out_path):
    """Lưu bản Bảng kê đã đổi Thuế suất / Tiền thuế GTGT / Tổng tiền (giữ nguyên các cột còn lại)."""
    wb = load_workbook(wb_src_path)
    ws = wb[ws_title]
    cols = dict(cols)
    hdr_row = 1
    for r in range(1, min(ws.max_row, 30) + 1):          # dòng tiêu đề của bảng kê (có 'Mã hóa đơn')
        if any(norm(c.value) == norm("Mã hóa đơn") for c in ws[r]):
            hdr_row = r
            break
    for key, title in (("vat_rate", "Thuế suất"), ("vat_amt", "Tiền thuế GTGT"), ("total", "Tổng tiền")):
        if key not in cols:                       # bảng kê chưa có cột này -> thêm vào cuối
            new_col = ws.max_column + 1
            ws.cell(hdr_row, new_col).value = title
            cols[key] = new_col
    for rec in records:
        r = rec["row"]
        ws.cell(r, cols["vat_rate"]).value = rec["vat_rate_new"]
        ws.cell(r, cols["vat_amt"]).value = rec["vat_new"]
        ws.cell(r, cols["total"]).value = rec["total_new"]
    wb.save(out_path)
    wb.close()


# =============================================================================
# GHI VÀO FILE MẪU (sửa trực tiếp XML để giữ nguyên danh sách chọn, ghi chú...)
# =============================================================================
TPL_HEADERS = {
    "invoice": "Mã hóa đơn", "series": "Ký hiệu hóa đơn gốc", "number": "Số hóa đơn gốc",
    "reason": "Lý do thay thế", "reason_type": "Loại lý do thay thế", "date": "Ngày hóa đơn",
    "channel": "Kênh bán",
    "cus_code": "Mã khách hàng", "tax_code": "Mã số thuế", "cus_name": "Tên khách hàng",
    "buyer": "Họ tên người mua", "cccd": "Số CCCD", "address": "Địa chỉ", "phone": "Điện thoại",
    "email": "Email nhận HĐ", "payment": "Hình thức thanh toán", "bank": "Tên ngân hàng",
    "prod_code": "Mã hàng", "prod_type": "Tính chất hàng hóa, dịch vụ", "prod_name": "Tên hàng hóa, dịch vụ",
    "unit": "Đơn vị tính", "qty": "Số lượng", "price": "Đơn giá", "amount_before": "Thành tiền trước CK",
    "disc_rate": "Chiết khấu (%)", "disc": "Tiền chiết khấu", "amount": "Thành tiền",
    "vat_rate": "% VAT", "vat_amt": "Tiền VAT", "total": "Tổng tiền",
}
# cột để trống theo yêu cầu (nếu có trong mẫu thì được làm sạch)
TPL_BLANK = ["Thuế TTĐB (%)", "Loại Thuế TTĐB", "Tiền thuế TTĐB"]


def read_template_layout(tpl_path, log=None):
    wb = load_workbook(tpl_path, read_only=True)
    try:
        if TEMPLATE_SHEET not in wb.sheetnames:
            raise ValueError(f"File mẫu không có sheet '{TEMPLATE_SHEET}'.")
        ws = wb[TEMPLATE_SHEET]
        header_row, names = None, {}
        for r in range(1, 8):
            row = list(ws.iter_rows(min_row=r, max_row=r, values_only=True))[0]
            m = {norm(v): i + 1 for i, v in enumerate(row) if v is not None}
            if norm("Mã hóa đơn") in m and norm("Ký hiệu hóa đơn gốc") in m:
                header_row, names = r, m
                orig_titles = {norm(v): str(v).replace("*", "").strip() for v in row if v is not None}
                break
        if header_row is None:
            raise ValueError("Không nhận diện được dòng tiêu đề trong sheet 'Mẫu import' "
                             "(cần có 'Mã hóa đơn' và 'Ký hiệu hóa đơn gốc').")
        nxt = list(ws.iter_rows(min_row=header_row + 1, max_row=header_row + 1, values_only=True))[0]
        first_data = header_row + 2 if nxt and nxt[0] == "invoice_code" else header_row + 1
    finally:
        wb.close()
    cols = {}
    for key, title in TPL_HEADERS.items():
        if norm(title) in names:
            cols[key] = col_letter(names[norm(title)])
    if log:      # cột thiếu / cột lạ chỉ cảnh báo, không dừng
        miss = [TPL_HEADERS[k] for k in TPL_HEADERS if k not in cols]
        if miss:
            log("! Cảnh báo: File mẫu KHÔNG có cột: " + ", ".join(miss) + " -> bỏ qua dữ liệu cột này.")
        known = {norm(t) for t in TPL_HEADERS.values()} | {norm(t) for t in TPL_BLANK}
        unknown = [orig_titles[k] for k in names if k not in known]
        if unknown:
            log("! Cảnh báo: File mẫu có cột tool CHƯA hỗ trợ: " + ", ".join(unknown) + " -> để trống.")
    blank_cols = [col_letter(names[norm(t)]) for t in TPL_BLANK if norm(t) in names]
    return cols, first_data, blank_cols


def find_sheet_part(z, sheet_name):
    wbx = z.read("xl/workbook.xml").decode("utf-8-sig")
    rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8-sig")
    rid = None
    for m in re.finditer(r"<sheet\b([^>]*?)/?>", wbx):
        at = m.group(1)
        nm = re.search(r'\bname="([^"]*)"', at)
        if nm and unescape(nm.group(1), {"&quot;": '"', "&apos;": "'"}) == sheet_name:
            rid = re.search(r'\br:id="([^"]*)"', at).group(1)
    if not rid:
        raise ValueError(f"Không tìm thấy sheet '{sheet_name}' trong file mẫu.")
    for m in re.finditer(r"<Relationship\b([^>]*?)/?>", rels):
        at = m.group(1)
        if re.search(r'\bId="%s"' % re.escape(rid), at):
            t = re.search(r'\bTarget="([^"]*)"', at).group(1)
            t = t.lstrip("/")
            return t if t.startswith("xl/") else "xl/" + t
    raise ValueError("Không xác định được file XML của sheet mẫu.")


CELL_RE = re.compile(r"<c\b([^>]*?)(?:/>|>(.*?)</c>)", re.S)
ROW_RE = re.compile(r"<row\b([^>]*?)(?:/>|>(.*?)</row>)", re.S)


def cell_xml(ref, style, value):
    s = f' s="{style}"' if style else ""
    if isinstance(value, str):
        return f'<c r="{ref}"{s} t="inlineStr"><is><t xml:space="preserve">{escape(value)}</t></is></c>'
    if isinstance(value, float) and value == int(value):
        value = int(value)
    return f'<c r="{ref}"{s}><v>{value}</v></c>'


def patch_sheet(xml, values, clear_cols, first_row):
    """values: {(col_letters, row): value}. Chỉ sửa các ô cần thiết, giữ nguyên phần còn lại của XML."""
    m = re.search(r"(<sheetData\b[^>]*>)(.*?)(</sheetData>)", xml, re.S)
    if not m:
        raise ValueError("Sheet mẫu không có sheetData.")
    head, body, tail = m.group(1), m.group(2), m.group(3)

    rows = {}   # rownum -> [row_attrs, {col: (attrs, raw)}]
    order_cells = {}
    for rm in ROW_RE.finditer(body):
        attrs, inner = rm.group(1), rm.group(2) or ""
        rn = int(re.search(r'\br="(\d+)"', attrs).group(1))
        cells = {}
        for cm in CELL_RE.finditer(inner):
            cattrs = cm.group(1)
            ref = re.search(r'\br="([A-Z]+)\d+"', cattrs).group(1)
            cells[ref] = (cattrs, cm.group(0))
        rows[rn] = [attrs, cells]
    # kiểu mẫu để dùng cho dòng mới: lấy từ dòng cuối có dữ liệu định dạng
    style_src = {}
    if rows:
        last_r = max(r for r in rows if r >= first_row) if any(r >= first_row for r in rows) else None
        if last_r:
            for c, (cattrs, _) in rows[last_r][1].items():
                sm = re.search(r'\bs="(\d+)"', cattrs)
                if sm:
                    style_src[c] = sm.group(1)

    need_rows = {r for (_, r) in values}
    for rn in need_rows:
        if rn not in rows:
            rows[rn] = [f' r="{rn}"', {}]
    for rn, (rattrs, cells) in rows.items():
        if rn < first_row:
            continue
        # làm sạch các cột cần để trống / sẽ ghi (trừ ô có công thức)
        for col in list(cells):
            cattrs, raw = cells[col]
            if "<f" in raw:
                continue
            if (col in clear_cols or (col, rn) in values) and "<v" in raw or "<is>" in raw:
                if col in clear_cols or (col, rn) in values:
                    sm = re.search(r'\bs="(\d+)"', cattrs)
                    cells[col] = (cattrs, f'<c r="{col}{rn}"' + (f' s="{sm.group(1)}"' if sm else "") + "/>")
        for (col, r), val in values.items():
            if r != rn:
                continue
            cattrs = cells.get(col, ("", ""))[0]
            sm = re.search(r'\bs="(\d+)"', cattrs)
            style = sm.group(1) if sm else style_src.get(col)
            cells[col] = (cattrs, cell_xml(f"{col}{rn}", style, val))

    out = []
    for rn in sorted(rows):
        rattrs, cells = rows[rn]
        if cells:
            inner = "".join(cells[c][1] for c in sorted(cells, key=col_index))
            out.append(f"<row{rattrs}>{inner}</row>")
        else:
            out.append(f"<row{rattrs}/>")
    new = xml[:m.start()] + head + "".join(out) + tail + xml[m.end():]
    maxrow = max(rows) if rows else 1
    new = re.sub(r'(<dimension ref="[A-Z]+\d+:[A-Z]+)(\d+)(")',
                 lambda mm: mm.group(1) + str(max(int(mm.group(2)), maxrow)) + mm.group(3), new, count=1)
    return new


def write_template(tpl_path, out_path, records, reason, today, log):
    cols, first_data, blank_cols = read_template_layout(tpl_path)
    serial = (today - date(1899, 12, 30)).days
    values = {}

    def put(key, r, v):
        if v is None or v == "" or key not in cols:
            return
        values[(cols[key], r)] = v

    for i, rec in enumerate(records):
        r = first_data + i
        put("invoice", r, rec["invoice"]); put("series", r, rec["series"]); put("number", r, rec["number"])
        put("channel", r, rec.get("channel"))
        put("reason", r, reason); put("reason_type", r, REASON_TYPE); put("date", r, serial)
        for k in ("cus_code", "tax_code", "cus_name", "buyer", "cccd", "address", "phone", "email", "bank",
                  "prod_code", "prod_name", "unit", "qty", "price"):
            if k in cols:
                put(k, r, rec.get(k))
        put("payment", r, PAYMENT); put("prod_type", r, PRODUCT_TYPE)
        put("amount_before", r, rec["amount"] if "amount_before" in cols else None)
        put("disc_rate", r, rec["disc_rate"])
        put("disc", r, rec["disc"])
        put("amount", r, rec["base"])
        rate = rec["vat_rate_new"]
        put("vat_rate", r, VAT_LABEL[str(rate)])
        put("vat_amt", r, rec["vat_new"]); put("total", r, rec["total_new"])

    with zipfile.ZipFile(tpl_path) as zin:
        part = find_sheet_part(zin, TEMPLATE_SHEET)
        xml = zin.read(part).decode("utf-8")
        bom = "\ufeff" if xml.startswith("\ufeff") else ""
        new_xml = bom + patch_sheet(xml.lstrip("\ufeff"), values, set(blank_cols), first_data)
        with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for it in zin.infolist():
                data = zin.read(it.filename)
                if it.filename == part:
                    data = new_xml.encode("utf-8")
                zout.writestr(it, data, compress_type=zipfile.ZIP_DEFLATED)
    last = first_data + len(records) - 1
    if last > MAX_ROWS_WARN:
        log(f"! Cảnh báo: dữ liệu kết thúc ở dòng {last} (> {MAX_ROWS_WARN}) - hệ thống import chỉ nhận dưới 1000 dòng.")
    return first_data, last


def split_records(records, capacity, log):
    """Chia các dòng thành nhiều phần <= capacity dòng, không cắt đôi một Mã hóa đơn."""
    groups = []
    for rec in records:
        if groups and groups[-1][0] == rec["invoice"]:
            groups[-1][1].append(rec)
        else:
            groups.append((rec["invoice"], [rec]))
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


# =============================================================================
# QUY TRÌNH
# =============================================================================
def run_pipeline(source, template, out_dir, vat_choice=DEFAULT_VAT, reason="", save_processed=True,
                 log=print, progress=None, ask_split=None):
    if load_workbook is None:
        raise RuntimeError("Thiếu thư viện openpyxl. Cài bằng lệnh: pip install openpyxl")
    prog = progress or (lambda *a: None)
    vat_choice = str(vat_choice).strip().upper() if str(vat_choice).strip().upper() in ("KCT", "KKKNT") \
        else str(vat_choice).strip()
    if vat_choice not in VAT_CHOICES:
        raise ValueError(f"Thuế suất không hợp lệ: {vat_choice}. Chọn một trong: {', '.join(VAT_CHOICES)}")
    source, template, out_dir = Path(source), Path(template), Path(out_dir)
    if not source.is_file():
        raise FileNotFoundError("Không tìm thấy file Bảng kê.")
    if not template.is_file():
        raise FileNotFoundError("Không tìm thấy file mẫu 'Mau Thay The'. Hãy đặt file cùng thư mục với "
                                "chương trình hoặc chọn lại.")
    if source.resolve() == template.resolve():
        raise ValueError("File Bảng kê và file mẫu không được là cùng một file.")
    out_dir.mkdir(parents=True, exist_ok=True)
    today = date.today()
    out_tpl = out_dir / f"Mau_Thay_The_da_nhap_{today:%d-%m-%Y}.xlsx"
    out_bk = out_dir / f"{source.stem}_da_xu_ly.xlsx"
    for p in (out_tpl, out_bk):
        if p.resolve() in (source.resolve(), template.resolve()):
            raise ValueError("Thư mục kết quả không được trùng thư mục chứa file đầu vào có cùng tên file kết quả.")

    log(f"BƯỚC 1/2: Xử lý Bảng kê - thuế suất mặc định: {vat_choice}"
        + (" (Tiền thuế GTGT = 0)" if vat_choice in ("0", "KCT", "KKKNT") else ""))
    prog(1, 4, "Bước 1/2: đang đọc và xử lý Bảng kê...")
    wb, ws, cols, records = read_bang_ke(source, vat_choice, log)
    title = ws.title
    wb.close()
    tot_vat = sum(dec(r["vat_new"]) for r in records)
    tot_all = sum(dec(r["total_new"]) for r in records)
    log(f"Đã xử lý {len(records):,} dòng | Tổng tiền thuế GTGT: {num(tot_vat):,} | Tổng tiền: {num(tot_all):,}")
    if save_processed:
        prog(2, 4, "Đang lưu Bảng kê đã xử lý...")
        save_processed_bang_ke(source, title, cols, records, out_bk)
        log(f"Đã lưu Bảng kê đã xử lý: {out_bk.name}")

    log("BƯỚC 2/2: Copy sang file mẫu Mau Thay The...")
    prog(3, 4, "Bước 2/2: đang ghi vào file mẫu...")
    _, first_data, _ = read_template_layout(template, log)
    capacity = MAX_ROWS_WARN - first_data + 1          # số dòng dữ liệu tối đa mỗi file
    parts = split_records(records, capacity, log)
    total_rows = first_data - 1 + len(records)
    if total_rows > MAX_ROWS_WARN and len(parts) > 1:
        do_split = ask_split(total_rows) if ask_split else True
        if not do_split:
            log(f"Bạn chọn KHÔNG tách: xuất 1 file tổng {total_rows:,} dòng.")
            parts = [records]
    outs = []
    if len(parts) > 1:
        log(f"Dữ liệu {len(records):,} dòng > {MAX_ROWS_WARN}: tách thành {len(parts)} file "
            f"(mỗi file tối đa {MAX_ROWS_WARN} dòng gồm {first_data - 1} dòng đầu, không cắt đôi hóa đơn).")
    for i, part in enumerate(parts, 1):
        out_i = out_tpl if len(parts) == 1 else out_dir / f"Mau_Thay_The_da_nhap_{today:%d-%m-%Y}_phan_{i}.xlsx"
        first, last = write_template(template, out_i, part, reason.strip(), today, log)
        n_inv = len({r["invoice"] for r in part})
        log(f"  {out_i.name}: {len(part):,} dòng (dòng {first}-{last}) | {n_inv} hóa đơn")
        outs.append(out_i)
    log(f"Ngày hóa đơn: {today:%d/%m/%Y} | Lý do: {reason.strip() or '(để trống)'}")
    out_tpl = outs[0]
    prog(4, 4, "Hoàn tất.")
    return len(records), out_tpl, (out_bk if save_processed else None)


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
# GIAO DIỆN
# =============================================================================
def run_gui():
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    BG, FG, ACCENT, NOTE_BG = "#f5f7fb", "#1b2a41", "#1f3a63", "#e8eef8"
    FONT = "Segoe UI" if sys.platform.startswith("win") else "TkDefaultFont"

    root = tk.Tk()
    root.title(APP_TITLE)
    root.configure(bg=BG)
    root.geometry("800x820")
    root.minsize(740, 780)

    style = ttk.Style(root)
    try:
        style.theme_use("clam")
    except tk.TclError:
        pass
    style.configure("TProgressbar", thickness=14, troughcolor="#d9dee8", background="#2f6fd0")
    style.configure("Start.TButton", font=(FONT, 11, "bold"), padding=(18, 10))
    style.configure("Std.TButton", font=(FONT, 10), padding=(14, 8))

    default_tpl = next((app_dir() / n for n in TEMPLATE_NAMES if (app_dir() / n).is_file()), None)
    src_var = tk.StringVar()
    tpl_var = tk.StringVar(value=str(default_tpl) if default_tpl else "")
    out_var = tk.StringVar()
    vat_var = tk.StringVar(value=DEFAULT_VAT)
    reason_var = tk.StringVar()
    save_var = tk.BooleanVar(value=True)
    status_var = tk.StringVar(value="Sẵn sàng. Chọn file Bảng kê để bắt đầu.")
    msgq = queue.Queue()
    state = {"running": False, "last_dir": None}

    wrap = tk.Frame(root, bg=BG)
    wrap.pack(fill="both", expand=True, padx=26, pady=18)
    tk.Label(wrap, text="CÔNG CỤ NHẬP HÓA ĐƠN THAY THẾ", bg=BG, fg=ACCENT, font=(FONT, 19, "bold")).pack(anchor="w")
    tk.Label(wrap, text="by Em Cường", bg=BG, fg="#5b6b85", font=(FONT, 10, "italic")).pack(anchor="w")
    tk.Label(wrap, text="Chọn Bảng kê → đặt thuế suất, tính lại thuế → copy sang file mẫu Mau Thay The.",
             bg=BG, fg=FG, font=(FONT, 10)).pack(anchor="w", pady=(4, 6))

    def field(label, var, cmd):
        tk.Label(wrap, text=label, bg=BG, fg=FG, font=(FONT, 11, "bold")).pack(anchor="w", pady=(6, 3))
        row = tk.Frame(wrap, bg=BG)
        row.pack(fill="x")
        tk.Entry(row, textvariable=var, font=(FONT, 10), relief="solid", bd=1).pack(
            side="left", fill="x", expand=True, ipady=7)
        ttk.Button(row, text="Duyệt...", style="Std.TButton", command=cmd).pack(side="left", padx=(8, 0))

    def pick_src():
        p = filedialog.askopenfilename(title="Chọn file Bảng kê (đầu vào)",
                                       filetypes=[("Excel", "*.xlsx *.xlsm"), ("Tất cả file", "*.*")])
        if p:
            src_var.set(p)
            if not out_var.get().strip():
                out_var.set(str(Path(p).with_name(Path(p).stem + "_ket_qua")))

    def pick_tpl():
        p = filedialog.askopenfilename(title="Chọn file mẫu Mau Thay The",
                                       filetypes=[("Excel", "*.xlsx *.xlsm"), ("Tất cả file", "*.*")])
        if p:
            tpl_var.set(p)

    def pick_out():
        init = out_var.get().strip() or (str(Path(src_var.get()).parent) if src_var.get() else "")
        d = filedialog.askdirectory(title="Chọn thư mục lưu kết quả",
                                    initialdir=init if init and Path(init).exists() else None)
        if d:
            out_var.set(d)

    field("1. FILE BẢNG KÊ (ĐẦU VÀO)", src_var, pick_src)
    field("2. FILE MẪU THAY THẾ (Mau Thay The)", tpl_var, pick_tpl)
    field("3. THƯ MỤC LƯU KẾT QUẢ (ĐẦU RA)", out_var, pick_out)

    box = tk.LabelFrame(wrap, text=" Tùy chọn xử lý ", bg=BG, fg=ACCENT, font=(FONT, 10, "bold"), padx=12, pady=8)
    box.pack(fill="x", pady=(14, 0))
    r1 = tk.Frame(box, bg=BG)
    r1.pack(fill="x")
    tk.Label(r1, text="Chọn thuế suất mặc định cho toàn bộ hàng hóa:", bg=BG, fg=FG,
             font=(FONT, 10, "bold")).pack(side="left")
    ttk.Combobox(r1, textvariable=vat_var, values=VAT_CHOICES, state="readonly", width=8,
                 font=(FONT, 11)).pack(side="left", padx=(10, 0))
    tk.Label(box, text="0, KCT, KKKNT → Tiền thuế GTGT = 0   |   5, 8, 10 → Tiền thuế GTGT = "
                       "(Thành tiền − Tiền chiết khấu) / 100 × Thuế suất",
             bg=BG, fg="#5b6b85", font=(FONT, 9)).pack(anchor="w", pady=(4, 8))
    r2 = tk.Frame(box, bg=BG)
    r2.pack(fill="x")
    tk.Label(r2, text="Lý do thay thế:", bg=BG, fg=FG, font=(FONT, 10, "bold")).pack(side="left")
    tk.Entry(r2, textvariable=reason_var, font=(FONT, 10), relief="solid", bd=1).pack(
        side="left", fill="x", expand=True, padx=(10, 0), ipady=5)
    tk.Label(box, text=f"Loại lý do thay thế luôn là: {REASON_TYPE}", bg=BG, fg="#5b6b85",
             font=(FONT, 9)).pack(anchor="w", pady=(6, 0))
    tk.Checkbutton(box, text="Lưu thêm file Bảng kê đã xử lý (đã đổi thuế suất, tiền thuế, tổng tiền)",
                   variable=save_var, bg=BG, fg=FG, activebackground=BG, font=(FONT, 10)).pack(anchor="w", pady=(6, 0))

    pbar = ttk.Progressbar(wrap, mode="determinate", maximum=100)
    pbar.pack(fill="x", pady=(14, 4))
    tk.Label(wrap, textvariable=status_var, bg=BG, fg=FG, font=(FONT, 10), anchor="w").pack(fill="x")
    log_box = tk.Text(wrap, height=8, font=("Consolas" if sys.platform.startswith("win") else "TkFixedFont", 9),
                      relief="solid", bd=1, state="disabled", wrap="none", bg="white")
    log_box.pack(fill="both", expand=True, pady=(8, 8))

    btns = tk.Frame(wrap, bg=BG)
    btns.pack(fill="x")
    ttk.Button(btns, text="Thoát", style="Std.TButton", command=root.destroy).pack(side="right")
    btn_open = ttk.Button(btns, text="Mở thư mục kết quả", style="Std.TButton", state="disabled",
                          command=lambda: open_folder(state["last_dir"]))
    btn_open.pack(side="right", padx=(0, 8))
    btn_start = ttk.Button(btns, text="BẮT ĐẦU XỬ LÝ", style="Start.TButton")
    btn_start.pack(side="right", padx=(0, 8))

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
                    pbar["value"] = done / total * 100 if total else 0
                    status_var.set(msg)
                elif kind == "ask":
                    total, holder = a
                    holder["answer"] = messagebox.askyesno(
                        "Tách file để import hiệu quả hơn?",
                        f"File của bạn hiện có {total:,} dòng.\n"
                        "Bạn có muốn tách thành các file <1000 dòng để import hiệu quả hơn không?\n"
                        "Yên tâm khi tách file vẫn đảm bảo toàn vẹn các hàng hóa trong cùng hóa đơn.\n\n"
                        "• Có  (Yes): Thực hiện tách file và xuất file\n"
                        "• Không (No): Xuất file tổng chưa tách")
                    holder["event"].set()
                elif kind == "done":
                    n, out_tpl, out_bk = a
                    set_running(False)
                    pbar["value"] = 100
                    status_var.set(f"Hoàn tất: đã nhập {n:,} dòng vào file mẫu.")
                    state["last_dir"] = str(Path(out_tpl).parent)
                    btn_open.configure(state="normal")
                    messagebox.showinfo("Hoàn tất", f"Đã nhập {n:,} dòng.\n\nFile kết quả nằm trong thư mục:\n{Path(out_tpl).parent}")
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
            messagebox.showwarning("Thiếu file mẫu", "Vui lòng chọn file mẫu Mau Thay The.")
            return
        if not out:
            messagebox.showwarning("Thiếu nơi lưu", "Vui lòng chọn thư mục lưu kết quả.")
            return
        if load_workbook is None:
            messagebox.showerror("Thiếu thư viện", "Chưa cài openpyxl.\nChạy lệnh: pip install openpyxl")
            return
        reason = reason_var.get().strip()
        if not reason and not messagebox.askyesno(
                "Chưa nhập lý do", "Cột 'Lý do thay thế' là cột bắt buộc nhưng đang để trống.\n"
                                   "Vẫn tiếp tục xử lý?"):
            return
        names = [f"Mau_Thay_The_da_nhap_{date.today():%d-%m-%Y}.xlsx", f"Mau_Thay_The_da_nhap_{date.today():%d-%m-%Y}_phan_1.xlsx", f"{Path(src).stem}_da_xu_ly.xlsx"]
        existing = [n for n in names if (Path(out) / n).exists()]
        if existing and not messagebox.askyesno(
                "Ghi đè?", "Thư mục kết quả đã có file:\n" + "\n".join(existing) + "\nGhi đè các file này?"):
            return

        log_box.configure(state="normal")
        log_box.delete("1.0", "end")
        log_box.configure(state="disabled")
        btn_open.configure(state="disabled")
        set_running(True)
        pbar["value"] = 5
        status_var.set("Đang xử lý... Vui lòng chờ.")
        vat, save = vat_var.get(), save_var.get()

        def ask_split(total):
            holder = {"event": threading.Event(), "answer": True}
            msgq.put(("ask", (total, holder)))
            holder["event"].wait()
            return holder["answer"]

        def worker():
            try:
                res = run_pipeline(src, tpl, out, vat, reason, save,
                                   log=lambda m: msgq.put(("log", m)),
                                   progress=lambda d, t, m: msgq.put(("progress", (d, t, m))),
                                   ask_split=ask_split)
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
    root.mainloop()


def cli(argv):
    args, vat, reason, pos, no_split = list(argv), DEFAULT_VAT, "", [], False
    i = 0
    while i < len(args):
        if args[i] == "--vat" and i + 1 < len(args):
            vat = args[i + 1]; i += 2
        elif args[i] == "--no-split":
            no_split = True; i += 1
        elif args[i] == "--reason" and i + 1 < len(args):
            reason = args[i + 1]; i += 2
        else:
            pos.append(args[i]); i += 1
    src = pos[0]
    tpl = pos[1] if len(pos) > 1 else str(next((app_dir() / n for n in TEMPLATE_NAMES), ""))
    out = pos[2] if len(pos) > 2 else str(Path(src).with_name(Path(src).stem + "_ket_qua"))
    run_pipeline(src, tpl, out, vat, reason, ask_split=(lambda n: False) if no_split else None)


if __name__ == "__main__":
    if len(sys.argv) >= 2:
        try:
            cli(sys.argv[1:])
        except Exception as ex:
            sys.exit(f"Lỗi: {ex}")
    else:
        run_gui()
