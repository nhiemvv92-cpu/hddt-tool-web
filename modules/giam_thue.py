# -*- coding: utf-8 -*-
"""
THAY THẾ GIẢM THUẾ HDBH

Đưa vào: (1) file "bảng kê thay thế giảm thuế"  (2) file mẫu hóa đơn thay thế HDBH.

BƯỚC 1 - Xử lý bảng kê (giữ nguyên tất cả các cột):
            Số tiền giảm thuế = (Thành tiền - Tiền chiết khấu) x 20% x mốc (1% / 2% / 3% / 5%)
            Tổng tiền         = (Thành tiền - Tiền chiết khấu) - Số tiền giảm thuế
BƯỚC 2 - Copy sang file mẫu hóa đơn thay thế HDBH:
            Ký hiệu -> Ký hiệu hóa đơn gốc | Số hóa đơn -> Số hóa đơn gốc | Email -> Email nhận HĐ
            Tên hàng -> Tên hàng hóa, dịch vụ | Thành tiền -> Thành tiền trước CK
            Thành tiền = Thành tiền trước CK - Tiền chiết khấu
            Tiền giảm thuế = Số tiền giảm thuế | Tổng tiền = Thành tiền - Tiền giảm thuế
            Ngày hóa đơn = ngày chạy tool | Lý do thay thế = nội dung nhập trên giao diện
            Loại lý do thay thế = "13 - Điều chỉnh/thay thế cho hóa đơn do sai sót"
            Tính chất hàng hóa, dịch vụ = "Hàng hóa, dịch vụ"
BƯỚC 3 - Tách file: mỗi file dưới 1000 dòng (gồm cả các dòng đầu của mẫu), giữ nguyên các dòng đầu,
         không cắt đôi các dòng hàng hóa của cùng một Mã hóa đơn.

Phần đọc/ghi file mẫu (sửa trực tiếp XML để giữ danh sách chọn, ghi chú...) dùng lại từ
Cong_cu_nhap_hoa_don_thay_the.py.
"""
import queue
import threading
import traceback
import zipfile
from copy import copy
from datetime import date
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation
from pathlib import Path

try:
    from modules import Cong_cu_nhap_hoa_don_thay_the as t1
except ImportError:
    t1 = None
load_workbook = t1.load_workbook if t1 else None

LEVELS = ["1", "2", "3", "5"]                 # các mốc giảm thuế (%)
BASE_RATE = Decimal("0.2")                    # 20%
REASON_TYPE = "13 - Điều chỉnh/thay thế cho hóa đơn do sai sót"
PRODUCT_TYPE = "Hàng hóa, dịch vụ"
DEFAULT_PAYMENT = "TM/CK"
MAX_ROWS = 999                                # dưới 1000 dòng, tính cả các dòng đầu của mẫu
SHEET_PREF = "Mẫu import"

SRC_ALIASES = {
    "invoice": ["Mã hóa đơn"], "series": ["Ký hiệu"], "number": ["Số hóa đơn"],
    "cus_code": ["Mã khách hàng"], "tax_code": ["Mã số thuế"], "cus_name": ["Tên khách hàng"],
    "buyer": ["Họ tên người mua"], "cccd": ["Số CCCD", "CCCD"], "address": ["Địa chỉ"],
    "phone": ["Số điện thoại", "Điện thoại"], "email": ["Email", "Email nhận HĐ"],
    "payment": ["Hình thức thanh toán"], "bank": ["Tên ngân hàng"],
    "prod_code": ["Mã hàng"], "prod_name": ["Tên hàng", "Tên hàng hóa, dịch vụ"],
    "industry": ["Nhóm ngành nghề"], "tdb_rate": ["Thuế TTĐB (%)"], "tdb_amt": ["Tiền thuế TTĐB"],
    "unit": ["Đơn vị tính"], "qty": ["Số lượng"], "price": ["Đơn giá"], "amount": ["Thành tiền"],
    "disc_rate": ["Tỉ lệ chiết khấu", "Tỷ lệ chiết khấu", "Chiết khấu (%)"], "disc": ["Tiền chiết khấu"],
    "reduce": ["Số tiền giảm thuế", "Tiền giảm thuế"], "total": ["Tổng tiền"],
    "channel": ["Kênh bán"],
}
# Cột bắt buộc duy nhất: Mã hóa đơn + Tên hàng. Cột khác thiếu -> chỉ cảnh báo, trường tương ứng để trống / tính = 0.
SRC_REQUIRED = {"invoice": "Mã hóa đơn", "prod_name": "Tên hàng"}

TPL_ALIASES = {
    "invoice": ["Mã hóa đơn"], "series": ["Ký hiệu hóa đơn gốc"], "number": ["Số hóa đơn gốc"],
    "reason": ["Lý do thay thế"], "reason_type": ["Loại lý do thay thế"], "date": ["Ngày hóa đơn"],
    "channel": ["Kênh bán"], "tdb_type": ["Loại Thuế TTĐB"],
    "cus_code": ["Mã khách hàng"], "tax_code": ["Mã số thuế"], "cus_name": ["Tên khách hàng"],
    "buyer": ["Họ tên người mua"], "cccd": ["Số CCCD"], "address": ["Địa chỉ"],
    "phone": ["Điện thoại", "Số điện thoại"], "email": ["Email nhận HĐ", "Email"],
    "payment": ["Hình thức thanh toán"], "bank": ["Tên ngân hàng"], "prod_code": ["Mã hàng"],
    "prod_type": ["Tính chất hàng hóa, dịch vụ"], "prod_name": ["Tên hàng hóa, dịch vụ"],
    "industry": ["Nhóm ngành nghề"], "tdb_rate": ["Thuế TTĐB (%)"], "tdb_amt": ["Tiền thuế TTĐB"],
    "unit": ["Đơn vị tính"], "qty": ["Số lượng"], "price": ["Đơn giá"],
    "amount_before": ["Thành tiền trước CK"], "disc_rate": ["Chiết khấu (%)", "Tỉ lệ chiết khấu"],
    "disc": ["Tiền chiết khấu"], "amount": ["Thành tiền"], "reduce": ["Tiền giảm thuế", "Số tiền giảm thuế"],
    "total": ["Tổng tiền"],
}
TPL_REQUIRED = ["invoice"]                      # cột khác thiếu trong mẫu -> chỉ cảnh báo
TPL_REQUIRED_NAMES = {"invoice": "Mã hóa đơn", "series": "Ký hiệu hóa đơn gốc", "number": "Số hóa đơn gốc",
                      "reason": "Lý do thay thế", "reason_type": "Loại lý do thay thế", "date": "Ngày hóa đơn",
                      "prod_type": "Tính chất hàng hóa, dịch vụ", "prod_name": "Tên hàng hóa, dịch vụ",
                      "amount": "Thành tiền", "reduce": "Tiền giảm thuế", "total": "Tổng tiền"}


def find_default_template():
    """Tìm file mẫu hóa đơn thay thế HDBH nằm cạnh chương trình (nếu có)."""
    if t1 is None:
        return None
    for p in sorted(t1.app_dir().glob("*.xlsx")):
        n = t1.norm(p.stem)
        if "hdbh" in n and ("thay the" in n or "thay thế" in n):
            return p
    return None


def _dec(x, where=""):
    if x in (None, ""):
        return Decimal(0)
    try:
        return Decimal(str(x).replace(",", "").strip())
    except InvalidOperation:
        raise ValueError(f"Giá trị không phải số{where}: '{x}'") from None


def _num(d):
    return int(d) if d == d.to_integral() else float(d)


# =============================================================================
# ĐỌC + TÍNH BẢNG KÊ
# =============================================================================
def _header_map(ws, row):
    names = {}
    for c in ws[row]:
        k = t1.norm(c.value)
        if k and k not in names:
            names[k] = c.column
    return names


def _find_header(wb):
    need = (t1.norm("Mã hóa đơn"), {t1.norm("Tên hàng"), t1.norm("Tên hàng hóa, dịch vụ")})
    for ws in wb.worksheets:
        for r in range(1, min(ws.max_row, 30) + 1):
            vals = {t1.norm(c.value) for c in ws[r] if c.value is not None}
            if need[0] in vals and vals & need[1]:
                return ws, r
    raise ValueError("Không tìm thấy bảng kê có các cột 'Mã hóa đơn' và 'Tên hàng'.")


def read_bang_ke(path, level, round_dong, log):
    wb = load_workbook(path, data_only=True)
    ws, hr = _find_header(wb)
    names = _header_map(ws, hr)
    cols = {}
    for key, aliases in SRC_ALIASES.items():
        for a in aliases:
            if t1.norm(a) in names:
                cols[key] = names[t1.norm(a)]
                break
    missing = [n for k, n in SRC_REQUIRED.items() if k not in cols]
    if missing:
        raise ValueError("Bảng kê đang thiếu cột bắt buộc: " + ", ".join(missing))
    absent = [SRC_ALIASES[k][0] for k in SRC_ALIASES if k not in cols]
    if absent:
        log("! Cảnh báo: Bảng kê KHÔNG có cột: " + ", ".join(absent) + " -> để trống các trường này.")

    rate = BASE_RATE * Decimal(level) / Decimal(100)
    records, non_int, no_code = [], 0, 0
    for r in range(hr + 1, ws.max_row + 1):
        g = lambda k: ws.cell(r, cols[k]).value if k in cols else None
        if all(g(k) in (None, "") for k in ("invoice", "series", "number")):
            continue                      # dòng trống / dòng tổng cộng
        amount, disc = _dec(g("amount"), f" (dòng {r}, cột Thành tiền)"), _dec(g("disc"), f" (dòng {r}, cột Tiền chiết khấu)")
        base = amount - disc
        reduce_ = base * rate
        if round_dong:
            reduce_ = reduce_.quantize(Decimal(1), rounding=ROUND_HALF_UP)
        elif reduce_ != reduce_.to_integral():
            non_int += 1
        rec = {k: g(k) for k in SRC_ALIASES}
        # hóa đơn chưa có Mã hóa đơn: nhận diện theo Ký hiệu + Số hóa đơn (để không bị cắt đôi khi tách file)
        if rec["invoice"] in (None, ""):
            no_code += 1
            rec["group"] = f"{rec['series']}|{rec['number']}"
        else:
            rec["group"] = rec["invoice"]
        rec.update(row=r, base=_num(base), reduce_new=_num(reduce_), total_new=_num(base - reduce_))
        records.append(rec)
    if not records:
        raise ValueError("Không tìm thấy dòng dữ liệu nào trong bảng kê.")
    if no_code:
        log(f"Lưu ý: {no_code:,} dòng không có Mã hóa đơn - vẫn được nhập (cột Mã hóa đơn để trống), "
            "nhóm theo Ký hiệu + Số hóa đơn để không bị cắt đôi khi tách file.")
    if non_int:
        log(f"Lưu ý: {non_int} dòng có Số tiền giảm thuế lẻ (không tròn đồng) - giữ nguyên theo công thức.")
    return wb, ws, hr, cols, records


def save_processed(src_path, ws_title, hr, cols, records, out_path):
    """Lưu bảng kê đã tính: giữ nguyên mọi cột, chỉ cập nhật 'Số tiền giảm thuế' và 'Tổng tiền'
    (nếu bảng kê chưa có 2 cột này thì thêm vào cuối)."""
    wb = load_workbook(src_path)
    ws = wb[ws_title]
    cols = dict(cols)
    nxt = ws.max_column
    for key, title in (("reduce", "Số tiền giảm thuế"), ("total", "Tổng tiền")):
        if key not in cols:
            nxt += 1
            cols[key] = nxt
            cell = ws.cell(hr, nxt, title)
            ref = ws.cell(hr, nxt - 1)
            if ref.has_style:
                cell._style = copy(ref._style)
    for rec in records:
        ws.cell(rec["row"], cols["reduce"]).value = rec["reduce_new"]
        ws.cell(rec["row"], cols["total"]).value = rec["total_new"]
    wb.save(out_path)
    wb.close()


# =============================================================================
# FILE MẪU
# =============================================================================
def read_template_layout(tpl_path, log=None):
    wb = load_workbook(tpl_path, read_only=True)
    try:
        order = sorted(wb.sheetnames, key=lambda n: n != SHEET_PREF)
        for sheet in order:
            ws = wb[sheet]
            for r in range(1, 8):
                row = list(ws.iter_rows(min_row=r, max_row=r, values_only=True))[0]
                m = {t1.norm(v): i + 1 for i, v in enumerate(row) if v is not None}
                if t1.norm("Mã hóa đơn") in m and t1.norm("Ký hiệu hóa đơn gốc") in m:
                    nxt = list(ws.iter_rows(min_row=r + 1, max_row=r + 1, values_only=True))[0]
                    first_data = r + 2 if nxt and nxt[0] == "invoice_code" else r + 1
                    cols = {}
                    for key, aliases in TPL_ALIASES.items():
                        for a in aliases:
                            if t1.norm(a) in m:
                                cols[key] = t1.col_letter(m[t1.norm(a)])
                                break
                    miss = [TPL_REQUIRED_NAMES[k] for k in TPL_REQUIRED if k not in cols]
                    if miss:
                        raise ValueError("File mẫu thiếu cột: " + ", ".join(miss))
                    if log:      # cột thiếu / cột lạ chỉ cảnh báo, không dừng
                        absent = [TPL_ALIASES[k][0] for k in TPL_ALIASES if k not in cols]
                        if absent:
                            log("! Cảnh báo: File mẫu KHÔNG có cột: " + ", ".join(absent) + " -> bỏ qua dữ liệu cột này.")
                        known = {t1.norm(a) for al in TPL_ALIASES.values() for a in al}
                        unknown = [str(v).replace("*", "").strip() for v in row
                                   if v is not None and t1.norm(v) not in known]
                        if unknown:
                            log("! Cảnh báo: File mẫu có cột tool CHƯA hỗ trợ: " + ", ".join(unknown) + " -> để trống.")
                    return sheet, cols, first_data
    finally:
        wb.close()
    raise ValueError("Không nhận diện được dòng tiêu đề của file mẫu (cần có 'Mã hóa đơn' và 'Ký hiệu hóa đơn gốc').")


def write_template(tpl_path, out_path, sheet, cols, first_data, records, reason, today):
    serial = (today - date(1899, 12, 30)).days
    values = {}

    def put(key, r, v):
        if key in cols and v not in (None, ""):
            values[(cols[key], r)] = v

    for i, rec in enumerate(records):
        r = first_data + i
        for k in ("invoice", "series", "number", "cus_code", "tax_code", "cus_name", "buyer", "cccd", "address",
                  "phone", "email", "bank", "prod_code", "prod_name", "industry", "tdb_rate", "tdb_amt", "unit",
                  "qty", "price", "disc_rate", "disc", "channel"):
            put(k, r, rec.get(k))
        put("reason", r, reason)
        put("reason_type", r, REASON_TYPE)
        put("date", r, serial)
        put("payment", r, rec.get("payment") or DEFAULT_PAYMENT)
        put("prod_type", r, PRODUCT_TYPE)
        put("amount_before", r, rec["amount"])          # Thành tiền (bảng kê) -> Thành tiền trước CK
        put("amount", r, rec["base"])                    # Thành tiền = trước CK - tiền chiết khấu
        put("reduce", r, rec["reduce_new"])
        put("total", r, rec["total_new"])                # Tổng tiền = Thành tiền - Tiền giảm thuế

    with zipfile.ZipFile(tpl_path) as zin:
        part = t1.find_sheet_part(zin, sheet)
        xml = zin.read(part).decode("utf-8")
        bom = "\ufeff" if xml.startswith("\ufeff") else ""
        new_xml = bom + t1.patch_sheet(xml.lstrip("\ufeff"), values, set(), first_data)
        with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for it in zin.infolist():
                data = zin.read(it.filename)
                if it.filename == part:
                    data = new_xml.encode("utf-8")
                zout.writestr(it, data, compress_type=zipfile.ZIP_DEFLATED)
    return first_data, first_data + len(records) - 1


def group_by_invoice(records):
    """Gom các dòng cùng Mã hóa đơn đứng cạnh nhau (giữ thứ tự xuất hiện) để không bao giờ bị cắt đôi."""
    order, groups = [], {}
    for rec in records:
        k = rec["group"]
        if k not in groups:
            groups[k] = []
            order.append(k)
        groups[k].append(rec)
    return [rec for k in order for rec in groups[k]]


def split_by_group(records, capacity, log):
    """Chia thành các phần <= capacity dòng, không cắt đôi một hóa đơn (nhóm theo rec['group'])."""
    groups = []
    for rec in records:
        if groups and groups[-1][0] == rec["group"]:
            groups[-1][1].append(rec)
        else:
            groups.append((rec["group"], [rec]))
    parts, cur = [], []
    for inv, grp in groups:
        if len(grp) > capacity:
            log(f"! Hóa đơn {inv} có {len(grp)} dòng, vượt {capacity} dòng - giữ nguyên trong 1 file riêng.")
            if cur:
                parts.append(cur); cur = []
            parts.append(list(grp))
            continue
        if len(cur) + len(grp) > capacity:
            parts.append(cur); cur = []
        cur.extend(grp)
    if cur:
        parts.append(cur)
    return parts


# =============================================================================
# QUY TRÌNH
# =============================================================================
def run_pipeline(source, template, out_dir, level="1", reason="", round_dong=True, save_bk=True,
                 log=print, progress=None, ask_split=None):
    if load_workbook is None:
        raise RuntimeError("Thiếu thư viện openpyxl hoặc module Cong_cu_nhap_hoa_don_thay_the.py trong thư mục modules/.")
    prog = progress or (lambda *a: None)
    level = str(level).strip().rstrip("%")
    if level not in LEVELS:
        raise ValueError(f"Mức giảm thuế không hợp lệ: {level}. Chọn một trong: {', '.join(x + '%' for x in LEVELS)}")
    source, template, out_dir = Path(source), Path(template), Path(out_dir)
    if not source.is_file():
        raise FileNotFoundError("Không tìm thấy file bảng kê thay thế giảm thuế.")
    if not template.is_file():
        raise FileNotFoundError("Không tìm thấy file mẫu hóa đơn thay thế HDBH.")
    if source.resolve() == template.resolve():
        raise ValueError("File bảng kê và file mẫu không được là cùng một file.")
    out_dir.mkdir(parents=True, exist_ok=True)
    today = date.today()
    stem = f"Mau_Thay_The_giam_thue_{level}pct_{today:%d-%m-%Y}"
    out_tpl, out_bk = out_dir / f"{stem}.xlsx", out_dir / f"{source.stem}_da_xu_ly.xlsx"
    for p in (out_tpl, out_bk):
        if p.resolve() in (source.resolve(), template.resolve()):
            raise ValueError("Thư mục kết quả trùng thư mục chứa file đầu vào có cùng tên file kết quả.")

    log(f"BƯỚC 1/3: Xử lý bảng kê - mốc giảm thuế {level}% "
        f"(Số tiền giảm thuế = (Thành tiền - Tiền chiết khấu) × 20% × {level}%)")
    prog(1, 5, "Bước 1/3: đang đọc và tính bảng kê...")
    wb, ws, hr, cols, records = read_bang_ke(source, level, round_dong, log)
    title = ws.title
    wb.close()
    tot_red = sum(_dec(r["reduce_new"]) for r in records)
    tot_all = sum(_dec(r["total_new"]) for r in records)
    log(f"Đã xử lý {len(records):,} dòng | Tổng giảm thuế: {_num(tot_red):,} | Tổng tiền: {_num(tot_all):,}")
    if save_bk:
        prog(2, 5, "Đang lưu bảng kê đã xử lý...")
        save_processed(source, title, hr, cols, records, out_bk)
        log(f"Đã lưu bảng kê đã xử lý: {out_bk.name}")

    log("BƯỚC 2/3: Copy sang file mẫu hóa đơn thay thế HDBH...")
    prog(3, 5, "Bước 2/3: đang ghi vào file mẫu...")
    sheet, tcols, first_data = read_template_layout(template, log)
    out_records = group_by_invoice(records)
    capacity = MAX_ROWS - first_data + 1
    parts = split_by_group(out_records, capacity, log)
    total_rows = first_data - 1 + len(out_records)

    log("BƯỚC 3/3: Tách file (mỗi file dưới 1000 dòng, không cắt đôi hóa đơn)...")
    prog(4, 5, "Bước 3/3: đang tách file...")
    if total_rows > MAX_ROWS and len(parts) > 1:
        if not (ask_split(total_rows) if ask_split else True):
            log(f"Bạn chọn KHÔNG tách: xuất 1 file tổng {total_rows:,} dòng.")
            parts = [out_records]
    if len(parts) > 1:
        log(f"Dữ liệu {len(out_records):,} dòng > {MAX_ROWS}: tách thành {len(parts)} file "
            f"(mỗi file tối đa {MAX_ROWS} dòng gồm {first_data - 1} dòng đầu).")
    outs = []
    for i, part in enumerate(parts, 1):
        out_i = out_tpl if len(parts) == 1 else out_dir / f"{stem}_phan_{i}.xlsx"
        first, last = write_template(template, out_i, sheet, tcols, first_data, part, reason.strip(), today)
        if last > MAX_ROWS and len(parts) > 1:
            log(f"! {out_i.name}: một hóa đơn quá {MAX_ROWS} dòng nên được giữ nguyên trong 1 file riêng.")
        log(f"  {out_i.name}: {len(part):,} dòng (dòng {first}-{last}) | {len({r['group'] for r in part})} hóa đơn")
        outs.append(out_i)
    log(f"Ngày hóa đơn: {today:%d/%m/%Y} | Lý do: {reason.strip() or '(để trống)'}")
    prog(5, 5, "Hoàn tất.")
    return len(records), outs[0], (out_bk if save_bk else None), outs


# =============================================================================
# GIAO DIỆN
# =============================================================================
def build_gui(parent):
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    from modules.ui_common import BG, BORDER, FG, ACCENT, FONT, MONO, PRIMARY
    from modules.gui_helpers import NOTE_IMPORT, PAD_X, file_field, note

    root = parent.winfo_toplevel()
    if t1 is None:
        tk.Label(parent, bg=BG, fg="#b00020", font=(FONT, 11), justify="left", wraplength=700,
                 text="Thiếu file modules/Cong_cu_nhap_hoa_don_thay_the.py - hãy chép file này vào thư mục modules/ "
                      "rồi chạy lại.").pack(padx=26, pady=30, anchor="w")
        return

    wrap = tk.Frame(parent, bg=BG)
    wrap.pack(fill="both", expand=True, padx=PAD_X, pady=10)
    default_tpl = find_default_template()
    src_var, out_var = tk.StringVar(), tk.StringVar()
    tpl_var = tk.StringVar(value=str(default_tpl) if default_tpl else "")
    level_var, reason_var = tk.StringVar(value="1"), tk.StringVar()
    round_var, save_var = tk.BooleanVar(value=True), tk.BooleanVar(value=True)
    status_var = tk.StringVar(value="Sẵn sàng. Chọn file bảng kê để bắt đầu.")
    q, state = queue.Queue(), {"running": False, "last_dir": None}

    tk.Label(wrap, text="Bảng kê thay thế giảm thuế → tính Số tiền giảm thuế + Tổng tiền → copy vào file mẫu "
                        "hóa đơn thay thế HDBH → tách file dưới 1000 dòng.",
             bg=BG, fg=FG, font=(FONT, 10), wraplength=860, justify="left").pack(anchor="w", pady=(0, 2))
    note(wrap, NOTE_IMPORT, pady=(4, 4))

    def entry(row_parent, var, **kw):
        return tk.Entry(row_parent, textvariable=var, font=(FONT, 10), relief="flat", bd=0, highlightthickness=1,
                        highlightbackground=BORDER, highlightcolor=PRIMARY, **kw)

    def field(label, var, cmd):
        file_field(wrap, label, var, cmd)

    def pick(var, title, is_dir=False, setout=False):
        def _p():
            if is_dir:
                init = out_var.get().strip() or (str(Path(src_var.get()).parent) if src_var.get() else "")
                d = filedialog.askdirectory(title=title, initialdir=init if init and Path(init).exists() else None)
            else:
                d = filedialog.askopenfilename(title=title, filetypes=[("Excel", "*.xlsx *.xlsm"), ("Tất cả file", "*.*")])
            if d:
                var.set(d)
                if setout and not out_var.get().strip():
                    out_var.set(str(Path(d).with_name(Path(d).stem + "_ket_qua")))
        return _p

    field("1. FILE BẢNG KÊ THAY THẾ GIẢM THUẾ (ĐẦU VÀO)", src_var, pick(src_var, "Chọn file bảng kê thay thế giảm thuế", setout=True))
    field("2. FILE MẪU HÓA ĐƠN THAY THẾ HDBH", tpl_var, pick(tpl_var, "Chọn file mẫu hóa đơn thay thế HDBH"))
    field("3. THƯ MỤC LƯU KẾT QUẢ (ĐẦU RA)", out_var, pick(out_var, "Chọn thư mục lưu kết quả", is_dir=True))

    box = tk.LabelFrame(wrap, text=" Tùy chọn xử lý ", bg=BG, fg=ACCENT, font=(FONT, 10, "bold"), padx=12, pady=8)
    box.pack(fill="x", pady=(12, 0))
    r1 = tk.Frame(box, bg=BG)
    r1.pack(fill="x")
    tk.Label(r1, text="Mốc giảm thuế:", bg=BG, fg=FG, font=(FONT, 10, "bold")).pack(side="left")
    for lv in LEVELS:
        tk.Radiobutton(r1, text=f"{lv}%", variable=level_var, value=lv, bg=BG, fg=FG, activebackground=BG,
                       selectcolor="white", font=(FONT, 11, "bold")).pack(side="left", padx=(14, 0))
    formula_var = tk.StringVar()

    def refresh_formula(*_):
        formula_var.set(f"Số tiền giảm thuế = (Thành tiền − Tiền chiết khấu) × 20% × {level_var.get()}%   |   "
                        "Tổng tiền = (Thành tiền − Tiền chiết khấu) − Số tiền giảm thuế")
    level_var.trace_add("write", refresh_formula)
    refresh_formula()
    tk.Label(box, textvariable=formula_var, bg=BG, fg="#5b6b85", font=(FONT, 9), wraplength=840,
             justify="left").pack(anchor="w", pady=(6, 8))
    r2 = tk.Frame(box, bg=BG)
    r2.pack(fill="x")
    tk.Label(r2, text="Lý do thay thế:", bg=BG, fg=FG, font=(FONT, 10, "bold")).pack(side="left")
    entry(r2, reason_var).pack(side="left", fill="x", expand=True, padx=(10, 0), ipady=5)
    tk.Label(box, text=f"Loại lý do thay thế luôn là: {REASON_TYPE}   |   Ngày hóa đơn: ngày chạy tool",
             bg=BG, fg="#5b6b85", font=(FONT, 9)).pack(anchor="w", pady=(6, 0))
    r3 = tk.Frame(box, bg=BG)
    r3.pack(fill="x", pady=(4, 0))
    tk.Checkbutton(r3, text="Làm tròn Số tiền giảm thuế đến đồng", variable=round_var, bg=BG, fg=FG,
                   activebackground=BG, font=(FONT, 10)).pack(side="left")
    tk.Checkbutton(r3, text="Lưu thêm file bảng kê đã xử lý", variable=save_var, bg=BG, fg=FG,
                   activebackground=BG, font=(FONT, 10)).pack(side="left", padx=(20, 0))

    pbar = ttk.Progressbar(wrap, mode="determinate", maximum=100)
    pbar.pack(fill="x", pady=(12, 4))
    tk.Label(wrap, textvariable=status_var, bg=BG, fg=FG, font=(FONT, 10), anchor="w").pack(fill="x")
    log_box = tk.Text(wrap, height=6, font=(MONO, 9), relief="flat", bd=0, highlightthickness=1,
                      highlightbackground=BORDER, highlightcolor=PRIMARY, state="disabled", wrap="none", bg="white")
    btns = tk.Frame(wrap, bg=BG)
    btns.pack(fill="x", side="bottom", pady=(0, 2))
    ttk.Button(btns, text="Thoát", style="Std.TButton", command=root.destroy).pack(side="right")
    btn_open = ttk.Button(btns, text="Mở thư mục kết quả", style="Std.TButton", state="disabled",
                          command=lambda: t1.open_folder(state["last_dir"]))
    btn_open.pack(side="right", padx=(0, 8))
    btn_start = ttk.Button(btns, text="BẮT ĐẦU XỬ LÝ", style="Start.TButton")
    btn_start.pack(side="right", padx=(0, 8))
    log_box.pack(fill="both", expand=True, pady=(6, 8))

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
                kind, a = q.get_nowait()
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
                    nrows, out_first, _bk, outs = a
                    set_running(False)
                    pbar["value"] = 100
                    status_var.set(f"Hoàn tất: đã nhập {nrows:,} dòng vào {len(outs)} file.")
                    state["last_dir"] = str(Path(out_first).parent)
                    btn_open.configure(state="normal")
                    messagebox.showinfo("Hoàn tất", f"Đã nhập {nrows:,} dòng vào {len(outs)} file.\n\n"
                                                    f"File kết quả nằm trong thư mục:\n{state['last_dir']}")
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
            messagebox.showwarning("Thiếu file", "Vui lòng chọn file bảng kê thay thế giảm thuế.")
            return
        if not tpl:
            messagebox.showwarning("Thiếu file mẫu", "Vui lòng chọn file mẫu hóa đơn thay thế HDBH.")
            return
        if not out:
            messagebox.showwarning("Thiếu nơi lưu", "Vui lòng chọn thư mục lưu kết quả.")
            return
        reason = reason_var.get().strip()
        if not reason and not messagebox.askyesno(
                "Chưa nhập lý do", "Cột 'Lý do thay thế' đang để trống.\nVẫn tiếp tục xử lý?"):
            return
        level, rnd, save = level_var.get(), round_var.get(), save_var.get()
        existing = [n for n in (f"Mau_Thay_The_giam_thue_{level}pct_{date.today():%d-%m-%Y}.xlsx",
                                f"Mau_Thay_The_giam_thue_{level}pct_{date.today():%d-%m-%Y}_phan_1.xlsx",
                                f"{Path(src).stem}_da_xu_ly.xlsx") if (Path(out) / n).exists()]
        if existing and not messagebox.askyesno("Ghi đè?", "Thư mục kết quả đã có file:\n" + "\n".join(existing)
                                                 + "\nGhi đè các file này?"):
            return
        log_box.configure(state="normal")
        log_box.delete("1.0", "end")
        log_box.configure(state="disabled")
        btn_open.configure(state="disabled")
        set_running(True)
        pbar["value"] = 5
        status_var.set("Đang xử lý... Vui lòng chờ.")

        def ask_split(total):
            holder = {"event": threading.Event(), "answer": True}
            q.put(("ask", (total, holder)))
            holder["event"].wait()
            return holder["answer"]

        def worker():
            try:
                res = run_pipeline(src, tpl, out, level, reason, rnd, save,
                                   log=lambda m: q.put(("log", m)),
                                   progress=lambda d, t, m: q.put(("progress", (d, t, m))), ask_split=ask_split)
                q.put(("done", res))
            except PermissionError:
                q.put(("error", "Không ghi được file. Hãy đóng các file Excel đang mở trong thư mục kết quả "
                                "(hoặc chọn thư mục khác) rồi thử lại."))
            except Exception as ex:                     # noqa: BLE001
                q.put(("error", str(ex) if isinstance(ex, (ValueError, FileNotFoundError))
                       else f"{ex}\n\nChi tiết:\n{traceback.format_exc()}"))

        threading.Thread(target=worker, daemon=True).start()

    btn_start.configure(command=start)
    root.after(100, poll)
