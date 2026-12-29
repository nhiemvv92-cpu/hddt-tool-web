#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
CÔNG CỤ THAY THẾ HÀNG LOẠT  -  by Em Cường

Gồm 2 module (2 tab):
  1) Thay thế hàng loạt 1 mức thuế      -> chính là tool "Cong_cu_nhap_hoa_don_thay_the.py" (giữ nguyên, không sửa)
  2) Thay thế hàng loạt nhiều mức thuế  -> mới: mức thuế lấy theo từng hàng hóa từ "File hàng hóa đã thiết lập thuế"

Module 2:
  - Với mỗi dòng Bảng kê, tra "File hàng hóa đã thiết lập thuế" theo thứ tự ưu tiên (thỏa điều kiện nào thì copy
    luôn, bỏ qua các điều kiện dưới):
        1. "Tên hàng trên hóa đơn điện tử" = "Tên hàng" của Bảng kê
        2. "Tên hàng"                    = "Tên hàng" của Bảng kê
        3. "Mã hàng"                     = "Mã hàng" của Bảng kê
    So khớp không phân biệt hoa/thường, khoảng trắng, dấu câu. Dòng file hàng hóa không có VAT thì bỏ qua.
  - Trùng nhau -> copy cột "VAT (%)" vào cột "% VAT" của Mau Thay The.
  - Tiền VAT  = Thành tiền / 100 * % VAT
  - Tổng tiền = Thành tiền + Tiền VAT
  - Các trường còn lại, Lý do thay thế, Loại lý do, tách file <1000 dòng: giống module 1.
  - Hàng không khớp / không có VAT: hiện thông báo hỏi có bổ sung mức thuế mặc định không (0, 5, 8, 10, KCT,
    KKKNT). Chọn Có -> áp mức đó; chọn Không -> để trống % VAT, Tiền VAT, Tổng tiền và ghi vào file
    "Hang_chua_khop_thue_<ngày>.txt".

Chạy:
  python Cong_cu_thay_the_hang_loat.py                        -> mở giao diện 2 tab
  python Cong_cu_thay_the_hang_loat.py 1 bangke.xlsx [mau.xlsx] [thu_muc_ra] [--vat 8] [--reason "..."] [--no-split]
  python Cong_cu_thay_the_hang_loat.py 2 bangke.xlsx hanghoa.xlsx [mau.xlsx] [thu_muc_ra] [--reason "..."] [--default-vat 8] [--no-split]

Cần để file Cong_cu_nhap_hoa_don_thay_the.py cùng thư mục với file này (hoặc đóng gói chung thành .exe).
Yêu cầu: Python 3.10+ và openpyxl  (pip install openpyxl)
"""
import os
import queue
import re
import sys
import threading
import traceback
from datetime import date
from decimal import Decimal, InvalidOperation
from pathlib import Path

HERE = Path(getattr(sys, "_MEIPASS", None) or Path(__file__).resolve().parent)
if str(HERE) not in sys.path:
    sys.path.insert(0, str(HERE))
if getattr(sys, "frozen", False) and str(Path(sys.executable).resolve().parent) not in sys.path:
    sys.path.insert(0, str(Path(sys.executable).resolve().parent))

try:
    from modules import Cong_cu_nhap_hoa_don_thay_the as t1   # module 1 - giữ nguyên, đặt trong thư mục modules/
except ImportError:
    t1 = None

APP_TITLE = "Công cụ thay thế hàng loạt by Em Cường"
load_workbook = t1.load_workbook if t1 else None

# Thứ tự ưu tiên tham chiếu trong "File hàng hóa": điều kiện nào thỏa thì copy luôn, bỏ qua các điều kiện dưới
PRIORITY = [
    ("einv", "Tên hàng trên hóa đơn điện tử", ["Tên hàng trên hóa đơn điện tử"], "prod_name"),
    ("name", "Tên hàng", ["Tên hàng", "Tên hàng hóa", "Tên hàng hóa, dịch vụ"], "prod_name"),
    ("code", "Mã hàng", ["Mã hàng"], "prod_code"),
]
VAT_HEADERS = ["VAT (%)", "VAT%", "% VAT", "VAT", "Thuế suất", "Thuế GTGT"]


# =============================================================================
# MODULE 2 - ĐỌC FILE HÀNG HÓA ĐÃ THIẾT LẬP THUẾ
# =============================================================================
def key(s):
    """Khóa so khớp: bỏ hoa/thường, khoảng trắng, dấu câu (giữ chữ có dấu tiếng Việt)."""
    return re.sub(r"[\W_]+", "", str(s if s is not None else "").casefold())


def parse_vat(v):
    """Trả về (nhãn trong danh sách % VAT của mẫu, thuế suất Decimal hoặc None, hợp lệ?)."""
    if v is None or (isinstance(v, str) and not v.strip()):
        return None
    if isinstance(v, bool):
        return "INVALID"
    if isinstance(v, (int, float, Decimal)):
        d = Decimal(str(v))
        if 0 < d < 1:               # ô định dạng % đọc ra 0.08 -> 8
            d *= 100
    else:
        t = str(v).strip().replace(",", ".")
        k = key(t)
        if k in ("kct", "khôngchịuthuế"):
            return ("Không chịu thuế", Decimal(0))
        if k in ("kkknt", "khôngkêkhaitínhnộpthuế"):
            return ("Không kê khai tính nộp thuế", Decimal(0))
        try:
            d = Decimal(t.replace("%", "").strip())
        except InvalidOperation:
            return "INVALID"
    if d in (0, 5, 8, 10):
        return (f"{int(d)}%", d)
    return "INVALID"


def read_goods_file(path, log):
    """Đọc file hàng hóa -> {"einv": {...}, "name": {...}, "code": {...}}; mỗi dict: khóa -> (nhãn VAT, thuế suất).
    Chỉ nhận các dòng có VAT hợp lệ nên hàng không có VAT sẽ tự rơi xuống điều kiện kế tiếp."""
    wb = load_workbook(path, data_only=True, read_only=True)
    vat_keys = [key(h) for h in VAT_HEADERS]
    hdr = {pk: [key(h) for h in names] for pk, _, names, _ in PRIORITY}
    found = None
    for ws in wb.worksheets:
        for ri, row in enumerate(ws.iter_rows(min_row=1, max_row=30, values_only=True), 1):
            hk = [key(c) for c in row]
            vcol = next((hk.index(k) for k in vat_keys if k in hk), None)
            cols = {}
            for pk, ks in hdr.items():
                for k in ks:
                    if k in hk:
                        cols[pk] = hk.index(k)
                        break
            if cols and vcol is not None:
                found = (ws, ri, cols, vcol)
                break
        if found:
            break
    if not found:
        wb.close()
        raise ValueError("File hàng hóa phải có cột \"VAT (%)\" và ít nhất một cột: "
                         "\"Tên hàng trên hóa đơn điện tử\", \"Tên hàng\" hoặc \"Mã hàng\".")
    ws, hr, cols, vcol = found
    maps = {pk: {} for pk, *_ in PRIORITY}
    conflicts, invalid, rows = 0, {}, 0
    for row in ws.iter_rows(min_row=hr + 1, values_only=True):
        vat = row[vcol] if vcol < len(row) else None
        parsed = parse_vat(vat)
        if parsed is None:
            continue
        rows += 1
        for pk, ci in cols.items():
            val = row[ci] if ci < len(row) else None
            if val in (None, ""):
                continue
            if parsed == "INVALID":
                invalid.setdefault((pk, key(val)), (str(val), vat))
                continue
            k = key(val)
            if k in maps[pk] and maps[pk][k] != parsed:
                conflicts += 1
                continue
            maps[pk].setdefault(k, parsed)
    wb.close()
    used = ", ".join(f"{lab} ({len(maps[pk]):,})" for pk, lab, _, _ in PRIORITY if pk in cols)
    log(f"File hàng hóa (sheet '{ws.title}'): {rows:,} dòng có VAT. Cột tham chiếu theo thứ tự ưu tiên: {used}.")
    if conflicts:
        log(f"! {conflicts} giá trị tham chiếu xuất hiện nhiều lần với mức VAT khác nhau - lấy mức đầu tiên gặp.")
    if invalid:
        ex = ", ".join(f"{n} ({v})" for n, v in list(invalid.values())[:5])
        log(f"! {len(invalid)} dòng có VAT không hợp lệ (chỉ nhận 0, 5, 8, 10, KCT, KKKNT) và bị bỏ qua: {ex}")
    if not any(maps.values()):
        raise ValueError("File hàng hóa không có dòng nào có mức VAT hợp lệ kèm tên hàng/mã hàng.")
    return maps


def lookup_vat(maps, rec):
    """Tra mức thuế theo thứ tự ưu tiên. Trả về (kết quả, tên điều kiện) hoặc (None, None)."""
    for pk, lab, _, field in PRIORITY:
        v = rec.get(field)
        if v in (None, "") or pk not in maps:
            continue
        hit = maps[pk].get(key(v))
        if hit:
            return hit, pk
    return None, None


def write_stats(path, records, hits, default, today):
    """Xuất file thống kê: hóa đơn khớp hoàn toàn / chưa khớp (còn trống VAT) và tỷ lệ khớp."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    inv = {}
    for idx, rec in enumerate(records):
        d = inv.setdefault(rec["invoice"], {"series": rec["series"], "number": rec["number"],
                                            "lines": 0, "hit": 0, "miss": []})
        d["lines"] += 1
        if idx in hits:
            d["hit"] += 1
        else:
            d["miss"].append(rec)
    full = [k for k, d in inv.items() if d["hit"] == d["lines"]]
    none = [k for k, d in inv.items() if d["hit"] == 0]
    part = [k for k in inv if k not in full and k not in none]
    n_lines, n_hit = len(records), len(hits)
    pct = lambda a, b: (a / b) if b else 0

    wb = Workbook()
    head_fill = PatternFill("solid", fgColor="1F3A63")
    head_font = Font(bold=True, color="FFFFFF")
    green, amber, red = (PatternFill("solid", fgColor=c) for c in ("DFF3E3", "FFF1CC", "F9D6D5"))

    def header(ws, row, titles):
        for i, t in enumerate(titles, 1):
            c = ws.cell(row, i, t)
            c.fill, c.font = head_fill, head_font
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # --- Tổng hợp ---
    ws = wb.active
    ws.title = "Tổng hợp"
    ws["A1"] = f"THỐNG KÊ KHỚP MỨC THUẾ - ngày {today:%d/%m/%Y}"
    ws["A1"].font = Font(bold=True, size=14)
    header(ws, 3, ["Chỉ tiêu", "Số lượng", "Tỷ lệ"])
    rows = [
        ("Tổng số hóa đơn", len(inv), None),
        ("Hóa đơn KHỚP HOÀN TOÀN (mọi dòng đều có VAT từ File hàng hóa)", len(full), pct(len(full), len(inv))),
        ("Hóa đơn khớp một phần (còn dòng trống VAT)", len(part), pct(len(part), len(inv))),
        ("Hóa đơn CHƯA KHỚP (không dòng nào có VAT từ File hàng hóa)", len(none), pct(len(none), len(inv))),
        ("Tổng số dòng hàng hóa", n_lines, None),
        ("Dòng khớp", n_hit, pct(n_hit, n_lines)),
        ("Dòng chưa khớp", n_lines - n_hit, pct(n_lines - n_hit, n_lines)),
    ]
    for i, (a, b, c) in enumerate(rows, 4):
        ws.cell(i, 1, a); ws.cell(i, 2, b)
        if c is not None:
            ws.cell(i, 3, c).number_format = "0.00%"
    ws["A12"] = "TỶ LỆ KHỚP CỦA TỔNG CÁC HÓA ĐƠN (khớp hoàn toàn / tổng hóa đơn)"
    ws["A12"].font = Font(bold=True)
    ws["C12"] = pct(len(full), len(inv))
    ws["C12"].number_format = "0.00%"
    ws["C12"].font = Font(bold=True, size=13)
    ws["A13"] = "Tỷ lệ khớp theo dòng hàng hóa"
    ws["C13"] = pct(n_hit, n_lines)
    ws["C13"].number_format = "0.00%"
    if n_lines - n_hit:
        ws["A15"] = ("Các dòng chưa khớp: " + (f"đã áp mức thuế mặc định {default[2]}" if default
                                               else "để trống % VAT, Tiền VAT, Tổng tiền"))
    ws.column_dimensions["A"].width = 70
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 12

    # --- Chi tiết hóa đơn ---
    ws2 = wb.create_sheet("Chi tiết hóa đơn")
    titles = ["Mã hóa đơn", "Ký hiệu", "Số hóa đơn", "Số dòng", "Dòng khớp", "Dòng chưa khớp", "Tình trạng",
              "Tình trạng VAT của dòng chưa khớp", "Hàng hóa chưa khớp"]
    header(ws2, 1, titles)
    order = {"Chưa khớp": 0, "Khớp một phần": 1, "Khớp hoàn toàn": 2}
    out = []
    for k, d in inv.items():
        st = "Khớp hoàn toàn" if k in full else ("Chưa khớp" if k in none else "Khớp một phần")
        vs = "" if st == "Khớp hoàn toàn" else (f"Đã áp mức mặc định {default[2]}" if default else "Còn trống VAT")
        names = "; ".join(dict.fromkeys(str(r["prod_name"]) for r in d["miss"]))
        out.append((order[st], [k, d["series"], d["number"], d["lines"], d["hit"], d["lines"] - d["hit"], st, vs, names]))
    out.sort(key=lambda x: x[0])
    for i, (o, row) in enumerate(out, 2):
        for j, v in enumerate(row, 1):
            ws2.cell(i, j, v)
        fill = (red, amber, green)[o]
        ws2.cell(i, 7).fill = fill
    for col, w in zip("ABCDEFGHI", (30, 12, 12, 9, 11, 14, 17, 30, 70)):
        ws2.column_dimensions[col].width = w
    ws2.freeze_panes = "A2"
    ws2.auto_filter.ref = f"A1:I{max(2, len(out) + 1)}"

    # --- Hàng chưa khớp ---
    ws3 = wb.create_sheet("Hàng chưa khớp")
    header(ws3, 1, ["Tên hàng", "Mã hàng", "Số dòng", "Số hóa đơn"])
    agg = {}
    for idx, rec in enumerate(records):
        if idx in hits:
            continue
        a = agg.setdefault((str(rec["prod_name"]), str(rec["prod_code"] or "")), [0, set()])
        a[0] += 1
        a[1].add(rec["invoice"])
    for i, ((n, c), (cnt, invs)) in enumerate(sorted(agg.items(), key=lambda x: -x[1][0]), 2):
        for j, v in enumerate((n, c, cnt, len(invs)), 1):
            ws3.cell(i, j, v)
    for col, w in zip("ABCD", (60, 18, 10, 12)):
        ws3.column_dimensions[col].width = w
    ws3.freeze_panes = "A2"
    wb.save(path)
    return {"invoices": len(inv), "full": len(full), "part": len(part), "none": len(none),
            "lines": n_lines, "hit": n_hit}


# =============================================================================
# MODULE 2 - QUY TRÌNH
# =============================================================================
def run_pipeline_multi(source, template, goods, out_dir, reason="", save_processed=True,
                       log=print, progress=None, ask_split=None, ask_default=None, default_vat=None):
    if load_workbook is None:
        raise RuntimeError("Thiếu thư viện openpyxl. Cài bằng lệnh: pip install openpyxl")
    prog = progress or (lambda *a: None)
    source, template, goods, out_dir = Path(source), Path(template), Path(goods), Path(out_dir)
    if not source.is_file():
        raise FileNotFoundError("Không tìm thấy file Bảng kê.")
    if not goods.is_file():
        raise FileNotFoundError("Không tìm thấy \"File hàng hóa đã thiết lập thuế\".")
    if not template.is_file():
        raise FileNotFoundError("Không tìm thấy file mẫu 'Mau Thay The'. Hãy đặt file cùng thư mục với "
                                "chương trình hoặc chọn lại.")
    if len({source.resolve(), template.resolve(), goods.resolve()}) < 3:
        raise ValueError("Bảng kê, file hàng hóa và file mẫu phải là 3 file khác nhau.")
    out_dir.mkdir(parents=True, exist_ok=True)
    today = date.today()
    out_tpl = out_dir / f"Mau_Thay_The_da_nhap_{today:%d-%m-%Y}.xlsx"
    out_bk = out_dir / f"{source.stem}_da_xu_ly.xlsx"
    out_miss = out_dir / f"Hang_chua_khop_thue_{today:%d-%m-%Y}.txt"
    out_stats = out_dir / f"Thong_ke_khop_thue_{today:%d-%m-%Y}.xlsx"
    for p in (out_tpl, out_bk):
        if p.resolve() in (source.resolve(), template.resolve(), goods.resolve()):
            raise ValueError("Thư mục kết quả không được trùng thư mục chứa file đầu vào có cùng tên file kết quả.")

    log("BƯỚC 1/3: Đọc File hàng hóa đã thiết lập thuế...")
    prog(1, 5, "Bước 1/3: đang đọc file hàng hóa...")
    vat_map = read_goods_file(goods, log)

    log("BƯỚC 2/3: Xử lý Bảng kê theo mức thuế từng hàng hóa...")
    prog(2, 5, "Bước 2/3: đang xử lý Bảng kê...")
    wb, ws, cols, records = t1.read_bang_ke(source, "0", log)
    title = ws.title
    wb.close()

    # --- tra mức thuế theo thứ tự ưu tiên ---
    hits = {}
    for idx, rec in enumerate(records):
        hit, how = lookup_vat(vat_map, rec)
        if hit:
            hits[idx] = (hit, how)
    n_hit = {pk: sum(1 for _, h in hits.values() if h == pk) for pk, *_ in PRIORITY}
    log("Khớp theo: " + " | ".join(f"{lab}: {n_hit[pk]:,} dòng" for pk, lab, _, _ in PRIORITY))
    unmatched = [idx for idx in range(len(records)) if idx not in hits]
    n_names = len({key(records[i]["prod_name"]) for i in unmatched})

    default = None                      # (nhãn, thuế suất)
    choice = default_vat
    if unmatched:
        if choice is None and ask_default:
            choice = ask_default(len(unmatched), n_names)
        if choice:
            choice = str(choice).strip().upper() if str(choice).strip().upper() in ("KCT", "KKKNT") else str(choice).strip()
            if choice not in t1.VAT_CHOICES:
                raise ValueError(f"Mức thuế mặc định không hợp lệ: {choice}")
            default = (t1.VAT_LABEL[choice], Decimal(choice) if choice.isdigit() else Decimal(0), choice)
            log(f"{len(unmatched):,} dòng không khớp/không có VAT → áp mức thuế mặc định: {choice}")
        else:
            log(f"{len(unmatched):,} dòng không khớp/không có VAT → để trống % VAT, Tiền VAT, Tổng tiền.")

    bk_records, missing, matched = [], {}, 0
    for idx, rec in enumerate(records):
        base = t1.dec(rec["amount"]) - t1.dec(rec["disc"])
        hit = hits[idx][0] if idx in hits else (default[:2] if default else None)
        bk = dict(rec)
        if hit:
            label, rate = hit
            vat = base / Decimal(100) * rate
            total = base + vat
            rec.update(vat_rate_new=label, vat_new=t1.num(vat), total_new=t1.num(total))
            bk.update(vat_rate_new=(int(rate) if label.endswith("%") else
                                    ("KCT" if label == "Không chịu thuế" else "KKKNT")),
                      vat_new=t1.num(vat), total_new=t1.num(total))
            matched += 1
        else:
            rec.update(vat_rate_new="", vat_new=None, total_new=None)
            missing.setdefault(key(rec["prod_name"]), [str(rec["prod_name"]), 0])[1] += 1
            bk.update(vat_rate_new=rec["vat_rate"], vat_new=rec["vat_amt"], total_new=rec["total"])
        bk_records.append(bk)
    log(f"Đã xử lý {len(records):,} dòng: {matched:,} dòng đã có mức thuế, "
        f"{len(records) - matched:,} dòng để trống ({len(missing)} tên hàng).")
    tot_vat = sum((t1.dec(r["vat_new"]) for r in records if r["vat_new"] is not None), Decimal(0))
    tot_all = sum((t1.dec(r["total_new"]) for r in records if r["total_new"] is not None), Decimal(0))
    log(f"Tổng tiền thuế GTGT: {t1.num(tot_vat):,} | Tổng tiền (các dòng có thuế): {t1.num(tot_all):,}")
    st = write_stats(out_stats, records, hits, default, today)
    log(f"Thống kê: {st['invoices']:,} hóa đơn | khớp hoàn toàn {st['full']:,} "
        f"({st['full'] / st['invoices']:.2%}) | khớp một phần {st['part']:,} | chưa khớp {st['none']:,} | "
        f"khớp theo dòng {st['hit'] / st['lines']:.2%}")
    log(f"Đã xuất file thống kê: {out_stats.name}")
    if missing:
        with open(out_miss, "w", encoding="utf-8-sig") as f:
            f.write("Các hàng hóa trong Bảng kê KHÔNG khớp (tên hàng trên HĐĐT / tên hàng / mã hàng) hoặc không có VAT trong File hàng hóa\n"
                    "(các cột % VAT, Tiền VAT, Tổng tiền của những dòng này đang để trống)\n\n")
            for name, n in missing.values():
                f.write(f"{name}\t({n} dòng)\n")
        shown = "; ".join(n for n, _ in list(missing.values())[:5])
        log(f"! Hàng chưa khớp: {shown}{' ...' if len(missing) > 5 else ''}")
        log(f"  Danh sách đầy đủ: {out_miss.name}")
    if save_processed:
        prog(3, 5, "Đang lưu Bảng kê đã xử lý...")
        t1.save_processed_bang_ke(source, title, cols, bk_records, out_bk)
        log(f"Đã lưu Bảng kê đã xử lý: {out_bk.name}")

    log("BƯỚC 3/3: Copy sang file mẫu Mau Thay The...")
    prog(4, 5, "Bước 3/3: đang ghi vào file mẫu...")
    for lab in {r["vat_rate_new"] for r in records}:      # nhãn % VAT hợp lệ cho bộ ghi của module 1
        t1.VAT_LABEL.setdefault(lab, lab)
    _, first_data, _ = t1.read_template_layout(template, log)
    capacity = t1.MAX_ROWS_WARN - first_data + 1
    parts = t1.split_records(records, capacity, log)
    total_rows = first_data - 1 + len(records)
    if total_rows > t1.MAX_ROWS_WARN and len(parts) > 1:
        if not (ask_split(total_rows) if ask_split else True):
            log(f"Bạn chọn KHÔNG tách: xuất 1 file tổng {total_rows:,} dòng.")
            parts = [records]
    if len(parts) > 1:
        log(f"Dữ liệu {len(records):,} dòng > {t1.MAX_ROWS_WARN}: tách thành {len(parts)} file "
            f"(mỗi file tối đa {t1.MAX_ROWS_WARN} dòng gồm {first_data - 1} dòng đầu, không cắt đôi hóa đơn).")
    outs = []
    for i, part in enumerate(parts, 1):
        out_i = out_tpl if len(parts) == 1 else out_dir / f"Mau_Thay_The_da_nhap_{today:%d-%m-%Y}_phan_{i}.xlsx"
        first, last = t1.write_template(template, out_i, part, reason.strip(), today, log)
        log(f"  {out_i.name}: {len(part):,} dòng (dòng {first}-{last}) | {len({r['invoice'] for r in part})} hóa đơn")
        outs.append(out_i)
    log(f"Ngày hóa đơn: {today:%d/%m/%Y} | Lý do: {reason.strip() or '(để trống)'}")
    prog(5, 5, "Hoàn tất.")
    return len(records), outs[0], (out_bk if save_processed else None), len(records) - matched, st


# =============================================================================
# GIAO DIỆN 2 TAB
# =============================================================================
def build_gui(parent):
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    from modules.ui_common import BG, FG, ACCENT, NOTE_BG, FONT, MONO, BORDER, PRIMARY
    from modules.gui_helpers import NB_PAD, NOTE_IMPORT, PAD_X, file_field, note

    root = parent.winfo_toplevel()
    if t1 is None:
        tk.Label(parent, bg=BG, fg="#b00020", font=(FONT, 11), justify="left", wraplength=700,
                 text="Thiếu file modules/Cong_cu_nhap_hoa_don_thay_the.py (module 'Thay thế hàng loạt 1 mức thuế').\n"
                      "Hãy chép file này vào thư mục modules/ rồi chạy lại.").pack(padx=26, pady=30, anchor="w")
        return
    nb = ttk.Notebook(parent)
    nb.pack(fill="both", expand=True, padx=NB_PAD, pady=(6, 8))

    default_tpl = next((t1.app_dir() / n for n in t1.TEMPLATE_NAMES if (t1.app_dir() / n).is_file()), None)

    def ask_default_dialog(nrows, nnames):
        """Hỏi có bổ sung mức thuế mặc định cho hàng không khớp / không có VAT không. Trả về mức thuế hoặc None."""
        if not messagebox.askyesno(
                "Hàng hóa chưa có mức thuế",
                f"Có {nrows:,} dòng hàng hóa ({nnames:,} tên hàng) không khớp hoặc không có VAT trong "
                "File hàng hóa đã thiết lập thuế.\n\n"
                "Bạn có muốn bổ sung mức thuế mặc định cho các hàng hóa này không?\n\n"
                "• Có (Yes): chọn mức thuế mặc định\n"
                "• Không (No): để trống % VAT, Tiền VAT, Tổng tiền"):
            return None
        dlg = tk.Toplevel(root)
        dlg.title("Chọn mức thuế mặc định")
        dlg.configure(bg=BG)
        dlg.transient(root)
        dlg.resizable(False, False)
        tk.Label(dlg, text="Chọn mức thuế mặc định cho các hàng hóa chưa có thuế:", bg=BG, fg=FG,
                 font=(FONT, 10, "bold")).pack(padx=20, pady=(16, 8))
        var = tk.StringVar(value=t1.DEFAULT_VAT)
        ttk.Combobox(dlg, textvariable=var, values=t1.VAT_CHOICES, state="readonly", width=10,
                     font=(FONT, 11)).pack(pady=(0, 12))
        result = {"v": None}

        def ok():
            result["v"] = var.get()
            dlg.destroy()
        ttk.Button(dlg, text="Đồng ý", style="Std.TButton", command=ok).pack(pady=(0, 16))
        dlg.protocol("WM_DELETE_WINDOW", ok)
        dlg.grab_set()
        root.wait_window(dlg)
        return result["v"]

    def build_tab(mode):
        multi = mode == 2
        tab = tk.Frame(nb, bg=BG)
        nb.add(tab, text="  Thay thế hàng loạt nhiều mức thuế  " if multi else "  Thay thế hàng loạt 1 mức thuế  ")
        wrap = tk.Frame(tab, bg=BG)
        wrap.pack(fill="both", expand=True, padx=PAD_X, pady=10)

        src_var, goods_var, out_var = tk.StringVar(), tk.StringVar(), tk.StringVar()
        tpl_var = tk.StringVar(value=str(default_tpl) if default_tpl else "")
        vat_var = tk.StringVar(value=t1.DEFAULT_VAT)
        reason_var, save_var = tk.StringVar(), tk.BooleanVar(value=True)
        status_var = tk.StringVar(value="Sẵn sàng. Chọn file Bảng kê để bắt đầu.")
        q, state = queue.Queue(), {"running": False, "last_dir": None}

        tk.Label(wrap, text=("Bảng kê + File hàng hóa đã thiết lập thuế → mỗi hàng hóa một mức thuế → Mau Thay The."
                             if multi else
                             "Bảng kê → đặt 1 mức thuế cho toàn bộ hàng hóa → Mau Thay The."),
                 bg=BG, fg=FG, font=(FONT, 10)).pack(anchor="w", pady=(0, 2))
        note(wrap, NOTE_IMPORT, pady=(4, 4))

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

        field("1. FILE BẢNG KÊ (ĐẦU VÀO)", src_var, pick(src_var, "Chọn file Bảng kê", setout=True))
        n = 2
        if multi:
            field("2. FILE HÀNG HÓA ĐÃ THIẾT LẬP THUẾ", goods_var, pick(goods_var, "Chọn File hàng hóa đã thiết lập thuế"))
            n = 3
        field(f"{n}. FILE MẪU THAY THẾ TẢI XUỐNG TỪ PHẦN MỀM", tpl_var, pick(tpl_var, "Chọn file mẫu Mau Thay The"))
        field(f"{n + 1}. THƯ MỤC LƯU KẾT QUẢ (ĐẦU RA)", out_var, pick(out_var, "Chọn thư mục lưu kết quả", is_dir=True))

        box = tk.LabelFrame(wrap, text=" Tùy chọn xử lý ", bg=BG, fg=ACCENT, font=(FONT, 10, "bold"), padx=12, pady=8)
        box.pack(fill="x", pady=(12, 0))
        if multi:
            tk.Label(box, text="Mức thuế lấy theo từng hàng hóa trong \"File hàng hóa đã thiết lập thuế\" "
                               "(ưu tiên: Tên hàng trên hóa đơn điện tử → Tên hàng → Mã hàng).\nTiền VAT = Thành tiền / 100 × % VAT   |   "
                               "Tổng tiền = Thành tiền + Tiền VAT",
                     bg=BG, fg="#5b6b85", font=(FONT, 9), justify="left").pack(anchor="w", pady=(0, 8))
        else:
            r1 = tk.Frame(box, bg=BG)
            r1.pack(fill="x")
            tk.Label(r1, text="Chọn thuế suất mặc định cho toàn bộ hàng hóa:", bg=BG, fg=FG,
                     font=(FONT, 10, "bold")).pack(side="left")
            ttk.Combobox(r1, textvariable=vat_var, values=t1.VAT_CHOICES, state="readonly", width=8,
                         font=(FONT, 11)).pack(side="left", padx=(10, 0))
            tk.Label(box, text="0, KCT, KKKNT → Tiền thuế GTGT = 0   |   5, 8, 10 → Tiền thuế GTGT = "
                               "(Thành tiền − Tiền chiết khấu) / 100 × Thuế suất",
                     bg=BG, fg="#5b6b85", font=(FONT, 9)).pack(anchor="w", pady=(4, 8))
        r2 = tk.Frame(box, bg=BG)
        r2.pack(fill="x")
        tk.Label(r2, text="Lý do thay thế:", bg=BG, fg=FG, font=(FONT, 10, "bold")).pack(side="left")
        tk.Entry(r2, textvariable=reason_var, font=(FONT, 10), relief="flat", bd=0, highlightthickness=1, highlightbackground=BORDER, highlightcolor=PRIMARY).pack(
            side="left", fill="x", expand=True, padx=(10, 0), ipady=5)
        tk.Label(box, text=f"Loại lý do thay thế luôn là: {t1.REASON_TYPE}", bg=BG, fg="#5b6b85",
                 font=(FONT, 9)).pack(anchor="w", pady=(6, 0))
        tk.Checkbutton(box, text="Lưu thêm file Bảng kê đã xử lý", variable=save_var, bg=BG, fg=FG,
                       activebackground=BG, font=(FONT, 10)).pack(anchor="w", pady=(6, 0))

        pbar = ttk.Progressbar(wrap, mode="determinate", maximum=100)
        pbar.pack(fill="x", pady=(12, 4))
        tk.Label(wrap, textvariable=status_var, bg=BG, fg=FG, font=(FONT, 10), anchor="w").pack(fill="x")
        log_box = tk.Text(wrap, height=7, font=(MONO, 9), relief="flat", bd=0, highlightthickness=1, highlightbackground=BORDER, highlightcolor=PRIMARY, state="disabled", wrap="none", bg="white")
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
                    elif kind == "askvat":
                        nrows, nnames, holder = a
                        holder["answer"] = ask_default_dialog(nrows, nnames)
                        holder["event"].set()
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
                        nrows, out_first = a[0], a[1]
                        miss = a[3] if len(a) > 3 else 0
                        st = a[4] if len(a) > 4 else None
                        set_running(False)
                        pbar["value"] = 100
                        status_var.set(f"Hoàn tất: đã nhập {nrows:,} dòng vào file mẫu.")
                        state["last_dir"] = str(Path(out_first).parent)
                        btn_open.configure(state="normal")
                        msg = f"Đã nhập {nrows:,} dòng.\n\nFile kết quả nằm trong thư mục:\n{state['last_dir']}"
                        if st:
                            msg += (f"\n\nThống kê: {st['full']:,}/{st['invoices']:,} hóa đơn khớp hoàn toàn "
                                    f"({st['full'] / st['invoices']:.2%}).\nXem file Thong_ke_khop_thue_*.xlsx.")
                        if miss:
                            messagebox.showwarning("Hoàn tất - còn hàng chưa khớp thuế", msg +
                                                   f"\n\nCó {miss:,} dòng hàng hóa KHÔNG tìm thấy trong File hàng hóa "
                                                   "đã thiết lập thuế (để trống % VAT).\nXem file Hang_chua_khop_thue_*.txt.")
                        else:
                            messagebox.showinfo("Hoàn tất", msg)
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
            src, tpl, out, gds = (v.get().strip().strip('"') for v in (src_var, tpl_var, out_var, goods_var))
            if not src:
                messagebox.showwarning("Thiếu file", "Vui lòng chọn file Bảng kê.")
                return
            if multi and not gds:
                messagebox.showwarning("Thiếu file", "Vui lòng chọn \"File hàng hóa đã thiết lập thuế\".")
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
            today = date.today()
            names = [f"Mau_Thay_The_da_nhap_{today:%d-%m-%Y}.xlsx", f"Mau_Thay_The_da_nhap_{today:%d-%m-%Y}_phan_1.xlsx",
                     f"{Path(src).stem}_da_xu_ly.xlsx"]
            existing = [x for x in names if (Path(out) / x).exists()]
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
                q.put(("ask", (total, holder)))
                holder["event"].wait()
                return holder["answer"]

            def ask_default(nrows, nnames):
                holder = {"event": threading.Event(), "answer": None}
                q.put(("askvat", (nrows, nnames, holder)))
                holder["event"].wait()
                return holder["answer"]

            def worker():
                kw = dict(log=lambda m: q.put(("log", m)),
                          progress=lambda d, t, m: q.put(("progress", (d, t, m))), ask_split=ask_split)
                try:
                    if multi:
                        res = run_pipeline_multi(src, tpl, gds, out, reason, save, ask_default=ask_default, **kw)
                    else:
                        res = t1.run_pipeline(src, tpl, out, vat, reason, save, **kw)
                    q.put(("done", res))
                except PermissionError:
                    q.put(("error", "Không ghi được file. Hãy đóng các file Excel đang mở trong thư mục "
                                    "kết quả (hoặc chọn thư mục khác) rồi thử lại."))
                except Exception as ex:
                    q.put(("error", str(ex) if isinstance(ex, (ValueError, FileNotFoundError))
                           else f"{ex}\n\nChi tiết:\n{traceback.format_exc()}"))

            threading.Thread(target=worker, daemon=True).start()

        btn_start.configure(command=start)
        root.after(100, poll)

    build_tab(1)
    build_tab(2)
