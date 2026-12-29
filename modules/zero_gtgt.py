# -*- coding: utf-8 -*-
"""Lõi xử lý: Thay thế hàng loạt hóa đơn GTGT về = 0 (không có giao diện; giao diện nằm trong zero_tool_gui.py)."""
from datetime import date
from pathlib import Path


from . import hddt_core as t1   # dùng lại phần đọc Bảng kê, ghi file mẫu, tách file

APP_TITLE = "THAY THẾ HÀNG LOẠT ĐƠN VỀ = 0 by Em Cường"
load_workbook = t1.load_workbook

# Cột của Bảng kê sẽ đưa về 0 (khóa trong t1.SRC_ALIASES)
ZERO_KEYS = ["qty", "amount", "disc_rate", "disc", "vat_rate", "vat_amt", "total"]


def zero_records(records):
    """Đưa các trường về 0, giữ nguyên Đơn giá và mọi trường còn lại."""
    for rec in records:
        for k in ZERO_KEYS:
            rec[k] = 0
        rec.update(base=0, vat_new=0, total_new=0, vat_rate_new=0)      # % VAT = 0 -> "0%"
    return records


def save_processed_zero(src_path, ws_title, cols, records, out_path):
    """Lưu Bảng kê đã xử lý: giữ tất cả các cột, các cột trong ZERO_KEYS = 0."""
    wb = load_workbook(src_path)
    ws = wb[ws_title]
    for rec in records:
        for k in ZERO_KEYS:
            if k in cols:
                ws.cell(rec["row"], cols[k]).value = 0
    wb.save(out_path)
    wb.close()


def run_pipeline_zero(source, template, out_dir, reason="", save_processed=True, log=print, progress=None):
    if load_workbook is None:
        raise RuntimeError("Thiếu thư viện openpyxl. Cài bằng lệnh: pip install openpyxl")
    prog = progress or (lambda *a: None)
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

    log("BƯỚC 1/3: Xử lý Bảng kê - đưa Số lượng, Thành tiền, Chiết khấu, Thuế, Tổng tiền về 0 (giữ Đơn giá)...")
    prog(1, 5, "Bước 1/3: đang đọc và xử lý Bảng kê...")
    wb, ws, cols, records = t1.read_bang_ke(source, "0", log)
    title = ws.title
    wb.close()
    zero_records(records)
    log(f"Đã xử lý {len(records):,} dòng, {len({r['invoice'] for r in records}):,} hóa đơn.")
    if save_processed:
        prog(2, 5, "Đang lưu Bảng kê đã xử lý...")
        save_processed_zero(source, title, cols, records, out_bk)
        log(f"Đã lưu Bảng kê đã xử lý: {out_bk.name}")

    log("BƯỚC 2/3: Copy sang file mẫu Mau Thay The...")
    prog(3, 5, "Bước 2/3: đang ghi vào file mẫu...")
    _, first_data, _ = t1.read_template_layout(template, log)
    capacity = t1.MAX_ROWS_WARN - first_data + 1          # số dòng dữ liệu tối đa mỗi file
    parts = t1.split_records(records, capacity, log)       # BƯỚC 3: tự tách, không cắt đôi hóa đơn
    if len(parts) > 1:
        log(f"BƯỚC 3/3: Dữ liệu {len(records):,} dòng > {t1.MAX_ROWS_WARN}: tách thành {len(parts)} file "
            f"(mỗi file tối đa {t1.MAX_ROWS_WARN} dòng gồm {first_data - 1} dòng đầu, không cắt đôi hóa đơn).")
    else:
        log("BƯỚC 3/3: Dữ liệu dưới 1000 dòng - không cần tách file.")
    prog(4, 5, "Đang ghi file kết quả...")
    outs = []
    for i, part in enumerate(parts, 1):
        out_i = out_tpl if len(parts) == 1 else out_dir / f"Mau_Thay_The_da_nhap_{today:%d-%m-%Y}_phan_{i}.xlsx"
        first, last = t1.write_template(template, out_i, part, reason.strip(), today, log)
        log(f"  {out_i.name}: {len(part):,} dòng (dòng {first}-{last}) | {len({r['invoice'] for r in part})} hóa đơn")
        outs.append(out_i)
    log(f"Ngày hóa đơn: {today:%d/%m/%Y} | Lý do: {reason.strip() or '(để trống)'}")
    prog(5, 5, "Hoàn tất.")
    return len(records), outs[0], (out_bk if save_processed else None), len(outs)


# =============================================================================
# GIAO DIỆN
# =============================================================================
