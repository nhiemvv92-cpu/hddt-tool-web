# -*- coding: utf-8 -*-
"""
THAY THẾ HÀNG LOẠT BỎ GIẢM THUẾ HDBH

Đưa vào: (1) file "bảng kê thay thế giảm thuế"  (2) file mẫu hóa đơn thay thế HDBH.

BƯỚC 1 - Xử lý bảng kê (giữ nguyên tất cả các cột):
            Số tiền giảm thuế = 0
            Tổng tiền         = Thành tiền - Tiền chiết khấu
BƯỚC 2 - Copy sang file mẫu hóa đơn thay thế HDBH (cùng quy tắc ánh xạ cột như giam_thue.py):
            Thành tiền = Thành tiền trước CK - Tiền chiết khấu | Tiền giảm thuế = 0
            Tổng tiền = Thành tiền - Tiền giảm thuế
            Ngày hóa đơn = ngày chạy tool | Lý do thay thế = nội dung nhập trên giao diện
            Loại lý do thay thế = "13 - Điều chỉnh/thay thế cho hóa đơn do sai sót"
            Tính chất hàng hóa, dịch vụ = "Hàng hóa, dịch vụ"
BƯỚC 3 - Tách file: mỗi file dưới 1000 dòng (gồm cả các dòng đầu của mẫu), giữ nguyên các dòng đầu,
         không cắt đôi các dòng hàng hóa của cùng một Mã hóa đơn.

Tái sử dụng các hàm đọc/ghi mẫu, tách file từ modules/giam_thue.py.
"""
import queue
import threading
import traceback
from datetime import date
from pathlib import Path

from modules import giam_thue as g

t1 = g.t1


def read_bang_ke_bo_giam(path, log):
    """Đọc bảng kê rồi đặt Số tiền giảm thuế = 0, Tổng tiền = Thành tiền - Tiền chiết khấu."""
    wb, ws, hr, cols, records = g.read_bang_ke(path, "1", True, log)
    for rec in records:
        rec["reduce_new"] = 0
        rec["total_new"] = rec["base"]
    return wb, ws, hr, cols, records


def run_pipeline(source, template, out_dir, reason="", save_bk=True, log=print, progress=None, ask_split=None):
    if g.load_workbook is None:
        raise RuntimeError("Thiếu thư viện openpyxl hoặc module Cong_cu_nhap_hoa_don_thay_the.py trong thư mục modules/.")
    prog = progress or (lambda *a: None)
    source, template, out_dir = Path(source), Path(template), Path(out_dir)
    if not source.is_file():
        raise FileNotFoundError("Không tìm thấy file bảng kê thay thế giảm thuế.")
    if not template.is_file():
        raise FileNotFoundError("Không tìm thấy file mẫu hóa đơn thay thế HDBH.")
    if source.resolve() == template.resolve():
        raise ValueError("File bảng kê và file mẫu không được là cùng một file.")
    out_dir.mkdir(parents=True, exist_ok=True)
    today = date.today()
    stem = f"Mau_Thay_The_bo_giam_thue_{today:%d-%m-%Y}"
    out_tpl, out_bk = out_dir / f"{stem}.xlsx", out_dir / f"{source.stem}_da_bo_giam_thue.xlsx"
    for p in (out_tpl, out_bk):
        if p.resolve() in (source.resolve(), template.resolve()):
            raise ValueError("Thư mục kết quả trùng thư mục chứa file đầu vào có cùng tên file kết quả.")

    log("BƯỚC 1/3: Xử lý bảng kê - Số tiền giảm thuế = 0; Tổng tiền = Thành tiền − Tiền chiết khấu")
    prog(1, 5, "Bước 1/3: đang đọc và tính bảng kê...")
    wb, ws, hr, cols, records = read_bang_ke_bo_giam(source, log)
    title = ws.title
    wb.close()
    tot_all = sum(g._dec(r["total_new"]) for r in records)
    log(f"Đã xử lý {len(records):,} dòng | Tổng tiền: {g._num(tot_all):,}")
    if save_bk:
        prog(2, 5, "Đang lưu bảng kê đã xử lý...")
        g.save_processed(source, title, hr, cols, records, out_bk)
        log(f"Đã lưu bảng kê đã xử lý: {out_bk.name}")

    log("BƯỚC 2/3: Copy sang file mẫu hóa đơn thay thế HDBH...")
    prog(3, 5, "Bước 2/3: đang ghi vào file mẫu...")
    sheet, tcols, first_data = g.read_template_layout(template, log)
    out_records = g.group_by_invoice(records)
    capacity = g.MAX_ROWS - first_data + 1
    parts = g.split_by_group(out_records, capacity, log)
    total_rows = first_data - 1 + len(out_records)

    log("BƯỚC 3/3: Tách file (mỗi file dưới 1000 dòng, không cắt đôi hóa đơn)...")
    prog(4, 5, "Bước 3/3: đang tách file...")
    if total_rows > g.MAX_ROWS and len(parts) > 1:
        if not (ask_split(total_rows) if ask_split else True):
            log(f"Bạn chọn KHÔNG tách: xuất 1 file tổng {total_rows:,} dòng.")
            parts = [out_records]
    if len(parts) > 1:
        log(f"Dữ liệu {len(out_records):,} dòng > {g.MAX_ROWS}: tách thành {len(parts)} file "
            f"(mỗi file tối đa {g.MAX_ROWS} dòng gồm {first_data - 1} dòng đầu).")
    outs = []
    for i, part in enumerate(parts, 1):
        out_i = out_tpl if len(parts) == 1 else out_dir / f"{stem}_phan_{i}.xlsx"
        first, last = g.write_template(template, out_i, sheet, tcols, first_data, part, reason.strip(), today)
        if last > g.MAX_ROWS and len(parts) > 1:
            log(f"! {out_i.name}: một hóa đơn quá {g.MAX_ROWS} dòng nên được giữ nguyên trong 1 file riêng.")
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
    default_tpl = g.find_default_template()
    src_var, out_var = tk.StringVar(), tk.StringVar()
    tpl_var = tk.StringVar(value=str(default_tpl) if default_tpl else "")
    reason_var = tk.StringVar()
    save_var = tk.BooleanVar(value=True)
    status_var = tk.StringVar(value="Sẵn sàng. Chọn file bảng kê để bắt đầu.")
    q, state = queue.Queue(), {"running": False, "last_dir": None}

    tk.Label(wrap, text="Bảng kê thay thế giảm thuế → Số tiền giảm thuế = 0, Tổng tiền = Thành tiền − Tiền chiết khấu → "
                        "copy vào file mẫu hóa đơn thay thế HDBH → tách file dưới 1000 dòng.",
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
    tk.Label(box, text="Số tiền giảm thuế = 0   |   Tổng tiền = Thành tiền − Tiền chiết khấu",
             bg=BG, fg="#5b6b85", font=(FONT, 9)).pack(anchor="w", pady=(0, 8))
    r2 = tk.Frame(box, bg=BG)
    r2.pack(fill="x")
    tk.Label(r2, text="Lý do thay thế:", bg=BG, fg=FG, font=(FONT, 10, "bold")).pack(side="left")
    entry(r2, reason_var).pack(side="left", fill="x", expand=True, padx=(10, 0), ipady=5)
    tk.Label(box, text=f"Loại lý do thay thế luôn là: {g.REASON_TYPE}   |   Ngày hóa đơn: ngày chạy tool",
             bg=BG, fg="#5b6b85", font=(FONT, 9)).pack(anchor="w", pady=(6, 0))
    tk.Checkbutton(box, text="Lưu thêm file bảng kê đã xử lý", variable=save_var, bg=BG, fg=FG,
                   activebackground=BG, font=(FONT, 10)).pack(anchor="w", pady=(4, 0))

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
        save = save_var.get()
        today = f"{date.today():%d-%m-%Y}"
        existing = [n for n in (f"Mau_Thay_The_bo_giam_thue_{today}.xlsx",
                                f"Mau_Thay_The_bo_giam_thue_{today}_phan_1.xlsx",
                                f"{Path(src).stem}_da_bo_giam_thue.xlsx") if (Path(out) / n).exists()]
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
                res = run_pipeline(src, tpl, out, reason, save,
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
