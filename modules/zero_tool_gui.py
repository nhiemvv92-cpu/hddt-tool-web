# -*- coding: utf-8 -*-
"""Giao diện dùng chung cho các tool "Thay thế hàng loạt hóa đơn về =0" (GTGT và HDBH).

build_zero_gui(parent, run_fn, ...) vẽ giao diện vào khung `parent` (một tab / một trang của tool chính).
run_fn(source, template, out_dir, reason, save_processed, log, progress) -> (n_dòng, file_đầu, file_bảng_kê, n_file)
"""
import queue
import threading
import tkinter as tk
import traceback
from datetime import date
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from . import hddt_core as core
from .gui_helpers import NOTE_IMPORT, PAD_X, entry, file_field, note

try:                                    # màu/phông của tool chính nếu có
    from . import ui_common as ui
    BG, ACCENT, MUTED, BORDER = ui.BG, ui.ACCENT, ui.MUTED, ui.BORDER
    FONT = ui.FONT
except Exception:                       # noqa: BLE001
    BG, ACCENT, MUTED, BORDER, FONT = "#ffffff", "#1f3a63", "#5b6b85", "#d9dee8", "Segoe UI"
FG = "#1b2a41"
MONO = "Consolas"

LABEL_SRC = "1. FILE BẢNG KÊ (ĐẦU VÀO)"
LABEL_TPL = "2. FILE THAY THẾ TẢI XUỐNG TỪ PHẦN MỀM"
LABEL_OUT = "3. THƯ MỤC LƯU KẾT QUẢ ĐẦU RA"


def build_zero_gui(parent, run_fn, description, saved_bk_text="Lưu thêm file Bảng kê đã xử lý"):
    style = ttk.Style(parent)
    style.configure("Zero.Start.TButton", font=(FONT, 11, "bold"), padding=(18, 10))
    style.configure("Zero.Std.TButton", font=(FONT, 10), padding=(14, 8))

    default_tpl = next((core.app_dir() / n for n in core.TEMPLATE_NAMES if (core.app_dir() / n).is_file()), None)
    src_var, out_var = tk.StringVar(), tk.StringVar()
    tpl_var = tk.StringVar(value=str(default_tpl) if default_tpl else "")
    reason_var, save_var = tk.StringVar(), tk.BooleanVar(value=True)
    status_var = tk.StringVar(value="Sẵn sàng. Chọn file Bảng kê để bắt đầu.")
    q, state = queue.Queue(), {"running": False, "last_dir": None}

    wrap = tk.Frame(parent, bg=BG)
    wrap.pack(fill="both", expand=True, padx=PAD_X, pady=10)

    # ---- cụm nút đặt ở ĐÁY trước để luôn hiện dù cửa sổ thấp
    btns = tk.Frame(wrap, bg=BG)
    btns.pack(side="bottom", fill="x", pady=(6, 0))
    btn_open = ttk.Button(btns, text="Mở thư mục kết quả", style="Zero.Std.TButton", state="disabled",
                          command=lambda: core.open_folder(state["last_dir"]))
    btn_open.pack(side="right")
    btn_start = ttk.Button(btns, text="BẮT ĐẦU XỬ LÝ", style="Zero.Start.TButton")
    btn_start.pack(side="right", padx=(0, 8))

    tk.Label(wrap, text=description, bg=BG, fg=FG, font=(FONT, 10), wraplength=760,
             justify="left").pack(anchor="w", pady=(0, 2))
    note(wrap, NOTE_IMPORT, pady=(4, 4))

    def field(label, var, cmd):
        file_field(wrap, label, var, cmd)

    xl = [("Excel", "*.xlsx *.xlsm"), ("Tất cả file", "*.*")]

    def pick_src():
        p = filedialog.askopenfilename(title="Chọn file Bảng kê (đầu vào)", filetypes=xl)
        if p:
            src_var.set(p)
            if not out_var.get().strip():
                out_var.set(str(Path(p).with_name(Path(p).stem + "_ket_qua")))

    def pick_tpl():
        p = filedialog.askopenfilename(title="Chọn file thay thế tải xuống từ phần mềm", filetypes=xl)
        if p:
            tpl_var.set(p)

    def pick_out():
        init = out_var.get().strip() or (str(Path(src_var.get()).parent) if src_var.get() else "")
        d = filedialog.askdirectory(title="Chọn thư mục lưu kết quả",
                                    initialdir=init if init and Path(init).exists() else None)
        if d:
            out_var.set(d)

    field(LABEL_SRC, src_var, pick_src)
    field(LABEL_TPL, tpl_var, pick_tpl)
    field(LABEL_OUT, out_var, pick_out)

    box = tk.LabelFrame(wrap, text=" Tùy chọn xử lý ", bg=BG, fg=ACCENT, font=(FONT, 10, "bold"), padx=12, pady=6)
    box.pack(fill="x", pady=(12, 0))
    r2 = tk.Frame(box, bg=BG)
    r2.pack(fill="x")
    tk.Label(r2, text="Lý do thay thế:", bg=BG, fg=FG, font=(FONT, 10, "bold")).pack(side="left")
    entry(r2, reason_var).pack(side="left", fill="x", expand=True, padx=(10, 0), ipady=5)
    tk.Label(box, text=f"Loại lý do thay thế luôn là: {core.REASON_TYPE}", bg=BG, fg=MUTED,
             font=(FONT, 9)).pack(anchor="w", pady=(5, 0))
    tk.Checkbutton(box, text=saved_bk_text, variable=save_var, bg=BG, fg=FG, activebackground=BG,
                   font=(FONT, 10)).pack(anchor="w", pady=(4, 0))

    pbar = ttk.Progressbar(wrap, mode="determinate", maximum=100)
    pbar.pack(fill="x", pady=(10, 3))
    tk.Label(wrap, textvariable=status_var, bg=BG, fg=FG, font=(FONT, 10), anchor="w").pack(fill="x")
    log_box = tk.Text(wrap, height=5, font=(MONO, 9), relief="flat", bd=0, highlightthickness=1,
                      highlightbackground=BORDER, state="disabled", wrap="none", bg="white")
    log_box.pack(fill="both", expand=True, pady=(6, 4))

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
                elif kind == "done":
                    n, out_first, _, n_files = a
                    set_running(False)
                    pbar["value"] = 100
                    status_var.set(f"Hoàn tất: đã nhập {n:,} dòng vào {n_files} file.")
                    state["last_dir"] = str(Path(out_first).parent)
                    btn_open.configure(state="normal")
                    messagebox.showinfo("Hoàn tất", f"Đã nhập {n:,} dòng, xuất {n_files} file.\n\n"
                                                    f"File kết quả nằm trong thư mục:\n{state['last_dir']}")
                elif kind == "error":
                    set_running(False)
                    pbar["value"] = 0
                    status_var.set("Có lỗi xảy ra.")
                    append_log("LỖI: " + a)
                    messagebox.showerror("Không thể xử lý", a)
        except queue.Empty:
            pass
        parent.after(100, poll)

    def start():
        if state["running"]:
            return
        src, tpl, out = (v.get().strip().strip('"') for v in (src_var, tpl_var, out_var))
        if not src:
            messagebox.showwarning("Thiếu file", "Vui lòng chọn file Bảng kê (đầu vào).")
            return
        if not tpl:
            messagebox.showwarning("Thiếu file", "Vui lòng chọn file thay thế tải xuống từ phần mềm.")
            return
        if not out:
            messagebox.showwarning("Thiếu nơi lưu", "Vui lòng chọn thư mục lưu kết quả đầu ra.")
            return
        if core.load_workbook is None:
            messagebox.showerror("Thiếu thư viện", "Chưa cài openpyxl.\nChạy lệnh: pip install openpyxl")
            return
        reason = reason_var.get().strip()
        if not reason and not messagebox.askyesno(
                "Chưa nhập lý do", "Cột 'Lý do thay thế' là cột bắt buộc nhưng đang để trống.\n"
                                   "Vẫn tiếp tục xử lý?"):
            return
        today = date.today()
        od = Path(out)
        existing = [p.name for p in (list(od.glob(f"Mau_Thay_The*_da_nhap_{today:%d-%m-%Y}*.xlsx"))
                                     + [od / f"{Path(src).stem}_da_xu_ly.xlsx"]) if p.exists()] if od.is_dir() else []
        if existing and not messagebox.askyesno(
                "Ghi đè?", "Thư mục kết quả đã có file:\n" + "\n".join(existing[:8]) + "\nGhi đè các file này?"):
            return
        log_box.configure(state="normal")
        log_box.delete("1.0", "end")
        log_box.configure(state="disabled")
        btn_open.configure(state="disabled")
        set_running(True)
        pbar["value"] = 5
        status_var.set("Đang xử lý... Vui lòng chờ.")
        save = save_var.get()

        def worker():
            try:
                res = run_fn(src, tpl, out, reason, save,
                             log=lambda m: q.put(("log", m)),
                             progress=lambda d, t, m: q.put(("progress", (d, t, m))))
                q.put(("done", res))
            except PermissionError:
                q.put(("error", "Không ghi được file. Hãy đóng các file Excel đang mở trong thư mục "
                                "kết quả (hoặc chọn thư mục khác) rồi thử lại."))
            except Exception as ex:                     # noqa: BLE001
                q.put(("error", str(ex) if isinstance(ex, (ValueError, FileNotFoundError))
                       else f"{ex}\n\nChi tiết:\n{traceback.format_exc()}"))

        threading.Thread(target=worker, daemon=True).start()

    btn_start.configure(command=start)
    parent.after(100, poll)
