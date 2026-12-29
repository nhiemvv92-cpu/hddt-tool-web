#!/usr/bin/env python3
"""
CÔNG CỤ TÁCH BẢNG KÊ HÓA ĐƠN (giao diện)

Quy tắc tách:
  - Giữ nguyên tất cả các sheet trong mỗi file tách ra.
  - Sheet "Mẫu import": mỗi file đều giữ nguyên dòng 1-4, sau đó mới đến dữ liệu.
  - Mỗi file có DƯỚI 1000 dòng (tính cả dòng tiêu đề), tức tối đa 999 dòng.
  - Không cắt đôi một hóa đơn: các dòng cùng Mã hóa đơn luôn nằm trong cùng một file.

Cách chạy:
  python tach_file_hdbh_gui.py                  -> mở giao diện
  python tach_file_hdbh_gui.py file.xlsx [thu_muc_dau_ra]   -> chạy dòng lệnh, không giao diện

Yêu cầu: Python 3.8+ và openpyxl  (pip install openpyxl)
"""
import os
import queue
import subprocess
import sys
import threading
from pathlib import Path

try:
    import openpyxl
except ImportError:
    openpyxl = None

DEFAULT_SHEET = "Mẫu import"
DEFAULT_HEADER_ROWS = 4
DEFAULT_MAX_ROWS = 999   # "dưới 1000 dòng"
DEFAULT_KEY_COL = 1      # cột A = Mã hóa đơn


# ----------------------------------------------------------------------------
# PHẦN LÕI: lập kế hoạch tách và ghi file
# ----------------------------------------------------------------------------
def plan_parts(keys, first_data_row, last_row, capacity):
    """Trả về ([(dòng_đầu, dòng_cuối), ...], [cảnh báo]).
    keys: {số dòng: mã hóa đơn hiệu lực}; capacity: số dòng dữ liệu tối đa mỗi phần."""
    parts, warnings, start = [], [], first_data_row
    while start <= last_row:
        end = min(start + capacity - 1, last_row)
        while end >= start and end < last_row and keys[end] == keys[end + 1]:
            end -= 1                      # lùi lại để không cắt đôi hóa đơn
        if end < start:                   # một hóa đơn dài hơn sức chứa
            end = start
            while end < last_row and keys[end] == keys[end + 1]:
                end += 1
            warnings.append(
                f"Hóa đơn {keys[start]} có {end - start + 1} dòng, vượt giới hạn "
                f"{capacity} dòng dữ liệu -> giữ nguyên trong 1 file riêng.")
        parts.append((start, end))
        start = end + 1
    return parts, warnings


def split_file(src, out_dir, sheet_name=DEFAULT_SHEET, header_rows=DEFAULT_HEADER_ROWS,
               max_rows=DEFAULT_MAX_ROWS, key_col=DEFAULT_KEY_COL,
               log=print, progress=None):
    """Tách file Excel. progress(done, total, message) được gọi khi có tiến độ."""
    if openpyxl is None:
        raise RuntimeError("Thiếu thư viện openpyxl. Cài bằng lệnh: pip install openpyxl")
    src, out_dir = Path(src), Path(out_dir)
    prog = progress or (lambda *a: None)

    if not src.is_file():
        raise FileNotFoundError(f"Không tìm thấy file: {src}")
    if src.suffix.lower() not in (".xlsx", ".xlsm"):
        raise ValueError("Chỉ hỗ trợ file .xlsx / .xlsm")
    capacity = max_rows - header_rows
    if capacity < 1:
        raise ValueError("Số dòng tối đa phải lớn hơn số dòng tiêu đề.")

    keep_vba = src.suffix.lower() == ".xlsm"
    prog(0, 1, "Đang đọc file đầu vào...")
    wb = openpyxl.load_workbook(src, keep_vba=keep_vba)
    if sheet_name not in wb.sheetnames:
        raise ValueError(f'Không có sheet "{sheet_name}". Các sheet hiện có: {wb.sheetnames}')
    ws = wb[sheet_name]

    last = ws.max_row
    while last > header_rows and all(c.value is None for c in ws[last]):
        last -= 1
    first = header_rows + 1
    if last < first:
        raise ValueError(f'Sheet "{sheet_name}" không có dữ liệu sau {header_rows} dòng tiêu đề.')

    # Ô Mã hóa đơn trống được coi là thuộc hóa đơn ở dòng phía trên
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
                    f"(gặp lại ở dòng {r}). Tool chỉ đảm bảo các dòng LIÊN TIẾP không bị tách.")
            seen.add(keys[r])
            prev = keys[r]

    parts, warnings = plan_parts(keys, first, last, capacity)
    out_dir.mkdir(parents=True, exist_ok=True)
    log(f"Sheet '{sheet_name}': {last - first + 1} dòng dữ liệu, {len(seen)} hóa đơn "
        f"-> tách thành {len(parts)} file.")
    for w in warnings:
        log("! " + w)

    outputs = []
    total = len(parts)
    for i, (s, e) in enumerate(parts, 1):
        prog(i - 1, total, f"Đang ghi file {i}/{total}...")
        w = openpyxl.load_workbook(src, keep_vba=keep_vba)   # nạp lại để giữ nguyên mọi sheet
        t = w[sheet_name]
        if t.max_row > e:
            t.delete_rows(e + 1, t.max_row - e)
        if s > first:
            t.delete_rows(first, s - first)
        n_rows = header_rows + (e - s + 1)
        for k in [k for k in t.row_dimensions if k > n_rows]:
            del t.row_dimensions[k]
        out = out_dir / f"{src.stem}_phan_{i}{src.suffix}"
        w.save(out)
        outputs.append(out)
        n_inv = len({keys[r] for r in range(s, e + 1)})
        log(f"{out.name}: dòng gốc {s}-{e} | {n_rows} dòng (gồm {header_rows} dòng tiêu đề) "
            f"| {n_inv} hóa đơn")
        prog(i, total, f"Đã ghi {i}/{total} file")
    return outputs


# ----------------------------------------------------------------------------
# PHẦN GIAO DIỆN
# ----------------------------------------------------------------------------
def build_gui(parent):
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    from modules.ui_common import BG, FG, ACCENT, NOTE_BG, FONT, MONO, BORDER, PRIMARY
    from modules.gui_helpers import NOTE_SPLIT, PAD_FLAT, file_field, note

    root = parent.winfo_toplevel()

    in_var = tk.StringVar()
    out_var = tk.StringVar()
    max_var = tk.StringVar(value=str(DEFAULT_MAX_ROWS))
    hdr_var = tk.StringVar(value=str(DEFAULT_HEADER_ROWS))
    status_var = tk.StringVar(value="Sẵn sàng.")
    msgq = queue.Queue()
    state = {"running": False, "last_dir": None}

    wrap = tk.Frame(parent, bg=BG)
    wrap.pack(fill="both", expand=True, padx=PAD_FLAT, pady=14)

    tk.Label(wrap, text="CÔNG CỤ TÁCH BẢNG KÊ HÓA ĐƠN", bg=BG, fg=ACCENT,
             font=(FONT, 14, "bold")).pack(anchor="w")
    tk.Label(wrap, text="Chọn file bảng kê đầu vào và thư mục lưu các file đã tách.",
             bg=BG, fg=FG, font=(FONT, 10)).pack(anchor="w", pady=(2, 12))

    def field(label, var, browse_cmd):
        return file_field(wrap, label, var, browse_cmd)

    def browse_in():
        p = filedialog.askopenfilename(
            title="Chọn file bảng kê đầu vào",
            filetypes=[("Excel", "*.xlsx *.xlsm"), ("Tất cả", "*.*")])
        if p:
            in_var.set(p)
            if not out_var.get().strip():
                out_var.set(str(Path(p).with_name(Path(p).stem + "_tach")))

    def browse_out():
        init = out_var.get().strip() or (str(Path(in_var.get()).parent) if in_var.get() else "")
        d = filedialog.askdirectory(title="Chọn thư mục lưu kết quả",
                                    initialdir=init if init and Path(init).exists() else None)
        if d:
            out_var.set(d)

    field("FILE IMPORT ĐÃ CÓ DỮ LIỆU (ĐẦU VÀO)", in_var, browse_in)
    field("THƯ MỤC LƯU KẾT QUẢ (ĐẦU RA)", out_var, browse_out)

    # Tùy chọn
    opt = tk.Frame(wrap, bg=BG)
    opt.pack(fill="x", pady=(12, 0))
    tk.Label(opt, text="Số dòng tối đa / file:", bg=BG, fg=FG, font=(FONT, 10)).pack(side="left")
    tk.Spinbox(opt, from_=10, to=100000, textvariable=max_var, width=7, font=(FONT, 10)).pack(side="left", padx=(6, 18))
    tk.Label(opt, text="Số dòng tiêu đề giữ lại:", bg=BG, fg=FG, font=(FONT, 10)).pack(side="left")
    tk.Spinbox(opt, from_=1, to=50, textvariable=hdr_var, width=4, font=(FONT, 10)).pack(side="left", padx=6)

    note(wrap, NOTE_SPLIT, pady=(12, 10))

    pbar = ttk.Progressbar(wrap, mode="determinate", maximum=100)
    pbar.pack(fill="x", pady=(4, 4))
    tk.Label(wrap, textvariable=status_var, bg=BG, fg=FG, font=(FONT, 10), anchor="w").pack(fill="x")

    log_box = tk.Text(wrap, height=8, font=("Consolas" if sys.platform.startswith("win") else "TkFixedFont", 9),
                      relief="flat", bd=0, highlightthickness=1, highlightbackground=BORDER, highlightcolor=PRIMARY, state="disabled", wrap="none", bg="white")

    btns = tk.Frame(wrap, bg=BG)
    btns.pack(fill="x", side="bottom", pady=(0, 2))
    btn_exit = ttk.Button(btns, text="Thoát", style="Std.TButton", command=root.destroy)
    btn_exit.pack(side="right")
    btn_open = ttk.Button(btns, text="Mở thư mục kết quả", style="Std.TButton", state="disabled",
                          command=lambda: open_folder(state["last_dir"]))
    btn_open.pack(side="right", padx=(0, 8))
    btn_start = ttk.Button(btns, text="BẮT ĐẦU TÁCH FILE", style="Start.TButton")
    btn_start.pack(side="right", padx=(0, 8))

    log_box.pack(fill="both", expand=True, pady=(8, 8))

    def open_folder(path):
        if not path:
            return
        try:
            if sys.platform.startswith("win"):
                os.startfile(path)  # type: ignore[attr-defined]
            elif sys.platform == "darwin":
                subprocess.Popen(["open", path])
            else:
                subprocess.Popen(["xdg-open", path])
        except Exception as ex:
            messagebox.showerror("Lỗi", f"Không mở được thư mục:\n{ex}")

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
                kind, a, b = msgq.get_nowait()
                if kind == "log":
                    append_log(a)
                elif kind == "progress2":
                    done, total, msg = a
                    pbar["value"] = (done / total * 100) if total else 0
                    status_var.set(msg)
                elif kind == "done":
                    set_running(False)
                    pbar["value"] = 100
                    files = a
                    status_var.set(f"Hoàn tất: đã tạo {len(files)} file.")
                    state["last_dir"] = str(Path(files[0]).parent)
                    btn_open.configure(state="normal")
                    messagebox.showinfo(
                        "Hoàn tất",
                        f"Đã tách thành {len(files)} file.\n\nNơi lưu:\n{state['last_dir']}")
                elif kind == "error":
                    set_running(False)
                    pbar["value"] = 0
                    status_var.set("Có lỗi xảy ra.")
                    append_log("LỖI: " + a)
                    messagebox.showerror("Lỗi", a)
        except queue.Empty:
            pass
        root.after(100, poll)

    def start():
        if state["running"]:
            return
        src, out = in_var.get().strip().strip('"'), out_var.get().strip().strip('"')
        if not src:
            messagebox.showwarning("Thiếu thông tin", "Vui lòng chọn file bảng kê đầu vào.")
            return
        if not Path(src).is_file():
            messagebox.showwarning("Sai đường dẫn", "Không tìm thấy file đầu vào.")
            return
        if not out:
            messagebox.showwarning("Thiếu thông tin", "Vui lòng chọn thư mục lưu kết quả.")
            return
        try:
            max_rows, hdr = int(max_var.get()), int(hdr_var.get())
            if max_rows <= hdr:
                raise ValueError
        except ValueError:
            messagebox.showwarning("Sai tùy chọn", "Số dòng tối đa phải là số lớn hơn số dòng tiêu đề.")
            return
        if openpyxl is None:
            messagebox.showerror("Thiếu thư viện", "Chưa cài openpyxl.\nChạy lệnh: pip install openpyxl")
            return
        existing = list(Path(out).glob(f"{Path(src).stem}_phan_*{Path(src).suffix}")) if Path(out).exists() else []
        if existing and not messagebox.askyesno(
                "Ghi đè?", f"Thư mục kết quả đã có {len(existing)} file cùng tên dạng "
                           f"'{Path(src).stem}_phan_*'.\nGhi đè các file này?"):
            return

        log_box.configure(state="normal"); log_box.delete("1.0", "end"); log_box.configure(state="disabled")
        btn_open.configure(state="disabled")
        set_running(True)
        pbar["value"] = 0
        status_var.set("Đang xử lý...")

        def worker():
            try:
                files = split_file(
                    src, out, header_rows=hdr, max_rows=max_rows,
                    log=lambda m: msgq.put(("log", m, None)),
                    progress=lambda d, t, m: msgq.put(("progress2", (d, t, m), None)))
                msgq.put(("done", files, None))
            except PermissionError:
                msgq.put(("error", "Không ghi được file. Hãy đóng các file Excel đang mở trong thư mục "
                                   "kết quả (hoặc chọn thư mục khác) rồi thử lại.", None))
            except Exception as ex:
                msgq.put(("error", str(ex), None))

        threading.Thread(target=worker, daemon=True).start()

    btn_start.configure(command=start)
    root.after(100, poll)


# ----------------------------------------------------------------------------
