# -*- coding: utf-8 -*-
"""Thành phần giao diện dùng chung cho mọi module: ô chọn file đồng nhất (không viền đen),
dòng diễn giải chuẩn và các hằng số căn lề. Sửa ở đây là cả bộ công cụ đổi theo."""
import tkinter as tk
from tkinter import ttk

from modules import ui_common as ui

NB_PAD = 8                    # lề của Notebook (tab nhỏ) trong khung module
PAD_X = 24                    # lề ngang của nội dung bên trong mỗi tab
PAD_FLAT = NB_PAD + PAD_X + 1 # lề ngang của module không có tab (Tách file, Đối chiếu) để ô file thẳng hàng với các tab

NOTE_IMPORT = (
    "Khi copy vào file mẫu import hoàn tất hệ thống tự động tách thành các file dưới 1000 dòng. "
    "Giữ nguyên các sheet và 4 dòng đầu của file mẫu import, đảm bảo nguyên tắc toàn vẹn của hóa đơn "
    "khi có nhiều hàng hóa cùng 1 đơn, không bị cắt đôi hóa đơn khi tách file. "
    "Ngày hóa đơn lấy theo ngày chạy tool (Hôm nay)")
NOTE_SPLIT = (
    "Khi đưa file import vào hệ thống tự động tách thành các file dưới 1000 dòng. "
    "Giữ nguyên các sheet và 4 dòng đầu của file mẫu import, đảm bảo nguyên tắc toàn vẹn của hóa đơn "
    "khi có nhiều hàng hóa cùng 1 đơn, không bị cắt đôi hóa đơn khi tách file. "
    "Ngày hóa đơn lấy theo ngày chạy tool (Hôm nay)")


def entry(parent, var, readonly=False, **kw):
    """Ô nhập phẳng, viền mảnh màu BORDER (không viền đen)."""
    opts = dict(textvariable=var, font=(ui.FONT, 10), relief="flat", bd=0, highlightthickness=1,
                highlightbackground=ui.BORDER, highlightcolor=ui.PRIMARY, bg="white")
    if readonly:
        opts.update(state="readonly", readonlybackground="white")
    opts.update(kw)
    return tk.Entry(parent, **opts)


def file_field(wrap, label, var, command, readonly=False, clear_command=None):
    """Một dòng chọn file/thư mục: nhãn đậm phía trên; bên dưới là ô đường dẫn (kéo giãn) + nút Duyệt + nút Xóa
    cùng một hàng. Mọi module dùng chung hàm này nên cùng kích thước và vị trí."""
    tk.Label(wrap, text=label, bg=ui.BG, fg=ui.FG, font=(ui.FONT, 11, "bold")).pack(anchor="w", pady=(8, 3))
    row = tk.Frame(wrap, bg=ui.BG)
    row.pack(fill="x")
    ent = entry(row, var, readonly)
    ent.pack(side="left", fill="x", expand=True, ipady=7)
    ttk.Button(row, text="Duyệt...", style="Std.TButton", command=command).pack(side="left", padx=(8, 0))
    ttk.Button(row, text="Xóa", style="Std.TButton", width=5,
               command=clear_command or (lambda: var.set(""))).pack(side="left", padx=(6, 0))
    return ent


def note(parent, text, pady=(6, 8), padx=0):
    """Dòng diễn giải (nền NOTE_BG), tự xuống dòng theo chiều rộng khung."""
    lbl = tk.Label(parent, text=text, bg=ui.NOTE_BG, fg="#2d4a7a", font=(ui.FONT, 9), justify="left",
                   anchor="w", padx=12, pady=8, wraplength=700)
    lbl.pack(fill="x", pady=pady, padx=padx)
    lbl.bind("<Configure>", lambda e: lbl.configure(wraplength=max(200, e.width - 26)))
    return lbl
