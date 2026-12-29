# -*- coding: utf-8 -*-
"""Bảng màu + style dùng chung cho toàn bộ chương trình."""
import sys
import tkinter as tk
from tkinter import ttk

IS_WIN = sys.platform.startswith("win")
FONT = "Segoe UI" if IS_WIN else "TkDefaultFont"
MONO = "Consolas" if IS_WIN else "TkFixedFont"

# --- màu nền
PAGE_BG = "#eef2f7"      # nền vùng làm việc
BG = "#ffffff"           # nền "thẻ" (card) chứa từng module
BORDER = "#d5dde8"
NOTE_BG = "#eff6ff"
# --- chữ
FG = "#1e293b"
MUTED = "#64748b"
# --- màu nhấn
ACCENT = "#14305a"       # xanh navy (tiêu đề)
PRIMARY = "#2563eb"      # xanh dương (nút chính)
PRIMARY_DARK = "#1d4ed8"
# --- thanh bên
SIDEBAR = "#0f2747"
SIDEBAR_HOVER = "#173a68"
SIDEBAR_ACTIVE = "#1e4a85"
SIDEBAR_TEXT = "#c7d6ea"
SIDEBAR_MUTED = "#8ea6c8"


def apply_styles(root):
    style = ttk.Style(root)
    try:
        style.theme_use("clam")
    except tk.TclError:
        pass
    style.configure("TProgressbar", thickness=10, troughcolor="#e2e8f0", background=PRIMARY,
                    bordercolor="#e2e8f0", lightcolor=PRIMARY, darkcolor=PRIMARY)

    style.configure("Start.TButton", font=(FONT, 11, "bold"), padding=(20, 10), relief="flat",
                    background=PRIMARY, foreground="white", bordercolor=PRIMARY, focuscolor=PRIMARY)
    style.map("Start.TButton",
              background=[("disabled", "#a9c1ee"), ("active", PRIMARY_DARK)],
              foreground=[("disabled", "white")], bordercolor=[("disabled", "#a9c1ee")])

    style.configure("Std.TButton", font=(FONT, 10), padding=(14, 8), relief="flat",
                    background="#f1f5f9", foreground=FG, bordercolor=BORDER, focuscolor="#f1f5f9")
    style.map("Std.TButton", background=[("disabled", "#f8fafc"), ("active", "#e2e8f0")],
              foreground=[("disabled", "#a0aec0")])

    style.configure("TNotebook", background=BG, borderwidth=0, tabmargins=(0, 0, 0, 0))
    style.configure("TNotebook.Tab", font=(FONT, 10, "bold"), padding=(20, 9), background="#eef2f7",
                    foreground=MUTED, borderwidth=1, bordercolor=BORDER, focuscolor=BG)
    style.map("TNotebook.Tab", background=[("selected", BG), ("active", "#e3e9f2")],
              foreground=[("selected", PRIMARY)], bordercolor=[("selected", PRIMARY)])
