# -*- coding: utf-8 -*-
"""Cho phép nạp các module xử lý (modules/*.py) trên máy chủ web MÀ KHÔNG cần tkinter / màn hình.

Các module của bộ công cụ vừa chứa phần xử lý vừa chứa giao diện tkinter (nạp tkinter ngay đầu file).
Bản web chỉ dùng phần xử lý, nên ta cài một "tkinter giả" (chỉ để các câu lệnh import chạy được).
Đặt biến môi trường HDDT_REAL_TK=1 nếu muốn dùng tkinter thật.
"""
import os
import sys
import types


def install_tk_stub():
    if os.environ.get("HDDT_REAL_TK") == "1":
        return
    cur = sys.modules.get("tkinter")
    if cur is not None and not getattr(cur, "__hddt_stub__", False):
        return                                   # tkinter thật đã được nạp, không đụng tới

    class _W:                                    # widget giả: nhận mọi tham số, mọi phương thức
        def __init__(self, *a, **k):
            pass

        def __getattr__(self, name):
            if name.startswith("__"):
                raise AttributeError(name)
            return lambda *a, **k: _W()

    class _Var:
        def __init__(self, *a, value="", **k):
            self._v = value

        def get(self):
            return self._v

        def set(self, v):
            self._v = v

        def trace_add(self, *a, **k):
            pass

    def widget(name):
        return type(name, (_W,), {})

    tk = types.ModuleType("tkinter")
    tk.__hddt_stub__ = True
    tk.TclError = type("TclError", (Exception,), {})
    for n in ("Tk", "Toplevel", "Frame", "Label", "Button", "Entry", "Text", "Canvas", "Checkbutton",
              "Radiobutton", "Spinbox", "LabelFrame", "Scrollbar", "Listbox", "Menu", "PanedWindow", "Scale"):
        setattr(tk, n, widget(n))
    tk.StringVar = tk.BooleanVar = tk.IntVar = tk.DoubleVar = _Var
    tk.__getattr__ = lambda name: widget(name) if not name.startswith("__") else (_ for _ in ()).throw(AttributeError(name))

    ttk = types.ModuleType("tkinter.ttk")
    for n in ("Style", "Button", "Frame", "Label", "Entry", "Combobox", "Notebook", "Progressbar", "Scrollbar",
              "Separator", "Checkbutton", "Radiobutton", "Treeview", "LabelFrame", "Spinbox"):
        setattr(ttk, n, widget(n))
    filedialog = types.ModuleType("tkinter.filedialog")
    filedialog.askopenfilename = filedialog.askdirectory = filedialog.asksaveasfilename = lambda *a, **k: ""
    messagebox = types.ModuleType("tkinter.messagebox")
    messagebox.showinfo = messagebox.showwarning = messagebox.showerror = lambda *a, **k: None
    messagebox.askyesno = messagebox.askokcancel = lambda *a, **k: False
    for sub, mod in (("ttk", ttk), ("filedialog", filedialog), ("messagebox", messagebox)):
        setattr(tk, sub, mod)
        sys.modules["tkinter." + sub] = mod
    sys.modules["tkinter"] = tk


def ensure_libs():
    """Nếu máy chưa cài openpyxl, dùng bản đóng sẵn trong thư mục libs/ (không cần pip, không cần quyền quản trị)."""
    try:
        import openpyxl  # noqa: F401
    except ImportError:
        libs = os.path.join(os.path.dirname(os.path.abspath(__file__)), "libs")
        if os.path.isdir(libs) and libs not in sys.path:
            sys.path.insert(0, libs)
