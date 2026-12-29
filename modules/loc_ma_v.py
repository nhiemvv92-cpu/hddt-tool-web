# -*- coding: utf-8 -*-
"""Lọc LSTN lấy nhanh mã V: ghép file Bảng kê với file Lịch sử truyền nhận (LSTN) theo Số hóa đơn,
xuất file gồm: STT, Ký hiệu, Mã hóa đơn, Số hóa đơn, Ngày hóa đơn, Tính chất hóa đơn, Trạng thái CQT,
Ngày gửi (Ngày ký), Mã V.

- Bảng kê: tìm cột theo TÊN (Số hóa đơn, Ký hiệu, Mã hóa đơn...), không phụ thuộc vị trí cột. Mỗi hóa đơn có nhiều dòng hàng hóa -> gộp thành 1.
- LSTN: số hóa đơn nằm trong cột XML, ví dụ <SHDon>1920</SHDon>; Mã V lấy ở cột "Mã thông điệp tham chiếu".
- Ghép theo Số hóa đơn + Ký hiệu (cùng một số có thể xuất hiện ở nhiều ký hiệu khác nhau). Có tùy chọn chỉ ghép theo Số hóa đơn.
- Hóa đơn thay thế / điều chỉnh không có Mã hóa đơn: vẫn liệt kê. Mọi trạng thái CQT (Phát hành lỗi, Chưa gửi CQT,
  CQT kiểm tra không hợp lệ, Gửi lỗi CQT...) đều liệt kê nếu tìm được Mã V.
"""
import datetime as dt
import re
import unicodedata
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as col_letter

HEAD = ["STT", "Ký hiệu", "Mã hóa đơn", "Số hóa đơn", "Ngày hóa đơn", "Tính chất hóa đơn", "Trạng thái CQT",
        "Ngày gửi (Ngày ký)", "Mã V"]
PINK = "EA9999"


def norm(s):
    return re.sub(r"\s+", " ", "" if s is None else str(s)).strip()


def fold(s):
    s = unicodedata.normalize("NFD", norm(s).replace("đ", "d").replace("Đ", "D"))
    return "".join(c for c in s if unicodedata.category(c) != "Mn").lower()


def num_key(v):
    """Số hóa đơn -> chuỗi so khớp: bỏ .0, bỏ số 0 đầu ('0001' == 1)."""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    t = norm(v)
    if t.endswith(".0") and t[:-2].isdigit():
        t = t[:-2]
    return (t.lstrip("0") or "0") if t.isdigit() else t


def _rows(path, max_rows=None):
    wb = load_workbook(str(path), read_only=True, data_only=True)
    ws = wb.worksheets[0]
    rows = [list(r) for r in ws.iter_rows(values_only=True, max_row=max_rows)]
    wb.close()
    return rows


def _find_header(rows, must, limit=30):
    """Tìm dòng tiêu đề: dòng đầu tiên chứa đủ các tên cột trong `must` (không phân biệt hoa thường, dấu)."""
    need = [fold(m) for m in must]
    for i, r in enumerate(rows[:limit]):
        cells = [fold(c) for c in r]
        if all(any(n == c for c in cells) for n in need):
            return i
    return -1


def read_bang_ke(path):
    rows = _rows(path)
    h = _find_header(rows, ["Số hóa đơn"])
    if h < 0:
        raise ValueError("File bảng kê: không tìm thấy cột có tên 'Số hóa đơn' (trong 30 dòng đầu).")
    names = [fold(c) for c in rows[h]]

    def col(*cands, required=False):
        for c in cands:
            if fold(c) in names:
                return names.index(fold(c))
        if required:
            raise ValueError(f"File bảng kê: thiếu cột '{cands[0]}'.")
        return None
    c_so = col("Số hóa đơn", required=True)
    c_kh, c_ma = col("Ký hiệu"), col("Mã hóa đơn")
    c_ngay, c_tc = col("Ngày hóa đơn"), col("Tính chất hóa đơn")
    c_tt = col("Trạng thái gửi CQT", "Trạng thái CQT")
    inv, order = {}, []
    for r in rows[h + 1:]:
        if c_so >= len(r) or norm(r[c_so]) == "":
            continue
        g = lambda i: (r[i] if i is not None and i < len(r) else None)           # noqa: E731
        so = num_key(g(c_so))
        kh = norm(g(c_kh)).upper()
        ma = norm(g(c_ma))
        key = (kh, so) if so not in ("", "0") else (kh, so, ma)           # số 0 = chưa có số: phân biệt theo Mã hóa đơn
        if key in inv:
            continue
        inv[key] = dict(kh=norm(g(c_kh)), ma=ma, so=g(c_so), so_key=so, ngay=g(c_ngay), tc=norm(g(c_tc)), tt=norm(g(c_tt)))
        order.append(key)
    return [inv[k] for k in order]


def _xml_tag(x, tag):
    m = re.search(rf"<{tag}>\s*([^<]*?)\s*</{tag}>", x)
    return m.group(1) if m else ""


def read_lstn(path):
    rows = _rows(path)
    h = _find_header(rows, ["XML"])
    if h < 0:
        raise ValueError("File LSTN: không tìm thấy cột có tên 'XML' (trong 30 dòng đầu).")
    names = [fold(c) for c in rows[h]]

    def col(*cands):
        for c in cands:
            if fold(c) in names:
                return names.index(fold(c))
        return None
    c_xml = names.index("xml")
    c_ng = col("Ngày gửi")
    c_v = col("Mã thông điệp tham chiếu", "Mã thông điệp")
    if c_ng is None or c_v is None:
        raise ValueError("File LSTN: thiếu cột 'Ngày gửi' hoặc 'Mã thông điệp tham chiếu'.")
    out, no_so = [], 0
    for r in rows[h + 1:]:
        if c_xml >= len(r) or not r[c_xml]:
            continue
        x = str(r[c_xml])
        so = _xml_tag(x, "SHDon")
        v = norm(r[c_v]) if c_v < len(r) else ""
        if not so:
            no_so += 1
            continue
        out.append(dict(so=num_key(so), kh=(_xml_tag(x, "KHMSHDon") + _xml_tag(x, "KHHDon")).upper(),
                        khh=_xml_tag(x, "KHHDon").upper(), ngay=norm(r[c_ng]) if c_ng < len(r) else "", v=v))
    return out, no_so


def _kh_ok(bk_kh, m):
    """Ký hiệu bảng kê (vd 2C26MAB) khớp ký hiệu trong XML (KHMSHDon + KHHDon)."""
    k = norm(bk_kh).upper()
    return (not k) or k == m["kh"] or (m["khh"] and (k == m["khh"] or k.endswith(m["khh"])))


def _dt_key(s):
    try:
        return dt.datetime.strptime(s, "%d/%m/%Y %H:%M:%S")
    except Exception:                                                        # noqa: BLE001
        return dt.datetime.min


def match(invoices, msgs, only_number=False, latest_only=False):
    by_so = {}
    for m in msgs:
        by_so.setdefault(m["so"], []).append(m)
    rows, missing, used = [], [], set()
    for inv in invoices:
        c = [m for m in by_so.get(inv["so_key"], []) if only_number or _kh_ok(inv["kh"], m)] if inv["so_key"] != "0" else []
        if not c:
            missing.append(inv)
            continue
        c = sorted(c, key=lambda m: _dt_key(m["ngay"]), reverse=True)           # lần gửi mới nhất đứng trước
        if latest_only:
            c = c[:1]
        for m in c:
            used.add(id(m))
            rows.append((inv, m))
    unmatched = [m for m in msgs if id(m) not in used]
    return rows, missing, unmatched


def _date(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    t = norm(v)
    for f in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%d/%m/%Y"):
        try:
            return dt.datetime.strptime(t, f).date()
        except ValueError:
            pass
    return t or None


def write_workbook(rows, missing, out_path, with_missing=True):
    wb = Workbook()
    ws = wb.active
    ws.title = "Mã V"
    F = lambda **k: Font(name="Arial", size=k.pop("size", 10), **k)               # noqa: E731
    thin = Side(style="thin", color="999999")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    pink = PatternFill("solid", fgColor=PINK)
    ctr = Alignment(horizontal="center", vertical="center")
    for i, t in enumerate(HEAD, 1):
        c = ws.cell(1, i, t)
        c.fill, c.font, c.alignment, c.border = pink, F(bold=True), ctr, border
    cnt, seen = {}, set()
    for inv, _ in rows:
        cnt[id(inv)] = cnt.get(id(inv), 0) + 1
    red = PatternFill("solid", fgColor="FFC7CE")                              # hóa đơn gửi nhiều lần: tô đỏ dòng gửi gần nhất
    for n, (inv, m) in enumerate(rows, 1):
        multi = cnt[id(inv)] > 1 and id(inv) not in seen                      # dòng đầu của mỗi hóa đơn = lần gửi mới nhất
        seen.add(id(inv))
        so = inv["so"]
        vals = [n, inv["kh"], inv["ma"] or None, int(inv["so_key"]) if inv["so_key"].isdigit() else so,
                _date(inv["ngay"]), inv["tc"], inv["tt"], m["ngay"], m["v"]]
        for i, v in enumerate(vals, 1):
            c = ws.cell(n + 1, i, v)
            c.font, c.border = (F(color="9C0006") if multi else F()), border
            if multi:
                c.fill = red
            if i in (1, 4, 5):
                c.alignment = Alignment(horizontal="center")
            if i == 5 and isinstance(v, dt.date):
                c.number_format = "dd/mm/yyyy"
    for i, w in enumerate([7, 12, 13, 12, 14, 22, 28, 22, 46], 1):
        ws.column_dimensions[col_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{col_letter(len(HEAD))}{max(2, len(rows) + 1)}"
    if with_missing:
        w2 = wb.create_sheet("Không có Mã V")
        h2 = ["STT", "Ký hiệu", "Mã hóa đơn", "Số hóa đơn", "Ngày hóa đơn", "Tính chất hóa đơn", "Trạng thái CQT", "Lý do"]
        for i, t in enumerate(h2, 1):
            c = w2.cell(1, i, t)
            c.fill, c.font, c.alignment, c.border = pink, F(bold=True), ctr, border
        for n, inv in enumerate(missing, 1):
            why = "Chưa có số hóa đơn (số 0)" if inv["so_key"] == "0" else "Không tìm thấy trong file LSTN"
            vals = [n, inv["kh"], inv["ma"] or None, int(inv["so_key"]) if inv["so_key"].isdigit() else inv["so"],
                    _date(inv["ngay"]), inv["tc"], inv["tt"], why]
            for i, v in enumerate(vals, 1):
                c = w2.cell(n + 1, i, v)
                c.font, c.border = F(), border
                if i == 5 and isinstance(v, dt.date):
                    c.number_format = "dd/mm/yyyy"
        for i, w in enumerate([7, 12, 13, 12, 14, 22, 28, 34], 1):
            w2.column_dimensions[col_letter(i)].width = w
        w2.freeze_panes = "A2"
    wb.save(out_path)


def file_name(today=None):
    t = today or dt.date.today()
    return f"Mã V - {t.day:02d}-{t.month:02d}-{t.year}.xlsx"


def run_pipeline(bk_path, lstn_path, out_dir, log=print, progress=lambda *a: None,
                 only_number=False, latest_only=False, with_missing=True):
    progress(5, 100, "Đang đọc file bảng kê...")
    inv = read_bang_ke(bk_path)
    log(f"Bảng kê: {len(inv)} hóa đơn (đã gộp các dòng hàng hóa của cùng một hóa đơn).")
    progress(35, 100, "Đang đọc file lịch sử truyền nhận...")
    msgs, no_so = read_lstn(lstn_path)
    log(f"LSTN: {len(msgs)} thông điệp có số hóa đơn" + (f" ({no_so} dòng không có <SHDon> bị bỏ qua)." if no_so else "."))
    progress(70, 100, "Đang ghép theo Số hóa đơn...")
    rows, missing, unmatched = match(inv, msgs, only_number, latest_only)
    n_inv = len({id(i) for i, _ in rows})
    log(f"Khớp: {n_inv} hóa đơn, {len(rows)} dòng Mã V" + (" (mỗi hóa đơn lấy lần gửi mới nhất)." if latest_only else
        " (hóa đơn gửi nhiều lần có nhiều dòng, lần gửi mới nhất đứng trước)."))
    multi = n_inv and len(rows) - n_inv
    if multi and not latest_only:
        n_multi = sum(1 for k in {id(i) for i, _ in rows} if sum(1 for i, _ in rows if id(i) == k) > 1)
        log(f"Có {n_multi} hóa đơn được gửi nhiều lần, dòng gửi gần nhất của mỗi hóa đơn được tô đỏ trong file.")
    log(f"Hóa đơn trong bảng kê không có Mã V: {len(missing)}" + (" (xem sheet 'Không có Mã V')." if with_missing and missing else "."))
    if unmatched:
        log(f"Thông điệp LSTN không khớp hóa đơn nào trong bảng kê: {len(unmatched)}.")
    if not rows:
        raise ValueError("Không có hóa đơn nào trùng Số hóa đơn giữa 2 file. Kiểm tra lại đã đưa đúng file bảng kê và file LSTN chưa.")
    progress(90, 100, "Đang xuất file...")
    Path(out_dir).mkdir(parents=True, exist_ok=True)
    out = Path(out_dir) / file_name()
    write_workbook(rows, missing, out, with_missing)
    return rows, missing, out


if __name__ == "__main__":
    import argparse
    ap = argparse.ArgumentParser(description="Lọc LSTN lấy nhanh mã V: ghép file bảng kê + file LSTN theo Số hóa đơn.")
    ap.add_argument("bang_ke", help="FILE BẢNG KÊ (.xlsx)")
    ap.add_argument("lstn", help="FILE LỊCH SỬ TRUYỀN NHẬN (.xlsx)")
    ap.add_argument("-o", "--out", default=".", help="thư mục xuất file (mặc định: thư mục hiện tại)")
    ap.add_argument("--chi-so-hoa-don", action="store_true", help="chỉ ghép theo Số hóa đơn, bỏ qua Ký hiệu")
    ap.add_argument("--moi-nhat", action="store_true", help="hóa đơn gửi nhiều lần: chỉ lấy Mã V của lần gửi mới nhất")
    a = ap.parse_args()
    try:
        _, _, f = run_pipeline(a.bang_ke, a.lstn, a.out, only_number=a.chi_so_hoa_don, latest_only=a.moi_nhat)
        print("Đã xuất:", f)
    except ValueError as e:
        raise SystemExit("LỖI: " + str(e))
