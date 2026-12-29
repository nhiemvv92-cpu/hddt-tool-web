# -*- coding: utf-8 -*-
"""Tool Điền OT: đọc file lịch trực (CSV / XLSX) -> xuất file Excel giờ OT đã điền sẵn ngày + số giờ.

Kỳ OT: từ ngày 26 tháng trước đến ngày 25 tháng này. 3 khối: Trực tối (ô T), Trực trưa (ô TR), SÁNG + 19H (ô S).
  - Trực tối : ô T màu đỏ (N, TK, Miss, FC, FB) = 4 giờ; ô T màu vàng (hoặc màu khác) hoặc dạng T/TK, T/Miss, T/FC, T/FB = 3 giờ.
               File CSV không có màu -> mã bắt đầu bằng T = 3 giờ, mã N = 4 giờ, TK/Miss/FC/FB tính theo tùy chọn (mặc định 4 giờ, tức ô đỏ).
  - Trực trưa: ô TR có ca = 1 giờ        - SÁNG + 19H: ô S có ca = 1 giờ
Mã tính là có ca: S, S+, TR, N, T, TK, Miss, FB, FC(+số) và dạng ghép (TK/Miss, T/TK, S+/FC14...).
Không tính: trống, x, OFF, OFF/2, P, P/2, CH, NKL, Nghỉ việc, Mail, Z, 19h.
"""
import csv
import datetime as dt
import re
import unicodedata
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.styles.colors import COLOR_INDEX
from openpyxl.utils import get_column_letter as col_letter
from openpyxl.worksheet.hyperlink import Hyperlink

WK = ["Thứ 2", "Thứ 3", "Thứ 4", "Thứ 5", "Thứ 6", "Thứ 7", "CN"]        # date.weekday(): 0 = Thứ 2
BLOCK = {"CH", "OFF", "P", "NKL", "NGHỈ VIỆC", "NGHỈ"}
INCLUDE = re.compile(r"^(S\+?|TR|N|T\+?|TK|MISS|FB\+?|FC\d*)$")
PINK = "EA9999"


def norm(s):
    return re.sub(r"\s+", " ", "" if s is None else str(s)).strip()


def fold(s):
    s = unicodedata.normalize("NFD", norm(s).replace("đ", "d").replace("Đ", "D"))
    return "".join(c for c in s if unicodedata.category(c) != "Mn").lower()


def tokens(cell):
    return [t.strip() for t in norm(cell).upper().split("/") if t.strip()]


def is_work(cell):
    t = tokens(cell)
    if not t or any(x in BLOCK for x in t):
        return False
    return any(INCLUDE.match(x) for x in t)


def color_class(rgb):
    """'red' | 'yellow' | 'other' (có tô màu khác) | None (không tô / trắng) theo màu nền ô (ARGB/RGB)."""
    if not rgb or not isinstance(rgb, str):
        return None
    s = rgb[-6:]
    try:
        r, g, b = int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)
    except ValueError:
        return None
    mx, mn = max(r, g, b), min(r, g, b)
    if mn >= 235:
        return None
    if mx < 80:
        return "other"
    sat = (mx - mn) / mx
    if sat < 0.2:
        return "other"
    d = mx - mn
    if mx == r:
        h = ((g - b) / d) % 6
    elif mx == g:
        h = (b - r) / d + 2
    else:
        h = (r - g) / d + 4
    h = (h * 60) % 360
    if h <= 25 or h >= 340:
        return "red"
    if 40 <= h <= 70 and sat >= 0.3:
        return "yellow"
    return "other"


def hours_t(cell, color, def_amb, colors_ok=False):
    """Giờ ô T -> (giờ, cần_kiểm_tra, lý_do) hoặc None nếu không có ca.
    colors_ok = file có đọc được màu ô T: đỏ = 4 giờ, màu khác = 3 giờ."""
    if not is_work(cell):
        return None
    if colors_ok and color == "red":
        return 4, False, "ô đỏ"
    if colors_ok and color in ("yellow", "other"):
        return 3, False, "ô vàng" if color == "yellow" else "ô không đỏ"
    t = tokens(cell)
    if t[0] in ("T", "T+"):
        return 3, False, "mã T"
    if "N" in t:
        return 4, False, "mã N"
    return def_amb, True, "chưa rõ màu ô"


# ----------------------------------------------------------------------------- đọc file
def _find_header(rows):
    for i, a in enumerate(rows):
        if len(a) > 8 and [norm(x).upper() for x in a[4:9]] == ["S", "HC-S", "TR", "HC-C", "T"]:
            return i
    return -1


def _val(v):
    """Giá trị ô (xlsx) -> chuỗi: số nguyên 8821.0 -> '8821'; ngày -> số ngày trong tháng."""
    if v is None:
        return ""
    if isinstance(v, (dt.datetime, dt.date)):
        return str(v.day)
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


def _as_day(v):
    """Ô ngày (26, 26.0, '26', datetime) -> (số ngày 1..31, date hoặc None); không phải ngày -> None."""
    if isinstance(v, dt.datetime):
        return v.day, v.date()
    if isinstance(v, dt.date):
        return v.day, v
    t = _val(v).strip()
    if re.fullmatch(r"\d{1,2}", t) and 1 <= int(t) <= 31:
        return int(t), None
    return None


def _fill_color(cell):
    """Màu nền ô -> 'red' | 'yellow' | 'other' | None. Chỉ đọc được màu tô trực tiếp (không đọc định dạng có điều kiện)."""
    try:
        f = getattr(cell, "fill", None)
        if f is not None and f.fill_type == "solid" and f.fgColor is not None:
            fg = f.fgColor
            if fg.type == "rgb":
                return color_class(fg.rgb)
            if fg.type == "indexed" and isinstance(fg.indexed, int) and fg.indexed < len(COLOR_INDEX):
                return color_class(COLOR_INDEX[fg.indexed])
    except Exception:                                           # noqa: BLE001
        pass
    return None


def _parse(raw, cells):
    """raw: bảng giá trị gốc; cells: bảng đối tượng ô (để đọc màu) hoặc None (CSV)."""
    rows = [[_val(v) for v in r] for r in raw]
    hs = _find_header(rows)
    if hs < 0:
        raise ValueError("không có dòng tiêu đề ca (S, HC-S, TR, HC-C, T)")
    dr, first = -1, None
    for r in range(hs - 1, max(-1, hs - 16), -1):
        if len(raw[r]) > 4 and _as_day(raw[r][4]):
            dr = r
            break
    if dr < 0:
        above = [(r + 1, _val(raw[r][4]) if len(raw[r]) > 4 else "") for r in range(max(0, hs - 6), hs)]
        raise ValueError(f"có dòng tiêu đề ca ở dòng {hs + 1} nhưng không thấy dòng ngày phía trên "
                         f"(giá trị cột E các dòng trên: {above})")
    day_nums = []
    for k in range(40):
        i = 4 + 5 * k
        d = _as_day(raw[dr][i]) if i < len(raw[dr]) else None
        if not d:
            break
        if k == 0:
            first = d[1]
        day_nums.append(d[0])
        if k > 0 and d[0] == 25:
            break
    title = None
    for r in rows[:10]:
        for c in r:
            m = re.search(r"TH[ÁA]NG\s*(\d{1,2})\s*/\s*(\d{4})", str(c), re.I)
            if m:
                title = (int(m.group(1)), int(m.group(2)))
                break
        if title:
            break
    nd = len(day_nums)
    people, n_red, n_yel = [], 0, 0
    for r in range(hs + 1, len(rows)):
        a = rows[r]
        if len(a) < 4:
            continue
        pid, name = norm(a[2]), norm(a[3])
        if not re.fullmatch(r"\d{3,6}", pid) or not name:
            continue
        cl, colors = [], []
        for i in range(nd):
            base = 4 + 5 * i
            cl.append([norm(a[base + j]) if base + j < len(a) else "" for j in range(5)])
            col = None
            if cells is not None and base + 4 < len(cells[r]):
                col = _fill_color(cells[r][base + 4])
            colors.append(col)
            n_red += col == "red"
            n_yel += col == "yellow"
        people.append(dict(id=pid, name=name, line=norm(a[0]), cells=cl, colors=colors))
    return dict(day_nums=day_nums, nd=nd, title=title, people=people, has_colors=cells is not None,
                n_red=n_red, n_yellow=n_yel, first_date=first)


def target_month(today=None):
    """Tháng của kỳ OT đang làm: kỳ kết thúc ngày 25; từ ngày 26 trở đi tính sang tháng sau."""
    t = today or dt.date.today()
    return (t.month, t.year) if t.day <= 25 else ((t.month % 12) + 1, t.year + (t.month == 12))


def _sheet_digits(n):
    return re.sub(r"\D", "", n)


def _by_month(names, mm, yy):
    keys = {f"{mm:02d}{yy}", f"{mm}{yy}"}
    hit = [n for n in names if _sheet_digits(n) in keys]
    return sorted(hit, key=lambda n: (not fold(n).startswith("thang"), names.index(n)))


def _hint_sheets(names, hint):
    """Tên sheet người dùng nhập -> danh sách sheet phù hợp, sheet khớp nhất đứng đầu.
    Hiểu cả cách nhập theo tháng: '12', 'T12', 'Tháng 12', '12/2026', '122026'."""
    h = fold(hint).strip()
    m, y = target_month()
    mt = re.fullmatch(r"(?:t|th|thang)?\s*0?(\d{1,2})\s*[/_.\- ]?\s*(\d{4})?", h)
    if mt and 1 <= int(mt.group(1)) <= 12:
        mm, yy = int(mt.group(1)), mt.group(2)
        if yy:
            hit = _by_month(names, mm, int(yy))
        else:                                                    # không nêu năm: lấy năm gần kỳ hiện tại nhất có sheet
            hit = []
            for cand in sorted((y - 1, y, y + 1), key=lambda c: abs((c * 12 + mm) - (y * 12 + m))):
                hit = _by_month(names, mm, cand)
                if hit:
                    break
        if hit:
            return hit
    exact = [n for n in names if fold(n) == h]
    start = [n for n in names if fold(n).startswith(h) and n not in exact]
    part = [n for n in names if h in fold(n) and n not in exact and n not in start]
    return exact + start + part


def _ordered_sheets(wb, hint):
    names = list(wb.sheetnames)
    if hint:
        sel = _hint_sheets(names, hint)
        if not sel:
            raise ValueError(f"Không có sheet nào khớp '{hint}'. Các sheet trong file: " + ", ".join(names))
        return sel
    m, y = target_month()
    keys = {f"{m:02d}{y}", f"{m}{y}", f"{m:02d}{y % 100:02d}"}
    pat = re.compile(rf"(?<!\d)0?{m}(?!\d)")

    def score(n):
        d = _sheet_digits(n)
        if d in keys:
            return 0
        if pat.search(fold(n)) and str(y) in n:
            return 1
        return 2
    return sorted(names, key=score)


def load_schedule(path, sheet_hint=""):
    path = Path(path)
    if path.suffix.lower() == ".csv":
        with open(path, newline="", encoding="utf-8-sig") as f:
            raw = [list(r) for r in csv.reader(f)]
        try:
            s = _parse(raw, None)
        except ValueError as e:
            raise ValueError("Không đọc được lịch trực: " + str(e)) from None
        s["sheet"] = ""
        return s
    wb = load_workbook(str(path), read_only=True, data_only=True)
    tried = []
    for name in _ordered_sheets(wb, sheet_hint):
        ws = wb[name]
        try:
            cells = [list(r) for r in ws.iter_rows(min_row=1, max_row=1500, max_col=175)]
            raw = [[getattr(c, "value", None) for c in r] for r in cells]
            s = _parse(raw, cells)
            if not s["people"]:
                raise ValueError("không có dòng nhân viên (cột đầu số + tên)")
            s["sheet"] = name
            if not sheet_hint and s["title"] and s["title"] != target_month():
                tried.append(f"- Sheet '{name}': là tháng {s['title'][0]}/{s['title'][1]}, không phải kỳ hiện tại")
                continue
            wb.close()
            return s
        except ValueError as e:
            tried.append(f"- Sheet '{name}': {e}")
    raise ValueError("Không tìm thấy sheet đúng tháng " + "%d/%d" % target_month() + " (hãy nhập tên sheet vào ô 'Tên sheet').\n" + "\n".join(tried[:20]))


def build_dates(month, year, nd, start_day=26):
    y, m = (year, month - 1) if month > 1 else (year - 1, 12)
    start = dt.date(y, m, start_day)
    return [start + dt.timedelta(days=i) for i in range(nd)]


# ----------------------------------------------------------------------------- chọn người
def pick_people(sched, text):
    """text: các đầu số / tên cách nhau bởi dấu phẩy, chấm phẩy hoặc xuống dòng."""
    toks = [t.strip() for t in re.split(r"[,;\n]+", text or "") if t.strip()]
    if not toks:
        raise ValueError("Chưa nhập người cần điền OT. Nhập đầu số hoặc tên (nhiều người: cách nhau dấu phẩy), "
                         "ví dụ: 8821, 8815")
    out, seen = [], set()
    for t in toks:
        # "8821 8815" (cách nhau bằng khoảng trắng) cũng được nếu toàn là số
        parts = t.split() if all(re.fullmatch(r"\d+", p) for p in t.split()) else [t]
        for q in parts:
            if re.fullmatch(r"\d+", q):
                found = [p for p in sched["people"] if p["id"] == q]
            else:
                fq = fold(q)
                found = [p for p in sched["people"] if fq in fold(p["name"])]
                if len(found) > 1:
                    lst = "; ".join(f"{p['id']} {p['name']}" for p in found[:8])
                    raise ValueError(f"'{q}' khớp {len(found)} người: {lst}{'...' if len(found) > 8 else ''}. "
                                     "Hãy nhập đầu số hoặc tên đầy đủ hơn.")
            if not found:
                raise ValueError(f"Không tìm thấy '{q}' trong file lịch trực (kiểm tra lại đầu số / tên).")
            for p in found:
                if id(p) not in seen:
                    seen.add(id(p))
                    out.append(p)
    return out


# ----------------------------------------------------------------------------- tính giờ
def compute(p, def_amb, colors_ok=False):
    toi, trua, sang, detail = [], [], [], []
    for cells, col in zip(p["cells"], p["colors"]):
        s = 1 if is_work(cells[0]) else None
        tr = 1 if is_work(cells[2]) else None
        t = hours_t(cells[4], col, def_amb, colors_ok)
        sang.append(s)
        trua.append(tr)
        toi.append(t[0] if t else None)
        detail.append(dict(cells=cells, color=col, toi=t[0] if t else None, flag=bool(t and t[1]),
                           why=t[2] if t else "", trua=tr, sang=s))
    sm = lambda a: sum(x or 0 for x in a)                      # noqa: E731
    return dict(id=p["id"], name=p["name"], toi=toi, trua=trua, sang=sang, detail=detail,
                totals=dict(toi=sm(toi), trua=sm(trua), sang=sm(sang), all=sm(toi) + sm(trua) + sm(sang)),
                flagged=sum(1 for d in detail if d["flag"]))


# ----------------------------------------------------------------------------- xuất Excel
def file_name(today=None):
    d = today or dt.date.today()
    return f"Giờ OT tháng {d.month} - {d.day:02d}-{d.month:02d}-{d.year}.xlsx"


def write_workbook(results, dates, month, year, def_amb, detail, out_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "OT"
    nd = len(dates)
    c0 = 4
    c_last, c_tot = c0 + nd - 1, c0 + nd
    F = lambda **k: Font(name="Arial", size=k.pop("size", 10), **k)      # noqa: E731
    thin = Side(style="thin", color="999999")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    pink = PatternFill("solid", fgColor=PINK)
    ctr = Alignment(horizontal="center", vertical="center")
    ws.column_dimensions["A"].width = 8
    ws.column_dimensions["B"].width = 9
    ws.column_dimensions["C"].width = 28
    for i in range(nd):
        ws.column_dimensions[col_letter(c0 + i)].width = 5.5
    ws.column_dimensions[col_letter(c_tot)].width = 10
    fmt = lambda d: f"{d.day:02d}/{d.month:02d}/{d.year}"           # noqa: E731
    ws["A1"] = f"GIỜ OT THÁNG {month}/{year}  ({fmt(dates[0])} – {fmt(dates[-1])})"
    ws["A1"].font = F(bold=True, size=13)
    
    r = 4
    for title, key in (("Trực tối", "toi"), ("Trực trưa", "trua"), ("SÁNG + 19H", "sang")):
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
        c = ws.cell(r, 2, title)
        c.fill, c.font, c.alignment, c.border = pink, F(bold=True), ctr, border
        ws.cell(r, 3).border = border
        for i, d in enumerate(dates):
            for rr, v in ((r + 1, WK[d.weekday()]), (r + 2, d.day)):
                x = ws.cell(rr, c0 + i, v)
                x.fill, x.font, x.alignment, x.border = pink, F(bold=True, size=9), ctr, border
        for rr, txt in ((r + 1, "Tổng giờ"), (r + 2, None)):
            x = ws.cell(rr, c_tot, txt)
            x.fill, x.font, x.alignment, x.border = pink, F(bold=True, size=9), ctr, border
        for col, txt in ((1, "Copy"), (2, "Đầu số"), (3, "Tên")):
            x = ws.cell(r + 2, col, txt)
            x.fill, x.font, x.alignment, x.border = pink, F(bold=True), ctr, border
        rr = r + 3
        for p in results:
            x = ws.cell(rr, 2, int(p["id"]) if p["id"].isdigit() else p["id"])
            x.font, x.alignment, x.border = F(bold=True), ctr, border
            x = ws.cell(rr, 3, p["name"])
            x.font, x.border = F(bold=True), border
            rng = f"{col_letter(c0)}{rr}:{col_letter(c_last)}{rr}"
            cp = ws.cell(rr, 1, "Copy")
            cp.hyperlink = Hyperlink(ref=cp.coordinate, location=f"OT!{rng}", tooltip="Bấm để chọn dãy giờ rồi Ctrl+C",
                                     display="Copy")
            cp.font = F(bold=True, color="1F4FD8", underline="single")
            cp.alignment, cp.border = ctr, border
            for i in range(nd):
                v = p[key][i]
                x = ws.cell(rr, c0 + i, v)
                x.alignment, x.border, x.font = ctr, border, F()
            x = ws.cell(rr, c_tot, f"=SUM({rng})")
            x.font, x.alignment, x.border = F(bold=True), ctr, border
            rr += 1
        r = rr + 1

    if detail:
        w2 = wb.create_sheet("Chi tiết")
        hdr = ["Đầu số", "Tên", "Ngày", "Thứ", "S", "HC-S", "TR", "HC-C", "T", "Màu ô T", "OT tối", "OT trưa",
               "OT sáng", "Ghi chú"]
        for j, h in enumerate(hdr, 1):
            x = w2.cell(1, j, h)
            x.fill, x.font, x.alignment, x.border = pink, F(bold=True), ctr, border
        k = 2
        for p in results:
            for i, d in enumerate(p["detail"]):
                if d["toi"] is None and d["trua"] is None and d["sang"] is None:
                    continue
                note = f"Chưa rõ màu ô - tạm tính {d['toi']}h" if d["flag"] else d["why"]
                row = [p["id"], p["name"], fmt(dates[i]), WK[dates[i].weekday()], *d["cells"],
                       {"red": "Đỏ", "yellow": "Vàng"}.get(d["color"], ""), d["toi"], d["trua"], d["sang"], note]
                for j, v in enumerate(row, 1):
                    x = w2.cell(k, j, v if v != "" else None)
                    x.font, x.border = F(), border
                    if j not in (2, 14):
                        x.alignment = ctr
                k += 1
        for j, w in enumerate([9, 26, 12, 8, 7, 7, 7, 7, 9, 9, 8, 8, 8, 30], 1):
            w2.column_dimensions[col_letter(j)].width = w
        w2.freeze_panes = "A2"
    wb.save(str(out_path))


# ----------------------------------------------------------------------------- chạy trọn quy trình
def run_pipeline(src, people_text, detail, out_dir, log=print, progress=lambda *a: None, def_amb=4, sheet=""):
    progress(0, 4, "Đang đọc file lịch trực...")
    sched = load_schedule(src, sheet)
    if sched.get("sheet"):
        log(f"Đọc từ sheet: {sched['sheet']}")
    if not sched["people"]:
        raise ValueError("Không tìm thấy dòng nhân viên nào (cột đầu số + tên) trong file lịch trực.")
    def_amb = 3 if def_amb == 3 else 4
    colors_ok = Path(src).suffix.lower() != ".csv" and (sched["n_red"] + sched["n_yellow"]) > 0
    log(f"Đã đọc {len(sched['people'])} người, {sched['nd']} ngày.")
    if Path(src).suffix.lower() == ".csv":
        log("File CSV không có màu ô: mã N tính 4 giờ, mã T hoặc T/... tính 3 giờ, mã TK/Miss/FC/FB tính 4 giờ. "
            "Nên dùng file .xlsx để đọc đúng màu đỏ (4 giờ) / vàng (3 giờ).")
    else:
        log(f"Màu ô T đọc được: {sched['n_red']} đỏ, {sched['n_yellow']} vàng.")
        if not colors_ok:
            log("CẢNH BÁO: không thấy ô T nào tô màu đỏ/vàng trong cả file (có thể màu đặt bằng định dạng có điều kiện) - "
                "tool phải tính theo mã ca: N = 4 giờ, T hoặc T/... = 3 giờ, TK/Miss/FC/FB = 4 giờ. Hãy kiểm tra lại kết quả.")
    progress(1, 4, "Đang chọn người...")
    chosen = pick_people(sched, people_text)
    today = dt.date.today()
    if sched.get("first_date"):
        dates = [sched["first_date"] + dt.timedelta(days=i) for i in range(sched["nd"])]
        month, year = dates[-1].month, dates[-1].year
    else:
        month, year = sched["title"] if sched["title"] else target_month(today)
        dates = build_dates(month, year, sched["nd"], sched["day_nums"][0])
    log(f"Kỳ OT: {dates[0]:%d/%m/%Y} – {dates[-1]:%d/%m/%Y}")
    progress(2, 4, "Đang tính giờ OT...")
    results = [compute(p, def_amb, colors_ok) for p in chosen]
    for p in results:
        t = p["totals"]
        n_red = sum(1 for d in p["detail"] if d["toi"] is not None and d["color"] == "red")
        n_oth = sum(1 for d in p["detail"] if d["toi"] is not None and d["color"] in ("yellow", "other"))
        n_no = sum(1 for d in p["detail"] if d["toi"] is not None and d["color"] is None)
        extra = f" | ô T: {n_red} đỏ (4h), {n_oth} vàng/màu khác (3h)"
        if colors_ok and n_no:
            extra += f", {n_no} ô không đọc được màu (tính theo mã ca)"
        log(f"{p['id']} {p['name']}: {t['all']} giờ (tối {t['toi']}h, trưa {t['trua']}h, sáng {t['sang']}h)" + extra)
    progress(3, 4, "Đang xuất file Excel...")
    out = Path(out_dir) / file_name(today)
    write_workbook(results, dates, month, year, def_amb, detail, out)
    progress(4, 4, "Hoàn tất.")
    return results, out
