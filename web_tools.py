# -*- coding: utf-8 -*-
"""Danh sách công cụ của bản web: giao diện (menu / tab / ô nhập / tùy chọn) và hàm chạy.

Mỗi công cụ gọi LẠI nguyên các hàm xử lý trong modules/ (cùng hàm mà bản máy tính dùng), nên kết quả giống hệt.
Muốn thêm công cụ mới: thêm 1 dòng vào MENU + 1 hàm @tool(...) bên dưới.
"""
import web_compat

web_compat.install_tk_stub()
web_compat.ensure_libs()

from pathlib import Path  # noqa: E402

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
SPEC = {}                                      # id -> mô tả công cụ (gửi cho trình duyệt)
RUNNERS = {}                                   # id -> hàm chạy

REASON_TYPE = "13 - Điều chỉnh/thay thế cho hóa đơn do sai sót"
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

# ----------------------------------------------------------------------------- khai báo công cụ
def F(key, label, template=None, required=True, accept=".xlsx,.xlsm", hint=""):
    """Ô chọn file. `template` được giữ lại cho tương thích nhưng BỎ QUA: bản web không lưu file mẫu nào,
    người dùng phải tải lên file mẫu của mình ở mỗi lần chạy."""
    return dict(key=key, label=label, template=None, required=required, accept=accept, hint=hint)


def reason_opt():
    return dict(key="reason", type="text", label="Lý do thay thế", default="", confirm_empty=True,
                placeholder="Nhập lý do thay thế (cột bắt buộc trên hệ thống)",
                hint=f"Loại lý do thay thế luôn là: {REASON_TYPE}")


def save_bk_opt(label="Lưu thêm file Bảng kê đã xử lý"):
    return dict(key="save_bk", type="checkbox", label=label, default=True)


def split_opt():
    return dict(key="do_split", type="checkbox", default=True,
                label="Tự động tách thành các file dưới 1000 dòng nếu vượt 999 dòng",
                hint="Giữ nguyên 4 dòng đầu của file mẫu, không cắt đôi hóa đơn. Bỏ tích nếu muốn xuất 1 file tổng.")


def tool(tool_id, **spec):
    def deco(fn):
        spec["id"] = tool_id
        spec.setdefault("run_label", "BẮT ĐẦU XỬ LÝ")
        spec.setdefault("options", [])
        SPEC[tool_id] = spec
        RUNNERS[tool_id] = fn
        return fn
    return deco


# --- 1. Nhập tách file ------------------------------------------------------------------------
def _nhap(ctx, mode):
    from modules import nhap_tach_file as m
    n, files, _full = m.run_pipeline(mode, ctx.path("source"), ctx.path("template"), ctx.out_dir,
                                     max_rows=ctx.opt("max_rows"), keep_full=ctx.opt("keep_full"),
                                     log=ctx.log, progress=ctx.progress)
    return f"Đã nhập {n:,} dòng, xuất {len(files)} file."


_NHAP_OPTS = [
    dict(key="max_rows", type="number", label="Số dòng tối đa / file", default=999, min=5, max=100000),
    dict(key="keep_full", type="checkbox", label="Lưu thêm 1 file đầy đủ (chưa tách)", default=False),
]


@tool("nhap_hdbh", tab="HÓA ĐƠN BÁN HÀNG (HDBH)", heading="Hóa đơn bán hàng (HDBH)", note=NOTE_IMPORT,
      intro="Chọn loại hóa đơn ở tab phía trên → nhập bảng kê vào mẫu import → tách thành các file dưới 1000 dòng.",
      run_label="BẮT ĐẦU NHẬP VÀ TÁCH", options=_NHAP_OPTS,
      fields=[F("source", "1. FILE BẢNG KÊ HDBH (ĐẦU VÀO)"),
              F("template", "2. FILE MẪU IMPORT HDBH", template="hdbh_import")])
def run_nhap_hdbh(ctx):
    return _nhap(ctx, "hdbh")


@tool("nhap_gtgt", tab="HÓA ĐƠN GIÁ TRỊ GIA TĂNG (GTGT)", heading="Hóa đơn giá trị gia tăng (GTGT)",
      note=NOTE_IMPORT, run_label="BẮT ĐẦU NHẬP VÀ TÁCH", options=_NHAP_OPTS,
      intro="Chọn loại hóa đơn ở tab phía trên → nhập bảng kê vào mẫu import → tách thành các file dưới 1000 dòng.",
      fields=[F("source", "1. FILE BẢNG KÊ GTGT (ĐẦU VÀO)"),
              F("template", "2. FILE MẪU IMPORT GTGT", template="gtgt_import")])
def run_nhap_gtgt(ctx):
    return _nhap(ctx, "gtgt")


# --- 2. Tách file -----------------------------------------------------------------------------
@tool("tach_file", tab="Tách file import HDDT", heading="CÔNG CỤ TÁCH BẢNG KÊ HÓA ĐƠN", note=NOTE_SPLIT,
      intro="Chọn file bảng kê đầu vào, hệ thống trả về các file đã tách.", run_label="BẮT ĐẦU TÁCH FILE",
      fields=[F("source", "FILE IMPORT ĐÃ CÓ DỮ LIỆU (ĐẦU VÀO)")],
      options=[dict(key="max_rows", type="number", label="Số dòng tối đa / file", default=999, min=5, max=100000),
               dict(key="header_rows", type="number", label="Số dòng tiêu đề giữ lại", default=4, min=1, max=50)])
def run_tach_file(ctx):
    from modules import tach_file as m
    files = m.split_file(ctx.path("source"), ctx.out_dir, header_rows=ctx.opt("header_rows"),
                         max_rows=ctx.opt("max_rows"), log=ctx.log, progress=ctx.progress)
    return f"Đã tách thành {len(files)} file."


# --- 2b. Tách file khôi phục từ Lịch sử thao tác ------------------------------------------------
def _khoi_phuc(loai, ten):
    @tool(f"khoi_phuc_{loai}", tab=f"Tách file khôi phục {ten}", heading=f"TÁCH FILE KHÔI PHỤC {ten.upper()}",
          intro=f"Chọn file Lịch sử thao tác {ten}, hệ thống giữ lại Thời gian, Tên và Mã {ten}.",
          note="Lấy phần sau 'tên:' và sau 'Mã:' (đến trước dấu phẩy) trong cột Chi tiết. Một ô có nhiều mục sẽ tách thành nhiều dòng.",
          run_label="BẮT ĐẦU TÁCH FILE",
          fields=[F("source", f"FILE LỊCH SỬ THAO TÁC {ten.upper()} (ĐẦU VÀO)")])
    def run_khoi_phuc(ctx):
        from modules import khoi_phuc as m
        _path, n, skipped = m.run(loai, ctx.path("source"), ctx.out_dir, log=ctx.log)
        extra = f" Bỏ qua {skipped:,} dòng không có Mã và tên." if skipped else ""
        return f"Đã tách {n:,} mục {ten}." + extra


for _loai, _ten in (("hh", "hàng hóa"), ("kh", "khách hàng"), ("ncc", "nhà cung cấp")):
    _khoi_phuc(_loai, _ten)


# --- 3. Đối chiếu hóa đơn ---------------------------------------------------------------------
@tool("doi_chieu", tab="Đối chiếu hóa đơn", heading="CÔNG CỤ SẮP XẾP & LỌC TRÙNG HÓA ĐƠN (KVS – KVE – SỔ)",
      intro="Tự động sắp xếp tăng dần • Tô màu Xanh (Trùng) / Đỏ (Không trùng) • Hỗ trợ chạy độc lập từng cặp",
      note=("Các file chấp nhận (chỉ cần có cột \"Mã hóa đơn\" hoặc \"Mã giao dịch\", tự nhận dạng vị trí cột): "
            "KVS: Chi tiết KVS Retail · Tổng quan KVS Retail · Chi tiết KVS Fnb · Tổng quan KVS Fnb  |  "
            "KVE: Tổng hợp KVE · Bảng kê tổng hợp · Bảng kê chi tiết  |  "
            "SỔ: Sổ chi tiết doanh thu (đọc hết mọi nhóm đến cuối file)  |  Định dạng: .xlsx .xlsm .csv"),
      run_label="SO SÁNH & XUẤT FILE EXCEL",
      fields=[F("kvs", "FILE KVS (CÓ CỘT MÃ HÓA ĐƠN)", required=False, accept=".xlsx,.xlsm,.csv"),
              F("kve", "FILE KVE (CÓ CỘT MÃ HÓA ĐƠN)", required=False, accept=".xlsx,.xlsm,.csv"),
              F("so", "FILE SỔ (MÃ GIAO DỊCH)", required=False, accept=".xlsx,.xlsm,.csv")],
      options=[dict(key="pairs", type="checkgroup", label="Tùy chọn các cặp file cần đối chiếu & xuất kết quả",
                    default=[], select_all="Chọn tất cả 3 cặp",
                    choices=[["KVS-KVE", "Cặp KVS – KVE   (Yêu cầu có file KVS và file KVE)"],
                             ["KVS-SO", "Cặp KVS – SỔ    (Yêu cầu có file KVS và file SỔ)"],
                             ["KVE-SO", "Cặp KVE – SỔ    (Yêu cầu có file KVE và file SỔ)"]])])
def run_doi_chieu(ctx):
    from modules import doi_chieu_hoa_don as m
    pairs = ctx.opt("pairs")
    if not pairs:
        raise ValueError("Vui lòng tích chọn ít nhất 1 cặp file cần đối chiếu!")
    names = {"KVS": ("kvs", "File KVS"), "KVE": ("kve", "File KVE"), "SO": ("so", "File SỔ")}
    need = [k for k in names if any(k in p.split("-") for p in pairs)]
    missing = [f"- {names[k][1]} (cần cho cặp có chứa {k.replace('SO', 'SỔ')})" for k in need
               if not ctx.path(names[k][0])]
    if missing:
        raise ValueError("Các cặp bạn chọn yêu cầu bổ sung file sau:\n\n" + "\n".join(missing))
    loaded = {}
    for i, k in enumerate(need, 1):
        ctx.log(f"Đang đọc, sắp xếp và lọc trùng {names[k][1]}...")
        ctx.progress(i - 1, len(need) + 1, f"Đang đọc {names[k][1]}...")
        loaded[k] = m.load_invoice_file(str(ctx.path(names[k][0])))
    out = ctx.out_dir / ("Ket_Qua_Doi_Chieu_" + "_va_".join(pairs) + ".xlsx")
    ctx.log("Đang xuất file Excel kết quả...")
    ctx.progress(len(need), len(need) + 1, "Đang xuất file Excel kết quả...")
    m.export_comparison_excel(pairs, loaded, str(out))
    return f"Đã xuất file đối chiếu: {out.name}"


# --- 4. Thay thế hàng loạt HÓA ĐƠN GTGT --------------------------------------------------------
_VAT = ["0", "5", "8", "10", "KCT", "KKKNT"]
_LABEL_TPL_GTGT = "FILE MẪU THAY THẾ TẢI XUỐNG TỪ PHẦN MỀM"


@tool("tt_1_muc", tab="Thay thế hàng loạt 1 mức thuế", heading="",
      intro="Bảng kê → đặt 1 mức thuế cho toàn bộ hàng hóa → Mau Thay The.", note=NOTE_IMPORT,
      fields=[F("source", "1. FILE BẢNG KÊ (ĐẦU VÀO)"),
              F("template", "2. " + _LABEL_TPL_GTGT, template="thay_the_gtgt")],
      options=[dict(key="vat", type="select", label="Chọn thuế suất mặc định cho toàn bộ hàng hóa", default="8",
                    choices=[[v, v] for v in _VAT],
                    hint="0, KCT, KKKNT → Tiền thuế GTGT = 0   |   5, 8, 10 → Tiền thuế GTGT = "
                         "(Thành tiền − Tiền chiết khấu) / 100 × Thuế suất"),
               reason_opt(), save_bk_opt(), split_opt()])
def run_tt_1_muc(ctx):
    from modules import Cong_cu_nhap_hoa_don_thay_the as t1
    n, out_tpl, _bk = t1.run_pipeline(ctx.path("source"), ctx.path("template"), ctx.out_dir, ctx.opt("vat"),
                                      ctx.opt("reason"), ctx.opt("save_bk"), log=ctx.log, progress=ctx.progress,
                                      ask_split=lambda total: ctx.opt("do_split"))
    return f"Đã nhập {n:,} dòng vào file mẫu."


@tool("tt_nhieu_muc", tab="Thay thế hàng loạt nhiều mức thuế", heading="",
      intro="Bảng kê + File hàng hóa đã thiết lập thuế → mỗi hàng hóa một mức thuế → Mau Thay The.",
      note=NOTE_IMPORT,
      fields=[F("source", "1. FILE BẢNG KÊ (ĐẦU VÀO)"),
              F("goods", "2. FILE HÀNG HÓA ĐÃ THIẾT LẬP THUẾ"),
              F("template", "3. " + _LABEL_TPL_GTGT, template="thay_the_gtgt")],
      options=[dict(key="info", type="info",
                    label="Mức thuế lấy theo từng hàng hóa trong \"File hàng hóa đã thiết lập thuế\" "
                          "(ưu tiên: Tên hàng trên hóa đơn điện tử → Tên hàng → Mã hàng). "
                          "Tiền VAT = Thành tiền / 100 × % VAT   |   Tổng tiền = Thành tiền + Tiền VAT"),
               dict(key="default_vat", type="select", default="",
                    label="Mức thuế mặc định cho các hàng hóa chưa có thuế trong file hàng hóa",
                    choices=[["", "(Để trống % VAT, Tiền VAT, Tổng tiền)"]] + [[v, v] for v in _VAT]),
               reason_opt(), save_bk_opt(), split_opt()])
def run_tt_nhieu_muc(ctx):
    from modules import thay_the_hang_loat as m
    res = m.run_pipeline_multi(ctx.path("source"), ctx.path("template"), ctx.path("goods"), ctx.out_dir,
                               ctx.opt("reason"), ctx.opt("save_bk"), log=ctx.log, progress=ctx.progress,
                               ask_split=lambda total: ctx.opt("do_split"), ask_default=None,
                               default_vat=ctx.opt("default_vat") or "")
    n, unmatched = res[0], res[3]
    return f"Đã nhập {n:,} dòng vào file mẫu" + (f" ({unmatched:,} dòng chưa khớp mức thuế)." if unmatched else ".")


@tool("zero_gtgt", tab="Thay thế hàng loạt hóa đơn về =0", heading="",
      intro="Bảng kê GTGT → đưa Số lượng, Thành tiền, Chiết khấu, Thuế suất, Tiền thuế, Tổng tiền về 0 "
            "(giữ Đơn giá) → copy vào file thay thế → tự tách file < 1000 dòng.",
      note=NOTE_IMPORT,
      fields=[F("source", "1. FILE BẢNG KÊ (ĐẦU VÀO)"),
              F("template", "2. FILE THAY THẾ TẢI XUỐNG TỪ PHẦN MỀM", template="thay_the_gtgt")],
      options=[reason_opt(), save_bk_opt()])
def run_zero_gtgt(ctx):
    from modules import zero_gtgt as m
    n, _first, _bk, n_files = m.run_pipeline_zero(ctx.path("source"), ctx.path("template"), ctx.out_dir,
                                                  ctx.opt("reason"), ctx.opt("save_bk"),
                                                  log=ctx.log, progress=ctx.progress)
    return f"Đã nhập {n:,} dòng, xuất {n_files} file."


# --- 5. Thay thế hàng loạt HD HDBH -------------------------------------------------------------
_LABEL_SRC_GIAM = "1. FILE BẢNG KÊ THAY THẾ GIẢM THUẾ (ĐẦU VÀO)"
_LABEL_TPL_GIAM = "2. FILE MẪU HÓA ĐƠN THAY THẾ HDBH"


@tool("giam_thue", tab="Bổ sung giảm thuế", heading="",
      intro="Bảng kê thay thế giảm thuế → tính Số tiền giảm thuế + Tổng tiền → copy vào file mẫu hóa đơn thay thế "
            "HDBH → tách file dưới 1000 dòng.",
      note=NOTE_IMPORT,
      fields=[F("source", _LABEL_SRC_GIAM), F("template", _LABEL_TPL_GIAM, template="thay_the_hdbh")],
      options=[dict(key="level", type="radio", label="Mốc giảm thuế", default="1",
                    choices=[["1", "1%"], ["2", "2%"], ["3", "3%"], ["5", "5%"]],
                    hint="Số tiền giảm thuế = (Thành tiền − Tiền chiết khấu) × 20% × mốc   |   "
                         "Tổng tiền = (Thành tiền − Tiền chiết khấu) − Số tiền giảm thuế"),
               reason_opt(),
               dict(key="round_dong", type="checkbox", label="Làm tròn Số tiền giảm thuế đến đồng", default=True),
               save_bk_opt("Lưu thêm file bảng kê đã xử lý"), split_opt()])
def run_giam_thue(ctx):
    from modules import giam_thue as g
    n, _first, _bk, outs = g.run_pipeline(ctx.path("source"), ctx.path("template"), ctx.out_dir, ctx.opt("level"),
                                          ctx.opt("reason"), ctx.opt("round_dong"), ctx.opt("save_bk"),
                                          log=ctx.log, progress=ctx.progress,
                                          ask_split=lambda total: ctx.opt("do_split"))
    return f"Đã nhập {n:,} dòng, xuất {len(outs)} file."


@tool("bo_giam_thue", tab="Bỏ giảm thuế", heading="",
      intro="Bảng kê thay thế giảm thuế → đặt Số tiền giảm thuế = 0, Tổng tiền = Thành tiền − Tiền chiết khấu → "
            "copy vào file mẫu hóa đơn thay thế HDBH → tách file dưới 1000 dòng.",
      note=NOTE_IMPORT,
      fields=[F("source", _LABEL_SRC_GIAM), F("template", _LABEL_TPL_GIAM, template="thay_the_hdbh")],
      options=[dict(key="info", type="info",
                    label="Số tiền giảm thuế = 0   |   Tổng tiền = Thành tiền − Tiền chiết khấu   |   "
                          "Tiền giảm thuế trong file mẫu = 0"),
               reason_opt(), save_bk_opt("Lưu thêm file bảng kê đã xử lý"), split_opt()])
def run_bo_giam_thue(ctx):
    from modules import bo_giam_thue as b
    n, _first, _bk, outs = b.run_pipeline(ctx.path("source"), ctx.path("template"), ctx.out_dir, ctx.opt("reason"),
                                          ctx.opt("save_bk"), log=ctx.log, progress=ctx.progress,
                                          ask_split=lambda total: ctx.opt("do_split"))
    return f"Đã nhập {n:,} dòng, xuất {len(outs)} file."


@tool("zero_hdbh", tab="Thay thế hàng loạt hóa đơn về =0", heading="",
      intro="Bảng kê HDBH → đưa Số lượng, Thành tiền, Chiết khấu, Thuế, Giảm thuế, Tổng tiền về 0 (giữ Đơn giá) → "
            "copy vào file thay thế → tự tách file < 1000 dòng.",
      note=NOTE_IMPORT,
      fields=[F("source", "1. FILE BẢNG KÊ (ĐẦU VÀO)"),
              F("template", "2. FILE THAY THẾ TẢI XUỐNG TỪ PHẦN MỀM", template="thay_the_hdbh")],
      options=[reason_opt(), save_bk_opt()])
def run_zero_hdbh(ctx):
    from modules import zero_hdbh as m
    n, _first, _bk, n_files = m.run_pipeline_hdbh(ctx.path("source"), ctx.path("template"), ctx.out_dir,
                                                  ctx.opt("reason"), ctx.opt("save_bk"),
                                                  log=ctx.log, progress=ctx.progress)
    return f"Đã nhập {n:,} dòng, xuất {n_files} file."



# --- 6. Tool Điền OT ---------------------------------------------------------------------------
NOTE_OT = ("Kỳ OT tính từ ngày 26 tháng trước đến ngày 25 tháng này. Đưa vào file lịch trực dạng .xlsx (Google Sheets: "
           "Tệp → Tải xuống → Microsoft Excel) để tool đọc được màu từng ô T. Điền 3 khối: Trực tối (ô T: màu đỏ = 4 giờ; "
           "màu vàng / màu khác = 3 giờ), Trực trưa (ô TR có ca = 1 giờ), SÁNG + 19H (ô S có ca = 1 giờ). Mã được tính: "
           "S, S+, TR, N, T, TK, Miss, FB, FC. Không tính: x, OFF, P, CH, NKL. Mỗi dòng trong file kết quả có ô Copy ở đầu "
           "dòng để chọn nhanh dãy giờ (không gồm đầu số, tên).")


@tool("dien_ot", tab="Tool Điền OT", heading="Tool Điền OT", note=NOTE_OT,
      intro="Đưa file lịch trực (.xlsx) vào → nhập đầu số / tên → xuất file OT đã điền sẵn ngày và số giờ.",
      run_label="BẮT ĐẦU TẠO FILE OT",
      fields=[F("source", "1. FILE LỊCH TRỰC (XLSX)", accept=".xlsx,.xlsm")],
      options=[dict(key="people", type="text", label="2. Đầu số hoặc tên người cần điền OT",
                    placeholder="Ví dụ: 8821, 8815 hoặc Vĩnh Kỳ",
                    hint="Nhiều người: cách nhau bằng dấu phẩy. Nhập tên (không cần dấu) nếu chỉ có 1 người khớp, "
                         "nếu trùng tên thì nhập đầu số."),
               dict(key="sheet", type="text", label="Tên sheet lịch trực (để trống = tự chọn sheet của tháng này)",
                    default="", placeholder="Ví dụ: Tháng 12_2026",
                    hint="File lịch trực nhiều sheet: để trống thì tool tự tìm sheet có tháng hiện tại; sai thì nhập đúng tên sheet."),
               dict(key="detail", type="checkbox", label='Thêm sheet "Chi tiết" (liệt kê từng ngày để đối chiếu)',
                    default=True)])
def run_dien_ot(ctx):
    from modules import dien_ot as m
    results, out = m.run_pipeline(ctx.path("source"), ctx.opt("people"), ctx.opt("detail"),
                                  ctx.out_dir, log=ctx.log, progress=ctx.progress, sheet=ctx.opt("sheet"))
    total = sum(p["totals"]["all"] for p in results)
    return f"Đã xuất {out.name}: {len(results)} người, tổng {total} giờ OT."


NOTE_MAV = ("Ghép 2 file theo Số hóa đơn (tìm theo tên cột 'Số hóa đơn' ở bảng kê và thẻ <SHDon> trong cột XML ở LSTN). "
            "Xuất các cột: STT, Ký hiệu, Mã hóa đơn, Số hóa đơn, Ngày hóa đơn, Tính chất hóa đơn, Trạng thái CQT, "
            "Ngày gửi (Ngày ký), Mã V. Hóa đơn thay thế / điều chỉnh không có Mã hóa đơn vẫn được liệt kê. "
            "Mọi trạng thái CQT (Phát hành lỗi, Chưa gửi CQT, CQT kiểm tra không hợp lệ, Gửi lỗi CQT...) đều được liệt kê nếu tìm thấy Mã V.")


@tool("loc_ma_v", tab="Lọc LSTN lấy nhanh mã V", heading="Lọc LSTN lấy nhanh mã V", note=NOTE_MAV,
      intro="Đưa file bảng kê và file lịch sử truyền nhận vào → tự xuất file liệt kê hóa đơn kèm Ngày gửi và Mã V.",
      run_label="BẮT ĐẦU LỌC MÃ V",
      fields=[F("bangke", "FILE BẢNG KÊ", accept=".xlsx,.xlsm"),
              F("lstn", "FILE LỊCH SỬ TRUYỀN NHẬN", accept=".xlsx,.xlsm")],
      options=[dict(key="only_number", type="checkbox", default=False,
                    label="Chỉ ghép theo Số hóa đơn (bỏ qua Ký hiệu)",
                    hint="Mặc định ghép theo Số hóa đơn + Ký hiệu, vì cùng một số có thể có ở nhiều ký hiệu khác nhau."),
               dict(key="latest", type="select", label="Hóa đơn được gửi nhiều lần", default="all",
                    choices=[("all", "Liệt kê tất cả các Mã V (lần mới nhất ở trên, dòng gửi gần nhất của hóa đơn gửi nhiều lần tô đỏ)"), ("latest", "Chỉ lấy Mã V của lần gửi mới nhất")]),
               dict(key="missing", type="checkbox", default=True,
                    label='Thêm sheet "Không có Mã V" (hóa đơn trong bảng kê không tìm thấy trong LSTN)')])
def run_loc_ma_v(ctx):
    from modules import loc_ma_v as m
    rows, missing, out = m.run_pipeline(ctx.path("bangke"), ctx.path("lstn"), ctx.out_dir, log=ctx.log,
                                        progress=ctx.progress, only_number=bool(ctx.opt("only_number")),
                                        latest_only=ctx.opt("latest") == "latest", with_missing=bool(ctx.opt("missing")))
    return f"Đã xuất {out.name}: {len({id(i) for i, _ in rows})} hóa đơn, {len(rows)} dòng Mã V."


# ----------------------------------------------------------------------------- MENU (khớp bản máy tính)
MENU = [
    dict(id="nhap", title="Nhập tách file HDDT hỗ trợ import", sub="HDBH  ·  GTGT",
         desc="Import lại hóa đơn lỗi nhanh chóng và tách sẵn file (2 chế độ: HDBH, GTGT)",
         tools=["nhap_hdbh", "nhap_gtgt"]),
    dict(id="tach", title="Tách file", sub="Import HDDT · Khôi phục dữ liệu",
         desc="Tách file import dưới 1000 dòng, tách file khôi phục hàng hóa, khách hàng, nhà cung cấp", tools=["tach_file", "khoi_phuc_hh", "khoi_phuc_kh", "khoi_phuc_ncc"]),
    dict(id="doichieu", title="Đối chiếu hóa đơn", sub="KVS  ·  KVE  ·  Sổ",
         desc="Check lọc trùng, kiểm tra lệch sổ và so sánh KVS, KVE, Sổ", tools=["doi_chieu"]),
    dict(id="gtgt", title="Thay thế hàng loạt HÓA ĐƠN GTGT", sub="1 mức  ·  nhiều mức  ·  về =0",
         desc="Thay thế hóa đơn hàng loạt theo 1 mức thuế, nhiều mức thuế hoặc đưa về = 0",
         tools=["tt_1_muc", "tt_nhieu_muc", "zero_gtgt"]),
    dict(id="hdbh", title="Thay thế hàng loạt HD HDBH", sub="Về =0  ·  bổ sung / bỏ giảm thuế",
         desc="Thay thế hàng loạt hóa đơn bán hàng (HDBH): đưa về = 0, bổ sung giảm thuế hoặc bỏ giảm thuế",
         tools=["giam_thue", "bo_giam_thue", "zero_hdbh"]),
    dict(id="mav", title="Lọc LSTN lấy nhanh mã V", sub="Bảng kê  ·  LSTN",
         desc="Ghép file bảng kê với file lịch sử truyền nhận theo Số hóa đơn, xuất Ngày gửi và Mã V",
         tools=["loc_ma_v"]),
    dict(id="ot", title="Tool Điền OT", sub="Lịch trực  ·  CSV  ·  XLSX",
         desc="Đưa file lịch trực vào, chọn người (đầu số hoặc tên), tự điền ngày và số giờ OT ra file Excel",
         tools=["dien_ot"]),
    dict(id="truyen", title="Truyền file", sub="Gofile  ·  lấy link nhanh", custom="truyen_file",
         desc="Chọn file, tải lên và lấy link ngay để gửi cho người cần nhận (dùng khi không truyền trực tiếp được qua Ultra)",
         tools=[]),
]


def menu_tools(menu_ids):
    """Tập id công cụ thuộc các nhóm menu cho phép."""
    return {t for m in MENU if m["id"] in menu_ids for t in m["tools"]}


def config(menu_ids=None):
    """Cấu hình gửi cho trình duyệt. menu_ids=None -> đủ mọi nhóm (admin); ngược lại chỉ các nhóm được phép."""
    return {"menu": [dict(m, tools=[SPEC[t] for t in m["tools"]])
                     for m in MENU if menu_ids is None or m["id"] in menu_ids]}
