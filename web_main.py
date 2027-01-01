#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
BỘ CÔNG CỤ HÓA ĐƠN ĐIỆN TỬ - BẢN CHẠY TRÊN TRÌNH DUYỆT

Chạy:   python web_main.py                  -> mở http://127.0.0.1:8765 (chỉ máy này truy cập được)
        python web_main.py --host 0.0.0.0   -> cho máy khác truy cập (triển khai thật: dùng Docker + Caddy, xem README)

BẢN NÀY BẮT BUỘC ĐĂNG NHẬP. Tài khoản tạo bằng:  python manage_users.py init
  - admin: dùng mọi công cụ; tài khoản thường: chỉ các nhóm công cụ được gán.
  - Không lưu file mẫu: mỗi lần chạy người dùng phải chọn file mẫu + file đầu vào của mình.
  - Hết phiên (đăng xuất / không thao tác quá HDDT_SESSION_MIN phút) -> xóa sạch dữ liệu của phiên đó.

Biến môi trường (tùy chọn):
    HDDT_MAX_MB         dung lượng tối đa mỗi lần tải lên (mặc định 150 MB)
    HDDT_KEEP_HOURS     số giờ tối đa giữ kết quả trên máy chủ (mặc định 1)
    HDDT_SESSION_MIN    phút không thao tác thì tự đăng xuất (mặc định 60)
    HDDT_SECURE_COOKIE  1 = cookie chỉ gửi qua HTTPS (đặt 1 khi chạy sau Caddy/HTTPS)
    HDDT_TRUST_PROXY    1 = lấy IP khách từ X-Forwarded-For (chỉ đặt 1 khi chạy sau Caddy/nginx)
    HDDT_DATA_DIR       thư mục dữ liệu (users.json, jobs/); mặc định ./data

Chỉ dùng thư viện chuẩn của Python + openpyxl. Toàn bộ phần xử lý dùng lại các module trong thư mục modules/.
"""
import argparse
import json
import os
import re
import secrets
import shutil
import socket
import sys
import threading
import time
import traceback
import webbrowser
import zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, quote, urlparse

import web_tools as wt              # cài sẵn "tkinter giả" rồi mới nạp các module xử lý
import auth

VERSION = "5.4"
BASE = wt.BASE_DIR
WEB_DIR = BASE / "web"
DATA_DIR = Path(os.environ.get("HDDT_DATA_DIR") or wt.DATA_DIR)
JOBS_DIR = DATA_DIR / "jobs"
MAX_BYTES = int(float(os.environ.get("HDDT_MAX_MB", "150")) * 1024 * 1024)
KEEP_SECONDS = float(os.environ.get("HDDT_KEEP_HOURS", "1")) * 3600
SESSION_IDLE = float(os.environ.get("HDDT_SESSION_MIN", "60")) * 60
SESSION_MAX = 12 * 3600                                    # tối đa 12 giờ kể từ lúc đăng nhập
SECURE_COOKIE = os.environ.get("HDDT_SECURE_COOKIE", "0") == "1"
TRUST_PROXY = os.environ.get("HDDT_TRUST_PROXY", "0") == "1"
NO_LOGIN = os.environ.get("HDDT_NO_LOGIN", "1") == "1"
COOKIE = "hddt_sid"

PUBLIC = {"/login": ("login.html", "text/html; charset=utf-8"), "/login.css": ("login.css", "text/css; charset=utf-8"),
          "/login.js": ("login.js", "application/javascript; charset=utf-8"),
          "/app.css": ("app.css", "text/css; charset=utf-8"), "/favicon.ico": ("favicon.ico", "image/x-icon")}
PRIVATE = {"/": ("index.html", "text/html; charset=utf-8"), "/index.html": ("index.html", "text/html; charset=utf-8"),
           "/app.js": ("app.js", "application/javascript; charset=utf-8"),
           "/truyen_file.js": ("truyen_file.js", "application/javascript; charset=utf-8")}
SEC_HEADERS = {
    "X-Content-Type-Options": "nosniff", "Referrer-Policy": "no-referrer",
    "Content-Security-Policy": "default-src 'self'; img-src 'self' data:; connect-src 'self' https://api.gofile.io https://*.gofile.io; frame-ancestors 'self' https://kpidvkh.vercel.app; base-uri 'none'; form-action 'self'",
}

USERS = auth.UserStore(DATA_DIR / "users.json")
THROTTLE = auth.LoginThrottle()
JOBS = {}
JOBS_LOCK = threading.Lock()
SESSIONS = {}                                              # sid -> {"user", "created", "last"}
SESS_LOCK = threading.Lock()


def new_session(user):
    sid = secrets.token_urlsafe(32)
    now = time.time()
    with SESS_LOCK:
        SESSIONS[sid] = {"user": user, "created": now, "last": now}
    return sid


def get_session(sid):
    """Trả về (phiên, bản ghi người dùng) nếu còn hiệu lực; mỗi lần gọi được tính là có thao tác."""
    if not sid:
        return None, None
    now = time.time()
    with SESS_LOCK:
        s = SESSIONS.get(sid)
        if s and (now - s["last"] > SESSION_IDLE or now - s["created"] > SESSION_MAX):
            SESSIONS.pop(sid, None)
            s = None
        if s:
            rec = USERS.get(s["user"])
            if rec is None:                                # tài khoản đã bị xóa -> ngắt phiên ngay
                SESSIONS.pop(sid, None)
                return None, None
            s["last"] = now
            return s, rec
    return None, None


def allowed_menus(rec):
    return None if rec["role"] == "admin" else set(rec.get("menus", []))


def purge_jobs_of(sid):
    """Xóa mọi công việc (và file kết quả) của một phiên; việc đang chạy sẽ do janitor dọn khi xong."""
    with JOBS_LOCK:
        mine = [j for j in JOBS.values() if j.owner == sid and j.status != "running"]
        for j in mine:
            JOBS.pop(j.id, None)
    for j in mine:
        shutil.rmtree(j.dir, ignore_errors=True)


# =============================================================================
# CÔNG VIỆC (JOB)
# =============================================================================
class Job:
    def __init__(self, tool_id, owner):
        self.id = secrets.token_urlsafe(12)
        self.tool = tool_id
        self.owner = owner               # id phiên đăng nhập sở hữu công việc
        self.dir = JOBS_DIR / self.id
        self.in_dir, self.out_dir = self.dir / "in", self.dir / "out"
        self.status = "running"          # running | done | error
        self.pct = None                  # None = chưa rõ tiến độ
        self.message = "Đang chuẩn bị..."
        self.logs, self.summary, self.error = [], "", ""
        self.files = []                  # [(tên, dung lượng)]
        self.zip_path = None
        self.created, self.finished = time.time(), None
        self.lock = threading.Lock()

    def log(self, msg):
        with self.lock:
            self.logs.extend(str(msg).splitlines() or [""])

    def progress(self, done, total, msg):
        with self.lock:
            self.pct = (done / total * 100.0) if total else None
            self.message = msg

    def snapshot(self, since=0):
        with self.lock:
            return {"id": self.id, "status": self.status, "pct": self.pct, "message": self.message,
                    "logs": self.logs[since:], "log_count": len(self.logs), "summary": self.summary,
                    "error": self.error,
                    "files": [{"name": n, "size": s} for n, s in self.files],
                    "zip": self.zip_path.name if self.zip_path else ""}


class Ctx:
    """Thứ mà hàm chạy của từng công cụ nhận được."""

    def __init__(self, job, paths, opts):
        self.job, self._paths, self._opts, self.out_dir = job, paths, opts, job.out_dir

    def path(self, key):
        return self._paths.get(key)

    def opt(self, key):
        return self._opts[key]

    def log(self, msg):
        self.job.log(msg)

    def progress(self, done, total, msg):
        self.job.progress(done, total, msg)


def run_job(job, ctx):
    try:
        job.log("Đang xử lý trên máy chủ...")
        summary = wt.RUNNERS[job.tool](ctx)
        files = sorted(p for p in job.out_dir.rglob("*") if p.is_file())
        if not files:
            raise ValueError("Không tạo được file kết quả nào.")
        zdir = job.dir / "zip"
        zdir.mkdir(exist_ok=True)
        zpath = zdir / f"Ket_qua_{job.tool}_{time.strftime('%d-%m-%Y_%H%M%S')}.zip"
        with zipfile.ZipFile(zpath, "w", zipfile.ZIP_DEFLATED) as z:
            for p in files:
                z.write(p, p.relative_to(job.out_dir).as_posix())
        with job.lock:
            job.files = [(p.relative_to(job.out_dir).as_posix(), p.stat().st_size) for p in files]
            job.zip_path = zpath
            job.summary = summary or f"Hoàn tất: {len(files)} file."
            job.status, job.pct, job.message = "done", 100.0, "Hoàn tất."
    except (ValueError, FileNotFoundError) as ex:
        _fail(job, str(ex))
    except PermissionError:
        _fail(job, "Không đọc/ghi được file. Hãy thử lại; nếu lỗi lặp lại, báo người quản trị.")
    except Exception as ex:                                   # noqa: BLE001
        job.log("CHI TIẾT LỖI (gửi cho người hỗ trợ):\n" + traceback.format_exc())
        _fail(job, f"{ex.__class__.__name__}: {ex}")
    finally:
        job.finished = time.time()
        shutil.rmtree(job.in_dir, ignore_errors=True)         # xóa ngay file khách hàng đã tải lên
        import gc
        gc.collect()


def _fail(job, msg):
    with job.lock:
        job.status, job.error, job.message = "error", msg, "Có lỗi xảy ra."
        job.logs.append("LỖI: " + msg)


def janitor():
    """Hết phiên -> xóa dữ liệu của phiên đó; ngoài ra xóa kết quả quá hạn để không giữ dữ liệu hóa đơn lâu."""
    while True:
        time.sleep(60)
        now = time.time()
        with SESS_LOCK:
            for sid in [k for k, s in SESSIONS.items() if now - s["last"] > SESSION_IDLE or now - s["created"] > SESSION_MAX]:
                SESSIONS.pop(sid, None)
            live = set(SESSIONS)
            if NO_LOGIN:
                live.add("auto-kpi")
        with JOBS_LOCK:
            old = [j for j in JOBS.values()
                   if j.status != "running" and (j.owner not in live or now - j.created > KEEP_SECONDS)]
            for j in old:
                JOBS.pop(j.id, None)
        for j in old:
            shutil.rmtree(j.dir, ignore_errors=True)


# =============================================================================
# ĐỌC YÊU CẦU TẢI LÊN
# =============================================================================
def parse_multipart(body, content_type):
    """Trả về (fields, files): fields = {tên: [giá trị,...]}, files = {tên: (tên_file, bytes)}."""
    m = re.search(r'boundary="?([^";]+)"?', content_type or "")
    if not m:
        raise ValueError("Yêu cầu phải gửi dạng multipart/form-data (tải file lên từ giao diện web).")
    delim = b"--" + m.group(1).encode()
    fields, files = {}, {}
    for chunk in body.split(delim)[1:]:
        if chunk.startswith(b"--"):
            break
        if chunk.startswith(b"\r\n"):
            chunk = chunk[2:]
        head, sep, data = chunk.partition(b"\r\n\r\n")
        if not sep:
            continue
        if data.endswith(b"\r\n"):
            data = data[:-2]
        hdr = head.decode("utf-8", "replace")
        nm = re.search(r'content-disposition:[^\r\n]*?[;\s]name="([^"]*)"', hdr, re.I)
        if not nm:
            continue
        fn = re.search(r'filename="([^"]*)"', hdr, re.I)
        if fn is not None:
            if fn.group(1):
                files[nm.group(1)] = (fn.group(1), data)
        else:
            fields.setdefault(nm.group(1), []).append(data.decode("utf-8", "replace"))
    return fields, files


def safe_name(name):
    name = Path(str(name).replace("\\", "/")).name
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name).strip(" .")
    return (name or "file")[:150]


def parse_options(spec, fields):
    """Đọc + kiểm tra các tùy chọn theo khai báo của công cụ."""
    opts = {}
    for o in spec.get("options", []):
        t, key = o["type"], o["key"]
        vals = fields.get(key)
        if t == "info":
            continue
        if t == "checkbox":
            opts[key] = (vals[-1].strip().lower() in ("1", "true", "on", "yes")) if vals else bool(o.get("default"))
        elif t == "checkgroup":
            allowed = {c[0] for c in o["choices"]}
            sel = [v for v in (vals or []) if v in allowed]
            opts[key] = [c[0] for c in o["choices"] if c[0] in sel]
        elif t in ("select", "radio"):
            v = vals[-1].strip() if vals else str(o.get("default", ""))
            if v not in {c[0] for c in o["choices"]}:
                raise ValueError(f"Giá trị không hợp lệ cho '{o['label']}': {v}")
            opts[key] = v
        elif t == "number":
            raw = vals[-1].strip() if vals else str(o.get("default", ""))
            try:
                n = int(raw)
            except ValueError:
                raise ValueError(f"'{o['label']}' phải là số nguyên.") from None
            if not (o.get("min", n) <= n <= o.get("max", n)):
                raise ValueError(f"'{o['label']}' phải nằm trong khoảng {o.get('min')} – {o.get('max')}.")
            opts[key] = n
        else:                                                   # text
            opts[key] = (vals[-1] if vals else str(o.get("default", ""))).strip()[:500]
    return opts


def start_job(tool_id, fields, files, owner):
    spec = wt.SPEC.get(tool_id)
    if not spec:
        raise LookupError("Công cụ không tồn tại.")
    opts = parse_options(spec, fields)
    job = Job(tool_id, owner)
    job.in_dir.mkdir(parents=True, exist_ok=True)
    job.out_dir.mkdir(parents=True, exist_ok=True)
    try:
        paths = {}
        for f in spec["fields"]:
            key, up = f["key"], files.get(f["key"])
            if up:
                fname, data = up
                ext = Path(fname).suffix.lower()
                allowed = {e.strip() for e in f["accept"].split(",")}
                if ext not in allowed:
                    raise ValueError(f"File '{fname}' ({f['label']}) phải có định dạng: {', '.join(sorted(allowed))}")
                if not data:
                    raise ValueError(f"File '{fname}' bị rỗng.")
                d = job.in_dir / key
                d.mkdir(exist_ok=True)
                p = d / safe_name(fname)
                p.write_bytes(data)
                paths[key] = p
            elif f["required"]:
                raise ValueError(f"Thiếu file: {f['label']}")
        if len({str(p.resolve()) for p in paths.values()}) < len(paths):
            raise ValueError("Các file đầu vào phải là những file khác nhau.")
    except Exception:
        shutil.rmtree(job.dir, ignore_errors=True)
        raise
    with JOBS_LOCK:
        JOBS[job.id] = job
    threading.Thread(target=run_job, args=(job, Ctx(job, paths, opts)), daemon=True).start()
    return job


# =============================================================================
# MÁY CHỦ HTTP
# =============================================================================
class Handler(BaseHTTPRequestHandler):
    server_version = f"HDDTWeb/{VERSION}"
    protocol_version = "HTTP/1.1"
    _sid = None
    _rec = None
    _user = None

    def log_message(self, fmt, *args):
        if os.environ.get("HDDT_VERBOSE"):
            sys.stderr.write("%s - %s\n" % (self.address_string(), fmt % args))

    # ---- tiện ích trả lời
    def _headers_common(self, cache=False):
        if not cache:
            self.send_header("Cache-Control", "no-store")
        for k, v in SEC_HEADERS.items():
            self.send_header(k, v)

    def _send(self, code, body=b"", ctype="application/json; charset=utf-8", extra=None, cache=False):
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self._headers_common(cache)
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        if self.command != "HEAD":
            self.wfile.write(body)

    def _json(self, obj, code=200, extra=None):
        self._send(code, json.dumps(obj, ensure_ascii=False).encode("utf-8"), extra=extra)

    def _err(self, code, msg):
        self._json({"error": msg}, code)

    def _redirect(self, where):
        self._send(302, b"", "text/plain", {"Location": where})

    def _file(self, path, name, ctype="application/octet-stream"):
        size = path.stat().st_size
        ascii_name = re.sub(r"[^A-Za-z0-9._-]", "_", name)
        self.send_response(200)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(size))
        self.send_header("Content-Disposition", f"attachment; filename=\"{ascii_name}\"; filename*=UTF-8''{quote(name)}")
        self._headers_common()
        self.end_headers()
        with open(path, "rb") as f:
            shutil.copyfileobj(f, self.wfile, 65536)

    # ---- đăng nhập / phiên
    def _client_ip(self):
        if TRUST_PROXY:
            xff = self.headers.get("X-Forwarded-For", "")
            if xff:
                return xff.split(",")[-1].strip()           # giá trị do Caddy/nginx thêm vào, không phải của khách
        return self.client_address[0]

    def _cookie_sid(self):
        for part in (self.headers.get("Cookie") or "").split(";"):
            k, _, v = part.strip().partition("=")
            if k == COOKIE:
                return v
        return None

    def _auth(self):
        """Nạp phiên hiện tại (nếu có). Trả về True nếu đã đăng nhập."""
        self._sid, self._rec, self._user = None, None, None
        sid = self._cookie_sid()
        s, rec = get_session(sid)
        if s:
            self._sid, self._rec, self._user = sid, rec, s["user"]
            return True
        if NO_LOGIN:
            self._sid = "auto-kpi"
            self._rec = {"role": "admin", "menus": []}
            self._user = "KPI DVKH"
            return True
        return False

    def _require_login(self, api):
        if self._auth():
            return True
        if api:
            self._err(401, "Phiên đăng nhập đã hết hạn. Vui lòng đăng nhập lại.")
        else:
            self._redirect("/login")
        return False

    def _set_cookie(self, sid, clear=False):
        samesite = "None" if SECURE_COOKIE else "Strict"
        c = f"{COOKIE}={'' if clear else sid}; Path=/; HttpOnly; SameSite={samesite}"
        if clear:
            c += "; Max-Age=0"
        if SECURE_COOKIE:
            c += "; Secure"
        return c

    def _same_origin(self):
        """Chặn yêu cầu POST từ trang web khác (CSRF)."""
        origin = self.headers.get("Origin")
        if not origin:
            return True
        host = self.headers.get("X-Forwarded-Host") if TRUST_PROXY else None
        host = host or self.headers.get("Host", "")
        return urlparse(origin).netloc.lower() == host.lower()

    def _can_use(self, tool_id):
        menus = allowed_menus(self._rec)
        return menus is None or tool_id in wt.menu_tools(menus)

    def _job(self, job_id):
        """Chỉ trả về công việc của CHÍNH phiên đang đăng nhập."""
        with JOBS_LOCK:
            j = JOBS.get(job_id)
        return j if j and j.owner == self._sid else None

    def _do_login(self):
        length = int(self.headers.get("Content-Length") or 0)
        if not 0 < length <= 4096:
            return self._err(400, "Yêu cầu không hợp lệ.")
        try:
            data = json.loads(self.rfile.read(length).decode("utf-8"))
            name, pw = str(data.get("username", "")).strip(), str(data.get("password", ""))
        except (ValueError, AttributeError):
            return self._err(400, "Yêu cầu không hợp lệ.")
        now, ip = time.time(), self._client_ip()
        keys = ("ip:" + ip, "user:" + name.lower())
        wait = THROTTLE.locked_for(*keys, now=now)
        if wait > 0:
            return self._err(429, f"Thử sai quá nhiều lần. Vui lòng thử lại sau {int(wait // 60) + 1} phút.")
        rec = USERS.verify(name, pw) if (name and len(pw) <= 200) else None
        if not rec:
            THROTTLE.fail(*keys, now=now)
            time.sleep(0.4)
            return self._err(401, "Sai tên đăng nhập hoặc mật khẩu.")
        THROTTLE.ok(*keys)
        old = get_session(self._cookie_sid())[0]
        if old:
            purge_jobs_of(self._cookie_sid())
            with SESS_LOCK:
                SESSIONS.pop(self._cookie_sid(), None)
        sid = new_session(name)
        self._json({"ok": True}, extra={"Set-Cookie": self._set_cookie(sid)})

    # ---- GET
    def do_HEAD(self):
        self.do_GET()

    def do_GET(self):
        url = urlparse(self.path)
        path = url.path
        try:
            if path == "/healthz":
                return self._send(200, b"ok", "text/plain")
            if path in PUBLIC:
                if path == "/login" and self._auth():
                    return self._redirect("/")
                name, ctype = PUBLIC[path]
                f = WEB_DIR / name
                if not f.is_file():
                    return self._err(404, "Không tìm thấy trang.")
                return self._send(200, f.read_bytes(), ctype)
            if path in PRIVATE:
                if not self._require_login(api=False):
                    return
                name, ctype = PRIVATE[path]
                f = WEB_DIR / name
                if not f.is_file():
                    return self._err(404, "Không tìm thấy trang.")
                return self._send(200, f.read_bytes(), ctype)
            if not self._require_login(api=path.startswith("/api/")):
                return
            if path == "/api/config":
                cfg = wt.config(allowed_menus(self._rec))
                cfg.update(version=VERSION, max_mb=MAX_BYTES // (1024 * 1024), keep_hours=KEEP_SECONDS / 3600,
                           session_minutes=int(SESSION_IDLE // 60),
                           user={"name": self._user, "role": self._rec["role"]})
                return self._json(cfg)
            m = re.fullmatch(r"/api/job/([\w-]+)", path)
            if m:
                job = self._job(m.group(1))
                if not job:
                    return self._err(404, "Phiên xử lý không còn tồn tại (đã hết hạn hoặc đã xóa).")
                since = int((parse_qs(url.query).get("since") or ["0"])[0] or 0)
                return self._json(job.snapshot(since))
            m = re.fullmatch(r"/api/job/([\w-]+)/download", path)
            if m:
                job = self._job(m.group(1))
                if not job or not job.zip_path or not job.zip_path.is_file():
                    return self._err(404, "Không có file để tải.")
                return self._file(job.zip_path, job.zip_path.name, "application/zip")
            m = re.fullmatch(r"/api/job/([\w-]+)/file/(\d+)", path)
            if m:
                job = self._job(m.group(1))
                idx = int(m.group(2))
                if not job or idx >= len(job.files):
                    return self._err(404, "Không có file để tải.")
                rel = job.files[idx][0]
                p = (job.out_dir / rel).resolve()
                if job.out_dir.resolve() not in p.parents or not p.is_file():
                    return self._err(404, "Không có file để tải.")
                return self._file(p, Path(rel).name,
                                  "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                                  if rel.lower().endswith(".xlsx") else "application/octet-stream")
            return self._err(404, "Không tìm thấy.")
        except (BrokenPipeError, ConnectionResetError):
            pass
        except Exception as ex:                                 # noqa: BLE001
            traceback.print_exc()
            self._err(500, f"Lỗi máy chủ: {ex}")

    # ---- POST
    def do_POST(self):
        path = urlparse(self.path).path
        if not self._same_origin():
            self.close_connection = True
            return self._err(403, "Yêu cầu bị từ chối.")
        try:
            if path == "/api/login":
                self._auth()
                return self._do_login()
            if not self._require_login(api=True):
                self.close_connection = True
                return
            if path == "/api/logout":
                purge_jobs_of(self._sid)
                with SESS_LOCK:
                    SESSIONS.pop(self._sid, None)
                return self._json({"ok": True}, extra={"Set-Cookie": self._set_cookie("", clear=True)})
            m = re.fullmatch(r"/api/run/(\w+)", path)
            if m:
                if m.group(1) in wt.SPEC and not self._can_use(m.group(1)):
                    self.close_connection = True
                    return self._err(403, "Tài khoản của bạn không có quyền dùng công cụ này.")
                length = int(self.headers.get("Content-Length") or 0)
                if length <= 0:
                    return self._err(411, "Thiếu dữ liệu tải lên.")
                if length > MAX_BYTES:
                    self.close_connection = True
                    return self._err(413, f"Dung lượng tải lên vượt giới hạn {MAX_BYTES // (1024 * 1024)} MB.")
                body = self.rfile.read(length)
                try:
                    fields, files = parse_multipart(body, self.headers.get("Content-Type"))
                    del body
                    job = start_job(m.group(1), fields, files, self._sid)
                except LookupError as ex:
                    return self._err(404, str(ex))
                except ValueError as ex:
                    return self._err(400, str(ex))
                return self._json({"job": job.id})
            m = re.fullmatch(r"/api/job/([\w-]+)/delete", path)
            if m:
                job = self._job(m.group(1))
                if job and job.status != "running":
                    with JOBS_LOCK:
                        JOBS.pop(job.id, None)
                    shutil.rmtree(job.dir, ignore_errors=True)
                return self._json({"ok": True})
            return self._err(404, "Không tìm thấy.")
        except (BrokenPipeError, ConnectionResetError):
            pass
        except Exception as ex:                                 # noqa: BLE001
            traceback.print_exc()
            self._err(500, f"Lỗi máy chủ: {ex}")


class Server(ThreadingHTTPServer):
    daemon_threads = True
    allow_reuse_address = True


def lan_ips():
    ips = set()
    try:
        for info in socket.getaddrinfo(socket.gethostname(), None, socket.AF_INET):
            ips.add(info[4][0])
    except OSError:
        pass
    return sorted(i for i in ips if not i.startswith("127."))


def main():
    ap = argparse.ArgumentParser(description="Bộ công cụ hóa đơn điện tử - bản web")
    ap.add_argument("--host", default="127.0.0.1", help="127.0.0.1 (chỉ máy này) hoặc 0.0.0.0 (cả mạng nội bộ)")
    ap.add_argument("--port", type=int, default=8765)
    ap.add_argument("--no-browser", action="store_true", help="không tự mở trình duyệt")
    args = ap.parse_args()

    JOBS_DIR.mkdir(parents=True, exist_ok=True)
    if not USERS.all():
        print("! CHƯA CÓ TÀI KHOẢN NÀO - không ai đăng nhập được. Chạy trước:  python manage_users.py init")
    for old in JOBS_DIR.iterdir():                                # dọn dữ liệu còn sót từ lần chạy trước
        shutil.rmtree(old, ignore_errors=True)

    httpd, port = None, args.port
    for p in range(args.port, args.port + 20):
        try:
            httpd, port = Server((args.host, p), Handler), p
            break
        except OSError:
            continue
    if httpd is None:
        sys.exit(f"Không mở được cổng {args.port}-{args.port + 19}. Hãy đóng chương trình đang dùng cổng này.")

    threading.Thread(target=janitor, daemon=True).start()
    local = f"http://127.0.0.1:{port}"
    print("=" * 66)
    print(f"  BỘ CÔNG CỤ HÓA ĐƠN ĐIỆN TỬ - bản web {VERSION}")
    print(f"  Mở trình duyệt tại:  {local}")
    if args.host in ("0.0.0.0", "::"):
        for ip in lan_ips():
            print(f"  Máy khác trong mạng: http://{ip}:{port}")
    print(f"  Hết phiên ({SESSION_IDLE / 60:g} phút không thao tác) hoặc đăng xuất -> xóa dữ liệu. Ctrl+C để dừng.")
    print("=" * 66)
    if not args.no_browser:
        threading.Timer(0.8, lambda: webbrowser.open(local)).start()
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\nĐã dừng.")
    finally:
        httpd.server_close()


if __name__ == "__main__":
    main()
