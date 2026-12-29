# -*- coding: utf-8 -*-
"""Tài khoản + mật khẩu cho bản web (chỉ dùng thư viện chuẩn).

Tài khoản lưu trong data/users.json, mật khẩu được băm PBKDF2-HMAC-SHA256 (không lưu mật khẩu gốc).
Quản lý tài khoản bằng  `python manage_users.py ...`  (xem README). File được đọc lại khi có thay đổi,
nên thêm/xóa/đổi mật khẩu không cần khởi động lại máy chủ.

Vai trò:
    admin  -> dùng được TẤT CẢ công cụ
    user   -> chỉ dùng các nhóm công cụ (menu) được gán, ví dụ ["gtgt"]
"""
import hashlib
import hmac
import json
import os
import re
import secrets
import threading
from pathlib import Path

ITERATIONS = 600_000
USER_RE = re.compile(r"^[A-Za-z0-9_.-]{3,32}$")
MIN_PASSWORD = 8


def hash_password(password, salt=None, iters=ITERATIONS):
    salt = salt or secrets.token_bytes(16)
    dk = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt, iters)
    return {"salt": salt.hex(), "hash": dk.hex(), "iters": iters}


def check_password(password, rec):
    dk = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), bytes.fromhex(rec["salt"]), int(rec["iters"]))
    return hmac.compare_digest(dk.hex(), rec["hash"])


_DUMMY = hash_password("dummy-password-for-timing", b"0" * 16)


class UserStore:
    """Đọc users.json, tự nạp lại khi file đổi."""

    def __init__(self, path):
        self.path = Path(path)
        self._lock = threading.Lock()
        self._mtime, self._users = None, {}

    def _load(self):
        try:
            m = self.path.stat().st_mtime_ns
        except OSError:
            self._mtime, self._users = None, {}
            return
        if m != self._mtime:
            try:
                data = json.loads(self.path.read_text(encoding="utf-8"))
                self._users = data.get("users", {})
                self._mtime = m
            except (OSError, ValueError):
                self._users = {}

    def get(self, name):
        with self._lock:
            self._load()
            return self._users.get(name)

    def all(self):
        with self._lock:
            self._load()
            return dict(self._users)

    def verify(self, name, password):
        """Trả về bản ghi người dùng nếu đúng, ngược lại None. Luôn tốn thời gian như nhau."""
        rec = self.get(name)
        ok = check_password(password, rec if rec else _DUMMY)
        return rec if (rec and ok) else None

    # ---- ghi (dùng cho manage_users.py)
    def save(self, users):
        self.path.parent.mkdir(parents=True, exist_ok=True)
        tmp = self.path.with_suffix(".tmp")
        tmp.write_text(json.dumps({"users": users}, ensure_ascii=False, indent=2), encoding="utf-8")
        try:
            os.chmod(tmp, 0o600)
        except OSError:
            pass
        os.replace(tmp, self.path)


class LoginThrottle:
    """Khóa tạm khi đăng nhập sai nhiều lần (theo địa chỉ IP và theo tên đăng nhập)."""

    def __init__(self, max_fail=5, window=900, lock=900):
        self.max_fail, self.window, self.lock = max_fail, window, lock
        self._d, self._lk = {}, threading.Lock()

    def locked_for(self, *keys, now):
        with self._lk:
            return max([self._d.get(k, (0, 0, 0))[2] - now for k in keys] + [0])

    def fail(self, *keys, now):
        with self._lk:
            for k in keys:
                n, first, until = self._d.get(k, (0, now, 0))
                if now - first > self.window:
                    n, first = 0, now
                n += 1
                if n >= self.max_fail:
                    until, n, first = now + self.lock, 0, now
                self._d[k] = (n, first, until)
            if len(self._d) > 5000:                                # tránh phình bộ nhớ
                self._d = {k: v for k, v in self._d.items() if v[2] > now or now - v[1] <= self.window}

    def ok(self, *keys):
        with self._lk:
            for k in keys:
                self._d.pop(k, None)
