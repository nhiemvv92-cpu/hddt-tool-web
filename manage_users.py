#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Quản lý tài khoản của bản web.

  python manage_users.py init                      tạo admin + 5 tài khoản mẫu (mỗi tài khoản 1 nhóm công cụ),
                                                   mật khẩu ngẫu nhiên, IN RA MỘT LẦN DUY NHẤT
  python manage_users.py list                      xem danh sách tài khoản
  python manage_users.py add TEN --menus gtgt      thêm tài khoản chỉ dùng nhóm gtgt (hỏi mật khẩu)
  python manage_users.py add TEN --admin           thêm tài khoản admin
  python manage_users.py add TEN --menus tach --random     tự sinh mật khẩu ngẫu nhiên
  python manage_users.py passwd TEN [--random]     đổi mật khẩu
  python manage_users.py menus TEN gtgt,hdbh       đổi nhóm công cụ được dùng
  python manage_users.py delete TEN                xóa tài khoản

Nhóm công cụ (menus): truyen, nhap, tach, doichieu, gtgt, hdbh, ot, mav, mav
Trong Docker:  docker compose run --rm hddt python manage_users.py list
"""
import argparse
import getpass
import os
import secrets
import sys
from pathlib import Path

import auth

DATA_DIR = Path(os.environ.get("HDDT_DATA_DIR") or Path(__file__).resolve().parent / "data")
STORE = auth.UserStore(DATA_DIR / "users.json")

MENUS = {
    "truyen": "Truyền file (tải lên Gofile, lấy link)",
    "nhap": "Nhập tách file HDDT hỗ trợ import (HDBH, GTGT)",
    "tach": "Tách file",
    "doichieu": "Đối chiếu hóa đơn (KVS, KVE, Sổ)",
    "gtgt": "Thay thế hàng loạt HÓA ĐƠN GTGT (1 mức, nhiều mức, về =0)",
    "hdbh": "Thay thế hàng loạt HD HDBH (về =0, bổ sung/bỏ giảm thuế)",
    "ot": "Tool Điền OT (lịch trực CSV/XLSX -> file giờ OT)",
    "mav": "Lọc LSTN lấy nhanh mã V (bảng kê + LSTN)",
}


def rand_password():
    alphabet = "abcdefghijkmnpqrstuvwxyzABCDEFGHJKLMNPQRSTUVWXYZ23456789"      # bỏ ký tự dễ nhầm: l I 1 O 0 o
    return "".join(secrets.choice(alphabet) for _ in range(14))


def ask_password():
    while True:
        p1 = getpass.getpass("Mật khẩu mới: ")
        if len(p1) < auth.MIN_PASSWORD:
            print(f"Mật khẩu phải có ít nhất {auth.MIN_PASSWORD} ký tự.")
            continue
        if p1 != getpass.getpass("Nhập lại mật khẩu: "):
            print("Hai lần nhập không giống nhau.")
            continue
        return p1


def parse_menus(text):
    ms = [m.strip() for m in text.split(",") if m.strip()]
    bad = [m for m in ms if m not in MENUS]
    if bad or not ms:
        sys.exit("Nhóm công cụ không hợp lệ: " + (", ".join(bad) or "(trống)") + "\nChọn trong: " + ", ".join(MENUS))
    return ms


def check_name(name):
    if not auth.USER_RE.match(name):
        sys.exit("Tên đăng nhập chỉ gồm chữ không dấu, số, . _ - (3-32 ký tự).")


def put(users, name, password, role, menus):
    users[name] = dict(auth.hash_password(password), role=role, menus=menus)


def cmd_init(a):
    users = STORE.all()
    if users and not a.force:
        sys.exit("Đã có tài khoản. Dùng 'list' để xem, hoặc 'init --force' để tạo lại TOÀN BỘ.")
    users, out = {}, []
    plan = [("admin", "admin", [])] + [(f"user_{m}", "user", [m]) for m in MENUS]
    for name, role, menus in plan:
        pw = rand_password()
        put(users, name, pw, role, menus)
        out.append((name, pw, "TẤT CẢ công cụ" if role == "admin" else MENUS[menus[0]]))
    STORE.save(users)
    print("\nĐã tạo tài khoản. GHI LẠI NGAY mật khẩu bên dưới (sẽ không hiển thị lại):\n")
    print(f"{'Tên đăng nhập':<18}{'Mật khẩu':<18}Quyền")
    print("-" * 90)
    for n, p, d in out:
        print(f"{n:<18}{p:<18}{d}")
    print("\nĐổi mật khẩu:  python manage_users.py passwd TEN      Đổi tên: xóa (delete) rồi thêm (add).")


def cmd_list(a):
    users = STORE.all()
    if not users:
        print("Chưa có tài khoản. Chạy:  python manage_users.py init")
    for n, u in sorted(users.items()):
        print(f"{n:<20}{'ADMIN - tất cả công cụ' if u['role'] == 'admin' else 'Nhóm: ' + ', '.join(u['menus'])}")


def cmd_add(a):
    check_name(a.name)
    users = STORE.all()
    if a.name in users:
        sys.exit("Tài khoản đã tồn tại. Dùng 'passwd' hoặc 'menus' để sửa.")
    if a.admin == bool(a.menus):
        sys.exit("Chọn đúng một trong hai: --admin hoặc --menus nhom1,nhom2")
    pw = rand_password() if a.random else ask_password()
    put(users, a.name, pw, "admin" if a.admin else "user", [] if a.admin else parse_menus(a.menus))
    STORE.save(users)
    print(f"Đã tạo tài khoản {a.name}." + (f"  Mật khẩu: {pw}" if a.random else ""))


def cmd_passwd(a):
    users = STORE.all()
    if a.name not in users:
        sys.exit("Không có tài khoản này.")
    pw = rand_password() if a.random else ask_password()
    users[a.name].update(auth.hash_password(pw))
    STORE.save(users)
    print(f"Đã đổi mật khẩu {a.name}." + (f"  Mật khẩu mới: {pw}" if a.random else ""))


def cmd_menus(a):
    users = STORE.all()
    if a.name not in users or users[a.name]["role"] == "admin":
        sys.exit("Không có tài khoản này, hoặc là admin (admin luôn dùng được tất cả).")
    users[a.name]["menus"] = parse_menus(a.menus)
    STORE.save(users)
    print("Đã cập nhật.")


def cmd_delete(a):
    users = STORE.all()
    if users.pop(a.name, None) is None:
        sys.exit("Không có tài khoản này.")
    STORE.save(users)
    print(f"Đã xóa {a.name}. Phiên đang đăng nhập của tài khoản này sẽ bị ngắt ngay.")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sp = ap.add_subparsers(dest="cmd", required=True)
    p = sp.add_parser("init"); p.add_argument("--force", action="store_true"); p.set_defaults(f=cmd_init)
    p = sp.add_parser("list"); p.set_defaults(f=cmd_list)
    p = sp.add_parser("add"); p.add_argument("name"); p.add_argument("--admin", action="store_true")
    p.add_argument("--menus", default=""); p.add_argument("--random", action="store_true"); p.set_defaults(f=cmd_add)
    p = sp.add_parser("passwd"); p.add_argument("name"); p.add_argument("--random", action="store_true")
    p.set_defaults(f=cmd_passwd)
    p = sp.add_parser("menus"); p.add_argument("name"); p.add_argument("menus"); p.set_defaults(f=cmd_menus)
    p = sp.add_parser("delete"); p.add_argument("name"); p.set_defaults(f=cmd_delete)
    a = ap.parse_args()
    a.f(a)


if __name__ == "__main__":
    main()
