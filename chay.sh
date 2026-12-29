#!/usr/bin/env bash
# Mở Bộ công cụ HDDT (bản web). Đóng cửa sổ terminal này (hoặc Ctrl+C) để tắt.
cd "$(dirname "$(readlink -f "$0")")" || exit 1
export HDDT_DATA_DIR="$PWD/data"
if ! command -v python3 >/dev/null 2>&1; then echo "[LỖI] Máy chưa có python3."; read -r -p "Nhấn Enter để đóng..."; exit 1; fi
python3 web_main.py --host 127.0.0.1
code=$?
if [ $code -ne 0 ]; then echo; echo "[LỖI] Chương trình dừng bất thường (mã $code). Chụp màn hình gửi người hỗ trợ."; read -r -p "Nhấn Enter để đóng..."; fi
