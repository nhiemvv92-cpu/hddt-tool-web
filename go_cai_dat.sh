#!/usr/bin/env bash
# Gỡ Bộ công cụ HDDT khỏi máy (xóa thư mục chương trình + lối tắt).
read -r -p "Gỡ cài đặt Bộ công cụ HDDT? (gõ y để đồng ý): " a
[ "$a" = "y" ] || { echo "Đã hủy."; exit 0; }
rm -f "$HOME/.local/share/applications/hddt-tool.desktop"
for d in "$HOME/Desktop" "$HOME/Màn hình nền" "$(xdg-user-dir DESKTOP 2>/dev/null)"; do rm -f "$d/Bo-cong-cu-HDDT.desktop" 2>/dev/null; done
cd "$HOME" && rm -rf "$HOME/HDDT_Tool"
echo "Đã gỡ xong."
