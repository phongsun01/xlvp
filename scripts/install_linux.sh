#!/usr/bin/env bash
# install_linux.sh — Cài đặt môi trường xlvp trên Linux (Debian/Ubuntu/Muse)
set -euo pipefail

echo "=== Cài đặt dependencies Python cho xlvp ==="
PIP_FLAGS=""
if python3 -m pip install --help 2>&1 | grep -q -- "--break-system-packages"; then
    PIP_FLAGS="--break-system-packages"
fi

python3 -m pip install $PIP_FLAGS \
    PyMuPDF \
    Pillow \
    python-docx \
    pypandoc-binary \
    openpyxl \
    python-pptx

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
echo "=== Cài đặt gói xlvp (editable + CLI xlvp) ==="
python3 -m pip install $PIP_FLAGS -e "$SCRIPT_DIR/.."

echo "=== Kiểm tra công cụ hệ thống (LibreOffice, Poppler, Node.js) ==="
for cmd in soffice pdftotext pdftoppm node npm; do
    if command -v "$cmd" >/dev/null 2>&1; then
        echo "  [OK] $cmd: $(command -v "$cmd")"
    else
        echo "  [WARN] Thiếu $cmd (cài bằng apt: libreoffice poppler-utils nodejs npm)"
    fi
done

echo "=== Kiểm tra boc-tach-pdf ==="
SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
python3 "$SCRIPT_DIR/../boc-tach-pdf/scripts/check_deps.py" || true

echo "=== Hoàn tất cài đặt xlvp cho Linux ==="
