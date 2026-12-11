#!/usr/bin/env bash
set -euo pipefail

cd -- "$(dirname -- "${BASH_SOURCE[0]}")"
source scripts/linux_env.sh
prepare_linux_python

if ! "$pdf_context_python" -c 'import tkinter'; then
    printf 'Python của dự án cần Tkinter để mở giao diện. Trên Ubuntu, Debian hoặc Mint, cài python3-tk cho Python hệ thống.\n' >&2
    exit 1
fi
exec "$pdf_context_python" -X utf8 -u app.py
