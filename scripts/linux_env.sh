# Shared setup for the Linux entry points, from the project root.
export PYTHONUTF8=1 PYTHONIOENCODING=utf-8

pdf_context_venv=.venv-linux
pdf_context_python="$pdf_context_venv/bin/python"

prepare_linux_python() (
    # Serialize first-time installs without holding the lock while PDFs are processed.
    if command -v flock >/dev/null 2>&1; then
        flock -x 9
    fi

    local version_check='import sys; sys.exit(sys.version_info < (3, 10))'
    if ! "$pdf_context_python" -c "$version_check" >/dev/null 2>&1; then
        local interpreter base_python=''
        for interpreter in python3 python; do
            if "$interpreter" -c "$version_check" >/dev/null 2>&1; then
                base_python="$interpreter"
                break
            fi
        done
        if [[ -z "$base_python" ]]; then
            printf 'Cần Python 3.10 trở lên trong PATH.\n' >&2
            exit 1
        fi
        if ! "$base_python" -m venv "$pdf_context_venv"; then
            printf 'Không tạo được venv. Trên Ubuntu, Debian hoặc Mint với Python hệ thống, kiểm tra gói python3-venv.\n' >&2
            exit 1
        fi
    fi

    local stamp="$pdf_context_venv/requirements.installed.txt"
    if ! cmp -s requirements.txt "$stamp" || ! "$pdf_context_python" -c 'import pymupdf, PIL, openpyxl' >/dev/null 2>&1; then
        if ! "$pdf_context_python" -m pip --version >/dev/null 2>&1; then
            "$pdf_context_python" -m ensurepip --upgrade
        fi
        "$pdf_context_python" -m pip --disable-pip-version-check install -r requirements.txt
        "$pdf_context_python" -c 'import pymupdf, PIL, openpyxl'
        cp -- requirements.txt "$stamp"
    fi
) 9<requirements.txt
