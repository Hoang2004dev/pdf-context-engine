#!/usr/bin/env bash
set -u

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
cd "$SCRIPT_DIR" || exit 1

export PYTHONUTF8=1
export PYTHONIOENCODING=utf-8

VENV_PY=".venv/bin/python"
STAGE="Checking existing virtual environment"

check_python_version() {
    "$1" -c "import sys; sys.exit(0 if sys.version_info >= (3,10) else 1)" >/dev/null 2>&1
}

if [ ! -x "$VENV_PY" ] || ! check_python_version "$VENV_PY"; then
    if [ -e "$VENV_PY" ]; then
        echo "Existing virtual environment is not usable. Trying to repair it."
    fi
    STAGE="Finding Python 3.10+"
    SYS_PY=""
    for candidate in python3 python; do
        if command -v "$candidate" >/dev/null 2>&1 && check_python_version "$candidate"; then
            SYS_PY="$candidate"
            break
        fi
    done

    if [ -z "$SYS_PY" ]; then
        echo "No usable Python 3.10+ found on PATH."
        echo "Try: python3 --version"
        exit 1
    fi

    STAGE="Creating virtual environment with $SYS_PY"
    echo "Using $SYS_PY..."
    "$SYS_PY" -m venv .venv || { echo "Failed step: $STAGE"; exit 1; }
fi

STAGE="Checking Python environment"
"$VENV_PY" --version || { echo "Failed step: $STAGE"; exit 1; }

STAGE="Installing Python dependencies"
if ! "$VENV_PY" -c "import pymupdf, PIL, openpyxl" >/dev/null 2>&1; then
    "$VENV_PY" -m pip install -r requirements.txt || { echo "Failed step: $STAGE"; exit 1; }
fi

case "${1-}" in
    run|doctor|models|excel|login) ;;
    *) set -- run "$@" ;;
esac
"$VENV_PY" -X utf8 -u cli_engine.py "$@"
RC=$?

echo
echo "Exit code: $RC - see state/run_log.txt and state/errors.txt if present."
exit "$RC"
