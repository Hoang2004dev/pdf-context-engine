#!/usr/bin/env bash
set -euo pipefail

cd -- "$(dirname -- "${BASH_SOURCE[0]}")"

if (( $# > 1 )); then
    printf 'Dùng bash CAI_DAT_WIN.sh [--package].\n' >&2
    exit 2
fi

case "${1:-}" in
    -h|--help)
        printf '%s\n' 'Dùng bash CAI_DAT_WIN.sh [--package].' \
            'Git Bash trên Windows mở bộ cài. Linux hoặc --package tạo ZIP phát hành.'
        exit 0
        ;;
    '')
        case "$(uname -s)" in
            MINGW*|MSYS*|CYGWIN*)
                MSYS2_ARG_CONV_EXCL='*' exec cmd.exe /d /c START_CODEX.bat
                ;;
        esac
        ;;
    --package) ;;
    *)
        printf 'Dùng bash CAI_DAT_WIN.sh [--package].\n' >&2
        exit 2
        ;;
esac

release_python=()
python_check='import sys; sys.exit(sys.version_info < (3, 10))'
for candidate in python3 python; do
    if "$candidate" -c "$python_check" >/dev/null 2>&1; then
        release_python=("$candidate")
        break
    fi
done
if (( ${#release_python[@]} == 0 )) && py -3 -c "$python_check" >/dev/null 2>&1; then
    release_python=(py -3)
fi
if (( ${#release_python[@]} == 0 )); then
    printf 'Cần Python 3.10 trở lên để tạo bản phát hành.\n' >&2
    exit 1
fi

"${release_python[@]}" -X utf8 - <<'PY'
from hashlib import sha256
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo

name = 'Codex_PDF_Context_Engine_V3.3_Windows'
root = Path.cwd()
release = root / 'release'
files = (
    'AGENTS.md', 'README.md', 'RUN_RULES.md', 'requirements.txt', 'requirements-ocr.txt', 'config.example.json',
    'RUN_CLI.bat', 'START_CODEX.bat', 'CAI_DAT_WIN.sh', 'MAU.xlsx',
    'app.py', 'cli_engine.py', 'page_locked.py', 'excel_output.py',
    'prompts/tu_phap.txt', 'prompts/van_ban_di.txt',
    'scripts/antigravity.py', 'scripts/cpu_image.py', 'scripts/local_ocr.py', 'scripts/pdf_engine.py',
    'scripts/vision_regions.py',
    'tests/test_cpu_only.py', 'tests/test_excel_pipeline.py', 'tests/test_fast_image_pipeline.py',
    'tests/test_antigravity.py', 'tests/test_page_locked_v33.py',
)
for relative in files:
    source = root / relative
    if not source.is_file() or source.is_symlink() or not source.resolve().is_relative_to(root):
        raise SystemExit(f'Tệp phát hành bị thiếu hoặc không hợp lệ: {relative}')

release.mkdir(exist_ok=True)
destination = release / f'{name}.zip'
with TemporaryDirectory(prefix='.windows-', dir=release) as staging:
    pending = Path(staging) / destination.name
    with ZipFile(pending, 'w', compression=ZIP_DEFLATED, compresslevel=9) as archive:
        for folder in ('input', 'output', 'state'):
            directory = ZipInfo(f'{name}/{folder}/')
            directory.external_attr = 0x10
            archive.writestr(directory, b'')
        for relative in files:
            archive.write(root / relative, f'{name}/{relative}')
    with ZipFile(pending) as archive:
        if damaged := archive.testzip():
            raise SystemExit(f'ZIP lỗi tại tệp: {damaged}')
    pending.replace(destination)

print(f'Đã tạo {destination.relative_to(root)}')
print(f'SHA-256 {sha256(destination.read_bytes()).hexdigest()}')
PY
