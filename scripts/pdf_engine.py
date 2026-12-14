"""Prepare PDF pages and store Page Lock runtime files."""
from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import tempfile
from pathlib import Path

REGIONS = {
    "full": (0.0, 0.0, 1.0, 1.0),
    "header": (0.0, 0.0, 1.0, 0.52),
    "top-left": (0.0, 0.0, 0.52, 0.29),
    "top-right": (0.49, 0.0, 1.0, 0.29),
    "article1": (0.0, 0.25, 1.0, 0.80),
    "bottom": (0.0, 0.58, 1.0, 1.0),
}


class EngineError(Exception):
    pass


def module_pymupdf():
    try:
        import pymupdf
        return pymupdf
    except ImportError as exc:
        raise EngineError("Thiếu PyMuPDF. Cài: python -m pip install -r requirements.txt") from exc


def module_pillow():
    try:
        from PIL import Image
        return Image
    except ImportError as exc:
        raise EngineError("Thiếu Pillow. Cài: python -m pip install -r requirements.txt") from exc


def canonical_path(value: str | Path) -> Path:
    path = Path(value).expanduser().resolve()
    if not path.is_file():
        raise EngineError(f"Không tìm thấy file: {path}")
    if path.suffix.lower() != ".pdf":
        raise EngineError(f"Không phải PDF: {path}")
    return path


def atomic_write(path: Path, content: bytes, overwrite: bool = True) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    if path.exists() and not overwrite:
        raise EngineError(f"Đầu ra đã tồn tại, không ghi đè: {path}")
    fd, tmp = tempfile.mkstemp(prefix=".writing_", dir=path.parent)
    try:
        with os.fdopen(fd, "wb") as f:
            f.write(content)
            f.flush()
            os.fsync(f.fileno())
        if path.exists() and not overwrite:
            raise EngineError(f"Đầu ra đã tồn tại: {path}")
        os.replace(tmp, path)
    finally:
        if os.path.exists(tmp):
            os.unlink(tmp)


def atomic_json(path: Path, data: dict) -> None:
    atomic_write(path, (json.dumps(data, ensure_ascii=False, indent=2) + "\n").encode("utf-8"))


def inspect_pdf(pdf: Path) -> dict:
    pymupdf = module_pymupdf()
    try:
        with pymupdf.open(pdf) as doc:
            if doc.needs_pass:
                raise EngineError("PDF có mật khẩu; không thể đọc")
            count = len(doc)
            sample = sorted(set([0, count // 2, count - 1])) if count else []
            text_layer_samples = [bool(doc[i].get_text("text").strip()) for i in sample]
    except EngineError:
        raise
    except Exception as exc:
        raise EngineError(f"Không mở được PDF {pdf.name}: {exc}") from exc
    if not count:
        raise EngineError("PDF không có trang")
    return {"pdf": str(pdf), "pages": count, "text_layer_samples": text_layer_samples}


def parse_pages(spec: str | None, count: int) -> list[int]:
    if not spec or spec.strip().lower() == "all":
        return list(range(1, count + 1))
    pages = set()
    for part in spec.split(","):
        part = part.strip()
        match = re.fullmatch(r"(\d+)(?:-(\d+))?", part)
        if not match:
            raise EngineError(f"Danh sách trang không hợp lệ: {part!r}")
        a = int(match.group(1))
        b = int(match.group(2) or a)
        if a < 1 or b < a or b > count:
            raise EngineError(f"Khoảng trang vượt giới hạn 1–{count}: {part}")
        pages.update(range(a, b + 1))
    return sorted(pages)


def render_pages(pdf: Path, scratch: Path, spec: str | None, dpi: int,
                 region: str, quality: int, force: bool = False,
                 custom_box: tuple[float, float, float, float] | None = None) -> list[Path]:
    if not 80 <= dpi <= 400:
        raise EngineError("DPI cần trong khoảng 80–400")
    if not 65 <= quality <= 100:
        raise EngineError("JPEG quality cần trong khoảng 65–100")
    folder, meta = manifest_for(pdf, scratch)
    pages = parse_pages(spec, meta["pages"])
    pymupdf = module_pymupdf()
    Image = module_pillow()
    if custom_box is not None:
        if len(custom_box) != 4 or not all(0 <= v <= 1 for v in custom_box):
            raise EngineError("--box cần 4 tọa độ tương đối trong khoảng 0–1")
        x0, y0, x1, y1 = custom_box
        if x0 >= x1 or y0 >= y1 or (x1-x0)*(y1-y0) < 0.002:
            raise EngineError("--box không hợp lệ hoặc quá nhỏ")
        crop_id = hashlib.sha256(",".join(f"{v:.8f}" for v in custom_box).encode()).hexdigest()[:12]
        safe_label = re.sub(r"[^a-zA-Z0-9_-]+", "_", region)[:32].strip("_") or "custom"
        target = folder / "regions" / f"custom_{safe_label}_{crop_id}"
    else:
        target = folder / "pages" if region == "full" else folder / "regions" / region
    target.mkdir(parents=True, exist_ok=True)
    written = []
    with pymupdf.open(pdf) as doc:
        for page_number in pages:
            outfile = target / f"page_{page_number:04d}_{dpi}dpi_q{quality}.jpg"
            if outfile.is_file() and outfile.stat().st_size > 0 and not force:
                written.append(outfile)
                continue
            page = doc[page_number - 1]
            x0, y0, x1, y1 = custom_box if custom_box is not None else REGIONS[region]
            r = page.rect
            clip = pymupdf.Rect(
                r.x0 + r.width * x0, r.y0 + r.height * y0,
                r.x0 + r.width * x1, r.y0 + r.height * y1,
            )
            pix = page.get_pixmap(dpi=dpi, clip=clip, alpha=False, colorspace=pymupdf.csRGB)
            image = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
            from io import BytesIO
            output = BytesIO()
            image.save(output, format="JPEG", quality=quality,
                       subsampling=2 if region == "full" and custom_box is None else 0, optimize=False)
            atomic_write(outfile, output.getvalue())
            written.append(outfile)
    return written


ROOT = Path(__file__).resolve().parents[1]
ROUTES = {"van-ban-di": "van_ban_di.txt", "tu-phap": "tu_phap.txt"}


def stage_pdf(source, input_root="input", relative_dir=""):
    pdf = canonical_path(source)
    root = Path(input_root).resolve()
    if pdf.is_relative_to(root):
        return pdf, "already-in-input"
    dest = (root / relative_dir / pdf.name).resolve()
    if not dest.is_relative_to(root):
        raise EngineError("Đường dẫn stage phải nằm trong input")
    if dest.exists():
        raise EngineError(f"Đích đã tồn tại: {dest}; dùng đúng PDF trong input")
    dest.parent.mkdir(parents=True, exist_ok=True)
    # Copy to a temporary file, then publish without replacing an existing file.
    fd, tmp = tempfile.mkstemp(prefix=".stage_", dir=dest.parent)
    os.close(fd)
    try:
        shutil.copyfile(pdf, tmp)
        os.link(tmp, dest)
    finally:
        Path(tmp).unlink(missing_ok=True)
    return dest, "staged"


def manifest_for(pdf: Path, scratch: Path):
    pdf = pdf.resolve()
    st = pdf.stat()
    # Cheap source identity; no full PDF hash on every render/advance.
    key = hashlib.sha256(f"{pdf}|{st.st_size}|{st.st_mtime_ns}".encode()).hexdigest()[:20]
    name = re.sub(r"[^\w.-]+", "_", pdf.stem)[:48]
    folder = scratch.resolve() / f"v4_{name}_{key}"
    meta_path = folder / "manifest.json"
    if meta_path.is_file():
        return folder, json.loads(meta_path.read_text(encoding="utf-8"))
    with module_pymupdf().open(pdf) as doc:
        if doc.needs_pass or not len(doc):
            raise EngineError("PDF có mật khẩu hoặc không có trang")
        meta = {"pdf": str(pdf), "pages": len(doc), "schema": 4}
    atomic_json(meta_path, meta)
    return folder, meta


def output_folder(pdf: Path, input_root: Path, output_root: Path):
    try:
        relative = pdf.resolve().relative_to(input_root.resolve())
    except ValueError as exc:
        raise EngineError(f"Chỉ xử lý PDF trong input: {pdf}") from exc
    return output_root.resolve() / relative.parent


def doctor():
    module_pymupdf()
    module_pillow()
    try:
        import openpyxl
    except ImportError as exc:
        raise EngineError("Thiếu openpyxl. Cài: python -m pip install -r requirements.txt") from exc
    print("READY (CPU, PyMuPDF + Pillow + openpyxl)")
    return True
