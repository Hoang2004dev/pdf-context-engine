#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Fixed PDF preparation + TSV batch engine. OCR/Vision itself is the agent's task.

Requires PyMuPDF and Pillow for fast JPEG rendering. Python >= 3.10.
Run: python scripts/pdf_engine.py --help
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import shutil
import sys
import tempfile
from pathlib import Path

HEADERS = (
    "STT", "Số, ký hiệu văn bản", "Ngày tháng văn bản",
    "Tên loại và trích yếu nội dung văn bản", "Tác giả văn bản",
    "Tờ số/ Trang số", "Ghi chú", "Mã kèm theo",
)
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


# V2 sessions are isolated from legacy seven-column checkpoints.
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


def output_path(pdf: Path, input_root: Path, output_root: Path):
    try:
        rel = pdf.resolve().relative_to(input_root.resolve())
    except ValueError as exc:
        raise EngineError("PDF phải nằm trong input; stage trước nếu ở ngoài") from exc
    return (output_root.resolve() / rel).with_suffix(".tsv")


def parse_tsv(path: Path, *, allow_empty=True, route=None):
    """Only machine-level schema checks. No content review or inferred warnings."""
    lines = path.read_text(encoding="utf-8-sig").splitlines()
    if not lines or tuple(lines[0].split("\t")) != HEADERS:
        raise EngineError("Sai header 8 cột")
    rows = []
    for i, line in enumerate(lines[1:], 2):
        if not line.strip():
            continue
        row = line.split("\t")
        if len(row) != len(HEADERS):
            raise EngineError(f"Dòng {i}: cần đúng 8 cột, kể cả TAB cuối")
        row[6] = ""  # G is always empty, even if a worker accidentally fills it.
        if route == "van-ban-di":
            row[7] = ""
        rows.append(row)
    if not rows and not allow_empty:
        raise EngineError("TSV rỗng")
    return rows


def rows_to_tsv_bytes(rows):
    return ("\t".join(HEADERS) + "\n" + "".join(
        "\t".join([str(i), *row[1:]]) + "\n" for i, row in enumerate(rows, 1)
    )).encode("utf-8")


def route_for(folder):
    p = folder / "route.json"
    return json.loads(p.read_text(encoding="utf-8"))["type"] if p.exists() else None


def start(pdf, scratch, input_root, output_root):
    target = output_path(pdf, input_root, output_root)
    folder, meta = manifest_for(pdf, scratch)
    route = route_for(folder)
    result = {"pdf": str(pdf), "pages": meta["pages"], "output": str(target)}
    if route:
        return {**result, "state": "ROUTED", "type": route}
    # First page is usually enough; extra samples are requested only if ambiguous.
    sample = render_pages(pdf, scratch, "1", 150, "full", 85)
    return {**result, "state": "CLASSIFY", "images": [str(p) for p in sample]}


def task_path(folder, start, end):
    return folder / "batches" / f"p{start:04d}-{end:04d}.tsv"


def make_tasks(folder, pages):
    # Deterministic 20-page intervals allow changing worker count on resume.
    tasks = []
    for a in range(1, pages + 1, 20):
        b = min(a + 19, pages)
        p = task_path(folder, a, b)
        tasks.append({"pages": f"{a}-{b}", "start": a, "end": b,
                      "before": a-1 if a > 1 else None,
                      "after": b+1 if b < pages else None,
                      "output_tsv": str(p)})
    return tasks


def advance(pdf, scratch, input_root, output_root, kind=None, workers=8, overwrite=False, *, no_excel=False, no_merge=False, refresh_excel=False):
    """Plan the next pending wave, or atomically assemble the finished TSV.

    Finished worker TSVs are checkpoints; no review, commit receipts or checksums.
    The IDE must wait for its worker calls before calling advance again.
    """
    if not 1 <= workers <= 8:
        raise EngineError("workers phải từ 1 đến 8")
    target = output_path(pdf, input_root, output_root)
    folder, meta = manifest_for(pdf, scratch)
    saved = route_for(folder)
    if kind is not None:
        if kind not in ROUTES:
            raise EngineError("Loại PDF không hợp lệ")
        if saved and kind != saved:
            raise EngineError("PDF đã phân loại khác; dùng scratch mới nếu muốn xử lý lại")
        if not saved:
            atomic_json(folder / "route.json", {"type": kind})
    route = saved or kind
    if not route:
        raise EngineError("Chạy start và phân loại PDF trước (--type)")
    if route not in ROUTES:
        raise EngineError("Route cache không hợp lệ")
    all_tasks = make_tasks(folder, meta["pages"])
    rows, pending = [], []
    completed_pages = 0
    for t in all_tasks:
        p = Path(t["output_tsv"])
        if not p.exists():
            pending.append(t)
            continue
        try:
            data = parse_tsv(p, route=route)
        except (EngineError, OSError, UnicodeError) as exc:
            pending.append({**t, "error": str(exc)})
            continue
        rows.extend(data)
        completed_pages += t["end"] - t["start"] + 1
    if pending:
        (folder / "batches").mkdir(parents=True, exist_ok=True)
        wave_path = folder / "wave.json"
        active = set(json.loads(wave_path.read_text(encoding="utf-8"))) if wave_path.exists() else set()
        wave = [t for t in pending if t["start"] in active]
        if not wave:
            wave = pending[:workers]
            atomic_json(wave_path, [t["start"] for t in wave])
        return {"state": "WORK", "pdf": str(pdf), "type": route,
                "prompt": str(ROOT / "prompts" / ROUTES[route]),
                "pages_total": meta["pages"], "pages_completed": completed_pages,
                "scratch": str(scratch.resolve()), "tasks": wave[:workers]}
    payload = rows_to_tsv_bytes(rows)
    if not target.exists() or overwrite:
        atomic_write(target, payload, overwrite=overwrite)
    elif target.read_bytes() != payload:
        raise EngineError(f"Output đã tồn tại: {target}; dùng --overwrite nếu muốn thay")
    result = {"state": "DONE", "output": str(target), "pages": meta["pages"], "rows": len(rows), "type": route}
    if not no_excel:
        # TSV is already safely committed. Excel failure must not rerun Vision.
        try:
            if str(ROOT) not in sys.path:
                sys.path.insert(0, str(ROOT))
            from tsv_to_excel import export_completed
            result.update(export_completed(target, refresh=refresh_excel, merge=not no_merge))
        except Exception as exc:
            result["excel_error"] = f"{type(exc).__name__}: {exc}"
    return result


def doctor():
    module_pymupdf()
    module_pillow()
    try:
        import openpyxl
    except ImportError as exc:
        raise EngineError("Thiếu openpyxl. Cài: python -m pip install -r requirements.txt") from exc
    print("READY (CPU, PyMuPDF + Pillow + openpyxl)")
    return True


def make_parser():
    p = argparse.ArgumentParser(description="PDF → Vision (IDE) → TSV 8 cột")
    sub = p.add_subparsers(dest="command", required=True)
    sub.add_parser("doctor")
    ex = sub.add_parser("excel", help="Chuyển TSV/CSV còn thiếu Excel, gộp Tong theo thư mục")
    ex.add_argument("--root", default=str(ROOT / "output"))
    st = sub.add_parser("stage")
    st.add_argument("source")
    st.add_argument("--input-root", default="input")
    st.add_argument("--relative-dir", default="")
    for name in ("start", "advance", "wave-plan", "status", "inspect", "prepare", "crop", "crop-box"):
        x = sub.add_parser(name)
        x.add_argument("pdf")
        if name == "inspect":
            continue
        x.add_argument("--scratch", default="scratch")
        if name in ("start", "advance", "wave-plan"):
            x.add_argument("--input-root", default="input")
            x.add_argument("--output-root", default="output")
        if name in ("advance", "wave-plan"):
            x.add_argument("--type", choices=list(ROUTES))
            x.add_argument("--workers", type=int, default=8)
            x.add_argument("--overwrite", action="store_true")
            x.add_argument("--no-excel", action="store_true")
            x.add_argument("--no-merge", action="store_true")
            x.add_argument("--refresh-excel", action="store_true")
        if name in ("prepare", "crop", "crop-box"):
            x.add_argument("--pages", required=True)
            x.add_argument("--dpi", type=int, default=150 if name == "prepare" else 280)
            x.add_argument("--quality", type=int, default=85 if name == "prepare" else 92)
            x.add_argument("--force", action="store_true")
            if name == "crop":
                x.add_argument("--region", choices=list(REGIONS), required=True)
            if name == "crop-box":
                x.add_argument("--box", required=True)
                x.add_argument("--label", default="detail")
    return p


def main(argv=None):
    a = make_parser().parse_args(argv)
    try:
        if a.command == "doctor":
            doctor(); return 0
        if a.command == "excel":
            if str(ROOT) not in sys.path:
                sys.path.insert(0, str(ROOT))
            from tsv_to_excel import run
            root = Path(a.root).resolve()
            if not root.is_dir():
                raise EngineError(f"Không tìm thấy thư mục: {root}")
            totals = run(root)
            print(json.dumps(totals, ensure_ascii=False))
            return 1 if totals["failed"] else 0
        if a.command == "stage":
            path, state = stage_pdf(a.source, a.input_root, a.relative_dir)
            result = {"state": state, "pdf": str(path)}
        else:
            pdf = canonical_path(a.pdf)
            if a.command == "inspect":
                result = inspect_pdf(pdf)
            else:
                scratch = Path(a.scratch)
                if a.command == "start":
                    result = start(pdf, scratch, Path(a.input_root), Path(a.output_root))
                elif a.command in ("advance", "wave-plan"):
                    result = advance(pdf, scratch, Path(a.input_root), Path(a.output_root), a.type, a.workers, a.overwrite, no_excel=a.no_excel, no_merge=a.no_merge, refresh_excel=a.refresh_excel)
                elif a.command == "status":
                    folder, meta = manifest_for(pdf, scratch)
                    route = route_for(folder)
                    count = 0
                    for t in make_tasks(folder, meta["pages"]):
                        try:
                            parse_tsv(Path(t["output_tsv"]), route=route)
                            count += t["end"]-t["start"]+1
                        except (EngineError, OSError, UnicodeError):
                            pass
                    result = {"type": route, "pages": meta["pages"], "pages_completed": count}
                else:
                    region = "full" if a.command == "prepare" else a.region if a.command == "crop" else a.label
                    box = tuple(float(v) for v in a.box.split(",")) if a.command == "crop-box" else None
                    paths = render_pages(pdf, scratch, a.pages, a.dpi, region, a.quality, a.force, box)
                    result = {"images": [str(p) for p in paths]}
        print(json.dumps(result, ensure_ascii=False, separators=(",", ":")))
        return 0
    except (EngineError, OSError, ValueError, RuntimeError) as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
