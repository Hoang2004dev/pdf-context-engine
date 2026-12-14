#!/usr/bin/env python3
"""Legacy PDF batch engine kept for reference."""

import argparse
import json
import re
import sys
from pathlib import Path

from scripts.pdf_engine import (
    EngineError, REGIONS, ROOT, ROUTES, atomic_json, atomic_write,
    canonical_path, doctor, inspect_pdf, manifest_for, render_pages, stage_pdf,
)
from archive.legacy_v32 import tsv_to_excel

HEADERS = (
    "STT", "Số, ký hiệu văn bản", "Ngày tháng văn bản",
    "Tên loại và trích yếu nội dung văn bản", "Tác giả văn bản",
    "Tờ số/ Trang số", "Ghi chú", "Mã kèm theo",
)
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
            result.update(tsv_to_excel.export_completed(target, refresh=refresh_excel, merge=not no_merge))
        except Exception as exc:
            result["excel_error"] = f"{type(exc).__name__}: {exc}"
    return result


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
            root = Path(a.root).resolve()
            if not root.is_dir():
                raise EngineError(f"Không tìm thấy thư mục: {root}")
            totals = tsv_to_excel.run(root)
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
