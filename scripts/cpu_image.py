#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Optional CPU-only image enhancement for AI review, using Pillow.

This is NOT OCR, does not change PDFs, and should only be used if the
original scan is hard to read. Source images remain untouched.
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path


def process(source: Path, destination: Path, contrast: float, sharpen: bool) -> Path:
    from PIL import Image, ImageEnhance, ImageFilter
    destination.parent.mkdir(parents=True, exist_ok=True)
    with Image.open(source) as raw:
        img = raw.convert("RGB")
        if contrast != 1.0:
            img = ImageEnhance.Contrast(img).enhance(contrast)
        if sharpen:
            img = img.filter(ImageFilter.UnsharpMask(radius=1.3, percent=110, threshold=3))
        img.save(destination, format="PNG", optimize=True)
    return destination


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="CPU-only: optional contrast and mild sharpening (Pillow)")
    parser.add_argument("--input", required=True, help="Single image jpg/png or a directory")
    parser.add_argument("--output", required=True, help="Output directory, distinct from the input")
    parser.add_argument("--contrast", type=float, default=1.08, help="Contrast factor 0.5..2.0; 1.0 = unchanged")
    parser.add_argument("--no-sharpen", action="store_true")
    args = parser.parse_args(argv)
    source, destination = Path(args.input).expanduser().resolve(), Path(args.output).expanduser().resolve()
    if not 0.5 <= args.contrast <= 2.0:
        parser.error("--contrast must be in 0.5..2.0")
    if not source.exists():
        parser.error(f"Input does not exist: {source}")
    if source.is_dir():
        if source == destination or source in destination.parents:
            parser.error("Output directory must not be inside input directory")
        files = [p for p in sorted(source.iterdir()) if p.is_file() and p.suffix.lower() in {".jpg", ".jpeg", ".png"}]
    elif source.is_file() and source.suffix.lower() in {".jpg", ".jpeg", ".png"}:
        files = [source]
    else:
        parser.error("Input must be a jpg/png file or folder")
    if not files:
        parser.error("No supported images found")
    destination.mkdir(parents=True, exist_ok=True)
    for f in files:
        target = destination / (f.name + ".png")
        if target.resolve() == f.resolve():
            parser.error("Cannot overwrite source image")
        result = process(f, target, args.contrast, not args.no_sharpen)
        print(result)
    print(f"OK: {len(files)} processed on CPU; original images unchanged")
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except (OSError, ImportError, ValueError) as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        sys.exit(2)
