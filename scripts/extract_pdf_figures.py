# -*- coding: utf-8 -*-
"""
Extract high-DPI page previews or cropped figures from a PDF paper.
Usage:
  python extract_pdf_figures.py paper.pdf out_dir/ --pages 2,3 --dpi 300
  python extract_pdf_figures.py paper.pdf out_dir/ --crop 3:0.08,0.12,0.92,0.55:fig_1e.png --dpi 300
"""

import argparse
from pathlib import Path
try:
    import pymupdf as fitz  # PyMuPDF
except ImportError:
    import fitz


def main():
    parser = argparse.ArgumentParser(description="Extract pages or cropped figure regions from a PDF.")
    parser.add_argument("pdf_path", help="Input PDF path")
    parser.add_argument("out_dir", help="Output directory")
    parser.add_argument("--pages", default="", help="Comma-separated 1-based page numbers to render")
    parser.add_argument("--crop", action="append", default=[], help="Crop spec: <page>:<x0>,<y0>,<x1>,<y1>:<filename>")
    parser.add_argument("--dpi", type=int, default=300, help="Render DPI (default: 300)")
    args = parser.parse_args()

    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    doc = fitz.open(args.pdf_path)
    zoom = args.dpi / 72.0
    mat = fitz.Matrix(zoom, zoom)

    if args.pages:
        for p_str in args.pages.split(","):
            p_num = int(p_str.strip())
            if p_num < 1 or p_num > len(doc):
                print(f"[WARN] Page {p_num} out of range (1..{len(doc)})")
                continue
            page = doc[p_num - 1]
            pix = page.get_pixmap(matrix=mat, alpha=False)
            dest = out_dir / f"page_{p_num:02d}.png"
            pix.save(str(dest))
            print(f"Saved page {p_num} -> {dest}")

    for crop_spec in args.crop:
        parts = crop_spec.split(":")
        if len(parts) != 3:
            raise ValueError(f"Invalid --crop spec '{crop_spec}', expected page:x0,y0,x1,y1:filename")
        p_num = int(parts[0])
        x0, y0, x1, y1 = [float(v) for v in parts[1].split(",")]
        fname = parts[2]
        page = doc[p_num - 1]
        rect = page.rect
        clip = fitz.Rect(
            rect.x0 + x0 * rect.width,
            rect.y0 + y0 * rect.height,
            rect.x0 + x1 * rect.width,
            rect.y0 + y1 * rect.height,
        )
        pix = page.get_pixmap(matrix=mat, clip=clip, alpha=False)
        dest = out_dir / fname
        pix.save(str(dest))
        print(f"Saved crop p{p_num} -> {dest}")


if __name__ == "__main__":
    main()
