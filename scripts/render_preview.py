"""
Render every page of a PDF to PNG images using PyMuPDF (fitz) for visual QA.

Usage:
    python render_preview.py --pdf report.pdf --out-dir preview_pages --dpi 150
"""

from __future__ import annotations

import argparse
from pathlib import Path
import fitz  # PyMuPDF


def main() -> int:
    parser = argparse.ArgumentParser(description="Render PDF pages to PNG images.")
    parser.add_argument("--pdf", required=True, help="Path to PDF file.")
    parser.add_argument("--out-dir", required=True, help="Directory to save PNG pages.")
    parser.add_argument("--dpi", type=int, default=150, help="Render DPI (default: 150).")
    args = parser.parse_args()

    pdf_path = Path(args.pdf).resolve()
    out_dir = Path(args.out_dir).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)

    doc = fitz.open(str(pdf_path))
    try:
        zoom = args.dpi / 72.0
        mat = fitz.Matrix(zoom, zoom)
        for idx, page in enumerate(doc, start=1):
            pix = page.get_pixmap(matrix=mat, alpha=False)
            out_file = out_dir / f"page_{idx:02d}.png"
            pix.save(str(out_file))
            print(f"PAGE {idx}: {out_file}")
        print(f"TOTAL_PAGES: {len(doc)}")
    finally:
        doc.close()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
