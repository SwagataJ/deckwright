#!/usr/bin/env python3
"""Render every slide of a .pptx to a JPEG for visual QA.

Usage: python render_thumbnails.py deck.pptx [output_prefix]

Requires LibreOffice (`soffice`) and Poppler (`pdftoppm`) on PATH. Converts
deck.pptx -> deck.pdf -> {prefix}-N.jpg. Prints the absolute paths of the
images it creates so they can be passed straight to an image-viewing tool.
"""
from __future__ import annotations

import shutil
import subprocess
import sys
from pathlib import Path


def main(pptx_path: str, prefix: str = "thumbnails") -> None:
    src = Path(pptx_path).resolve()
    if not src.exists():
        print(f"error: {src} does not exist", file=sys.stderr)
        sys.exit(1)

    if shutil.which("soffice") is None:
        print(
            "error: `soffice` (LibreOffice) not found on PATH -- required to "
            "render slides for visual QA. Install LibreOffice or run this on "
            "a machine that has it.",
            file=sys.stderr,
        )
        sys.exit(1)
    if shutil.which("pdftoppm") is None:
        print(
            "error: `pdftoppm` (Poppler) not found on PATH -- required to "
            "rasterize the intermediate PDF.",
            file=sys.stderr,
        )
        sys.exit(1)

    workdir = src.parent
    subprocess.run(
        ["soffice", "--headless", "--convert-to", "pdf", "--outdir", str(workdir), str(src)],
        check=True,
    )
    pdf_path = workdir / (src.stem + ".pdf")

    # Clear stale images from a prior run of this prefix before regenerating.
    for stale in workdir.glob(f"{prefix}-*.jpg"):
        stale.unlink()

    subprocess.run(
        ["pdftoppm", "-jpeg", "-r", "150", str(pdf_path), str(workdir / prefix)],
        check=True,
    )

    images = sorted(workdir.glob(f"{prefix}-*.jpg"))
    if not images:
        print("error: no images were produced -- check soffice/pdftoppm output above", file=sys.stderr)
        sys.exit(1)
    for img in images:
        print(img.resolve())


if __name__ == "__main__":
    if len(sys.argv) not in (2, 3):
        print(__doc__)
        sys.exit(1)
    main(*sys.argv[1:])
