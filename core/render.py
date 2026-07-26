from __future__ import annotations

import shutil
import subprocess
import tempfile
from pathlib import Path

MAX_SLIDES_RENDERED = 30
CONVERT_TIMEOUT = 60.0
RASTERIZE_TIMEOUT = 60.0
DPI = 110


class RenderError(RuntimeError):
    pass


def _require_tool(name: str) -> None:
    if shutil.which(name) is None:
        raise RenderError(
            f"`{name}` is not available on PATH -- cannot render slides to images for visual QA."
        )


def render_slides_to_png(pptx_path: str) -> list[bytes]:
    """Rasterize every slide of a .pptx to PNG bytes, one entry per slide, in order."""
    _require_tool("soffice")
    _require_tool("pdftoppm")

    src = Path(pptx_path)
    if not src.exists():
        raise RenderError(f"No file found at {src}")

    with tempfile.TemporaryDirectory(prefix="ppt_render_") as tmp:
        tmp_dir = Path(tmp)
        try:
            subprocess.run(
                ["soffice", "--headless", "--convert-to", "pdf", "--outdir", str(tmp_dir), str(src)],
                capture_output=True, text=True, timeout=CONVERT_TIMEOUT, check=True,
            )
        except subprocess.TimeoutExpired as e:
            raise RenderError("Rendering timed out converting the deck to PDF.") from e
        except subprocess.CalledProcessError as e:
            raise RenderError(f"soffice failed to convert the deck to PDF: {e.stderr}") from e

        pdf_path = tmp_dir / (src.stem + ".pdf")
        if not pdf_path.exists():
            raise RenderError("soffice did not produce a PDF output.")

        prefix = tmp_dir / "slide"
        try:
            subprocess.run(
                ["pdftoppm", "-png", "-r", str(DPI), str(pdf_path), str(prefix)],
                capture_output=True, text=True, timeout=RASTERIZE_TIMEOUT, check=True,
            )
        except subprocess.TimeoutExpired as e:
            raise RenderError("Rendering timed out rasterizing the PDF to images.") from e
        except subprocess.CalledProcessError as e:
            raise RenderError(f"pdftoppm failed to rasterize the PDF: {e.stderr}") from e

        images = sorted(tmp_dir.glob("slide-*.png"))
        if not images:
            raise RenderError("No slide images were produced.")
        if len(images) > MAX_SLIDES_RENDERED:
            raise RenderError(
                f"Deck has {len(images)} slides, exceeding the {MAX_SLIDES_RENDERED}-slide "
                "render cap for visual QA."
            )

        return [img.read_bytes() for img in images]
