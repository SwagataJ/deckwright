from __future__ import annotations

import ctypes.util
import os
from pathlib import Path

ICONS_DIR = Path(__file__).resolve().parent / "icons"
ICON_NAMES = sorted(p.stem for p in ICONS_DIR.glob("*.svg"))

_CAIRO_LIB_CANDIDATES = ["/opt/homebrew/lib", "/usr/local/lib", "/usr/lib", "/usr/lib/x86_64-linux-gnu"]


def _ensure_cairo_loadable() -> None:
    """cairosvg needs the native cairo lib; ctypes doesn't always search common
    Homebrew/Linux locations by default. Point DYLD/LD_LIBRARY_PATH at them if
    cairo isn't already discoverable. Runs lazily, in whichever process actually
    calls render_icon, so it works regardless of sandbox subprocess boundaries."""
    if ctypes.util.find_library("cairo"):
        return
    found = [p for p in _CAIRO_LIB_CANDIDATES if os.path.isdir(p)]
    if not found:
        return
    existing = os.environ.get("DYLD_LIBRARY_PATH", "")
    new_value = ":".join(found + ([existing] if existing else []))
    os.environ["DYLD_LIBRARY_PATH"] = new_value
    os.environ.setdefault("LD_LIBRARY_PATH", new_value)


def render_icon(name: str, color: str = "1E2761", size: int = 256) -> bytes:
    """Render a bundled line icon as PNG bytes, recolored to `color` (hex, no '#').

    Returns raw PNG bytes -- wrap in io.BytesIO() and pass to
    slide.shapes.add_picture(...) to embed it on a slide.
    """
    if name not in ICON_NAMES:
        raise ValueError(f"Unknown icon '{name}'. Available icons: {ICON_NAMES}")

    _ensure_cairo_loadable()
    import cairosvg  # lazy import: applies the lib-path fix above first

    svg_text = (ICONS_DIR / f"{name}.svg").read_text()
    svg_text = svg_text.replace("currentColor", f"#{color.lstrip('#')}")
    return cairosvg.svg2png(bytestring=svg_text.encode(), output_width=size, output_height=size)
