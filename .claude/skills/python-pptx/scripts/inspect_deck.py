#!/usr/bin/env python3
"""Structural QA for a .pptx built with python-pptx.

Usage: python inspect_deck.py deck.pptx

Prints, per slide: shape types, native chart types, table dimensions, and
flags common defects (empty titles, leftover placeholder/template text,
text frames without word_wrap that are likely to overflow).
"""
from __future__ import annotations

import sys

from pptx import Presentation
from pptx.util import Emu

PLACEHOLDER_MARKERS = (
    "click to edit",
    "lorem ipsum",
    "todo",
    "[insert",
    "your text here",
)


def _shape_summary(shape) -> str:
    if shape.has_chart:
        chart = shape.chart
        n_series = len(chart.plots[0].series) if chart.plots else 0
        return f"CHART type={chart.chart_type} series={n_series}"
    if shape.has_table:
        table = shape.table
        return f"TABLE {len(table.rows)}x{len(table.columns)}"
    if shape.has_text_frame and shape.text_frame.text.strip():
        text = shape.text_frame.text.strip().replace("\n", " / ")
        return f"TEXT '{text[:60]}'" + ("..." if len(text) > 60 else "")
    return str(shape.shape_type)


def _flag_issues(slide, idx: int) -> list[str]:
    issues = []
    title_shape = slide.shapes.title
    if title_shape is not None and not title_shape.text_frame.text.strip():
        issues.append(f"slide {idx}: empty title placeholder")

    for shape in slide.shapes:
        if not shape.has_text_frame:
            continue
        text = shape.text_frame.text
        lowered = text.lower()
        for marker in PLACEHOLDER_MARKERS:
            if marker in lowered:
                issues.append(f"slide {idx}: leftover placeholder text ({marker!r}) in {text[:40]!r}")

        # Rough overflow heuristic: longer paragraphs with word_wrap explicitly
        # disabled. Short titles/labels with word_wrap unset (None) are normal
        # and not flagged -- only an explicit False on real body text is a signal.
        if len(text) > 60 and shape.text_frame.word_wrap is False:
            issues.append(
                f"slide {idx}: text_frame.word_wrap=False on a long text box "
                f"({text[:30]!r}...) -- likely to overflow silently"
            )

        try:
            width_in = Emu(shape.width).inches
            height_in = Emu(shape.height).inches
        except (TypeError, AttributeError):
            continue
        # Very rough: >120 chars per inch of box area is a strong overflow signal.
        area = max(width_in * height_in, 0.01)
        if len(text) / area > 400:
            issues.append(
                f"slide {idx}: text density {len(text) / area:.0f} chars/in^2 in "
                f"{text[:30]!r}... -- check for overflow"
            )
    return issues


def main(path: str) -> None:
    prs = Presentation(path)
    print(f"{path}: {len(prs.slides)} slides, "
          f"{Emu(prs.slide_width).inches:.2f}x{Emu(prs.slide_height).inches:.2f}in")

    all_issues: list[str] = []
    for i, slide in enumerate(prs.slides):
        summaries = [_shape_summary(s) for s in slide.shapes]
        print(f"  [{i}] " + " | ".join(summaries))
        all_issues.extend(_flag_issues(slide, i))

    if all_issues:
        print("\nPotential issues:")
        for issue in all_issues:
            print(f"  - {issue}")
    else:
        print("\nNo obvious issues flagged (still do a visual pass).")


if __name__ == "__main__":
    if len(sys.argv) != 2:
        print(__doc__)
        sys.exit(1)
    main(sys.argv[1])
