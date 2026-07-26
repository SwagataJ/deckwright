#!/usr/bin/env python3
"""Dump all visible text from a .pptx, one block per slide, for content QA.

Usage: python dump_text.py deck.pptx
       python dump_text.py deck.pptx | grep -iE "lorem|todo|\\[insert"

Includes slide titles/body/table cells and speaker notes (marked separately)
so reviewers can catch missing content, typos, or leftover template text
without opening PowerPoint.
"""
from __future__ import annotations

import sys

from pptx import Presentation


def _iter_shape_text(shape):
    if shape.has_text_frame:
        text = shape.text_frame.text.strip()
        if text:
            yield text
    if shape.has_table:
        for row in shape.table.rows:
            cells = [cell.text.strip() for cell in row.cells]
            if any(cells):
                yield " | ".join(cells)
    if shape.shape_type == 6:  # GROUP
        for sub in shape.shapes:
            yield from _iter_shape_text(sub)


def main(path: str) -> None:
    prs = Presentation(path)
    for i, slide in enumerate(prs.slides):
        print(f"<!-- Slide {i} -->")
        for shape in slide.shapes:
            for line in _iter_shape_text(shape):
                print(line)
        if slide.has_notes_slide:
            notes = slide.notes_slide.notes_text_frame.text.strip()
            if notes:
                print(f"[notes] {notes}")
        print()


if __name__ == "__main__":
    if len(sys.argv) != 2:
        print(__doc__)
        sys.exit(1)
    main(sys.argv[1])
