---
name: python-pptx
description: "Use this skill any time a .pptx file is being built or edited in this project with python-pptx (core/ppt_builder.py and anywhere else that generates slides). Trigger whenever the user mentions \"deck,\" \"slides,\" \"presentation,\" a .pptx filename, or when adding/editing slide types, charts, tables, or layouts in this codebase. If python-pptx is the tool touching a .pptx file, use this skill."
---

# Building and editing decks with python-pptx

A `.pptx` is a ZIP archive of XML. `python-pptx` gives you a Python object model over
that XML — good for build-from-data workflows like this project's (arbitrary Excel data
→ structured slide plan → deck), but it has real gaps versus PowerPoint itself. This
skill is the footgun list plus the design/QA bar to hold the output to.

| Task | Approach |
|---|---|
| **Create** a new deck from data | `python-pptx` directly — see gotchas below. This is what `core/ppt_builder.py` does. |
| **Edit** an existing deck (add a slide type, restyle a chart) | `python-pptx`, but know its limits (below) before reaching for raw XML |
| **Duplicate a slide / do something python-pptx flatly can't** | Unzip → deep-copy the slide XML + relationships by hand → rezip (see "Where python-pptx hits a wall") |
| **Read/QA content** | `python scripts/dump_text.py deck.pptx`, or iterate `slide.shapes` directly |

## Core python-pptx gotchas

- **Default canvas is 10×7.5in (4:3), not widescreen.** Set `prs.slide_width` / `prs.slide_height` to `Inches(13.33)` / `Inches(7.5)` right after `Presentation()`. Caveat: this resizes the *canvas*, not the layout placeholders inherited from the master/theme — if your template's title/body placeholders were positioned for a 10"-wide slide, they won't auto-reflow to fill the new 13.33" width. Either start from a widescreen template or reposition placeholders explicitly (as `core/ppt_builder.py` does — title-only layouts + manually-placed charts/tables/textboxes, not relying on stock placeholder geometry).
- **`text_frame.text = "..."` and `cell.text = "..."` both collapse the paragraph to one unstyled run.** Any existing bold/color/size on that run is lost. To preserve or set formatting, go one level deeper: `tf.paragraphs[0].runs[0].text = "..."`, or clear the frame and rebuild with `add_paragraph()` + explicit `run.font.bold/size/color`.
- **No `duplicate_slide()`.** The only creation path is `prs.slides.add_slide(layout)`. Design decks additively from layouts rather than planning around "copy this slide and tweak it" — if you truly need duplication, see "Where python-pptx hits a wall" below.
- **`add_picture()` cannot read SVG or EMF** — raises `UnidentifiedImageError`. Rasterize to PNG first (e.g. `cairosvg.svg2png` or Pillow) before embedding vector art or template icons.
- **Colors take hex without `#`**: `RGBColor.from_string("FF0000")` or `RGBColor(0xFF, 0x00, 0x00)` — passing `"#FF0000"` raises or silently misparses depending on the call site.
- **Length objects (`Inches`, `Pt`, `Emu`) are plain `int` subclasses.** `Inches(12) / 3` does float division in Python 3 and hands shapes a float where they expect an int-like EMU value — use `//` for integer arithmetic on positions/sizes, or wrap the result back in `Emu(int(...))`.
- **`slide.placeholders[idx]` only has the indices the layout defines.** A "Title Only" layout has no body placeholder at idx 1 — reaching for it raises `KeyError`. If you need text beyond the title, add a plain `add_textbox()` instead of assuming a placeholder exists.
- **No native text auto-shrink.** PowerPoint's "shrink text on overflow" isn't replicated — `text_frame.word_wrap = True` only wraps, it doesn't resize. Long text in a fixed box overflows silently with no exception. Size boxes generously for worst-case data (e.g. a long category name in a chart title) or truncate/measure text yourself before placing it.
- **Gradients are supported but easy to miss**: `shape.fill.gradient()` then set `gradient_stops[i].color` / `.position` and `gradient_angle` — don't assume solid-fill-only and drop to raw XML; check `dir(shape.fill)` for your installed version first, the API has changed across releases.
- **Charts render bare by default** — no title, no data labels, generic theme colors, and a legend even for a single series. Same problem as any low-level chart API: explicitly set `chart.has_title`/`chart.chart_title.text_frame.text`, `plot.has_data_labels = True` (+ `data_labels.number_format`), `chart.has_legend = False` for single-series charts, and `series.format.fill.fore_color.rgb` per series if you want on-brand colors instead of the default theme cycle.
- **`CategoryChartData` needs matching category/series lengths** — a series shorter than `categories` doesn't error cleanly, it can produce a corrupt or blank chart. Build categories and every series from the same aggregated index (this project's `core/ppt_builder.py._aggregate` does this via `groupby`/`pivot_table` so category and series data always line up).
- **Updating chart data later isn't "edit in place.**" A chart embeds a mini XLSX for its backing data; to change values after creation use `chart.replace_data(new_chart_data)`, not by mutating the object you originally passed in.
- **Speaker notes**: `slide.notes_slide.notes_text_frame.text = "..."` — `notes_slide` is created lazily on first access, there's no constructor argument for it.
- **Table styling is limited.** `table.first_row`, `table.horz_banding` toggle the built-in banding, but custom table styles (beyond what the theme ships) aren't exposed in the high-level API — if a specific look is required, expect to drop into the table's XML (`table._tbl`) for a `<a:tableStyleId>` override.

## Where python-pptx hits a wall

For anything above that's a hard blocker (true slide duplication, custom table styles, arbitrary OOXML tweaks), fall back to direct XML editing rather than fighting the object model:

```bash
python3 -c "import sys,zipfile; zipfile.ZipFile(sys.argv[1]).extractall('unpacked')" deck.pptx
# edit ppt/slides/slideN.xml, ppt/presentation.xml (<p:sldIdLst> for order), etc.
(cd unpacked && rm -f ../out.pptx && zip -Xr ../out.pptx .)   # zip from INSIDE the dir
```

If you script an XML transform, parse with `defusedxml.minidom`, not `xml.etree.ElementTree` — round-tripping OOXML through `ElementTree` rewrites namespace prefixes and can corrupt the deck. Never reorder the top-level children of `<p:presentation>`; some parts (e.g. `<p:notesMasterIdLst>`) are position-sensitive relative to `<p:sldIdLst>` and a reordered-but-schema-valid file can still fail to open in PowerPoint.

## Design bar for generated decks

Data-driven decks default to boring — a title and a bare chart on a white background. Don't settle for that:

- **Pick a bold, topic-informed palette; one color dominates (60-70%),** 1-2 supporting tones, one accent. Don't default to generic theme blue.
- **Dark/light contrast**: dark background for title + closing slide, light for content slides (or commit to dark throughout).
- **Every slide needs a visual anchor** — a chart, table, icon, or KPI callout, not bullets alone.
- **Titles 36-44pt bold, body 14-16pt, captions 10-12pt muted.** Left-align body text; center only titles.
- **0.5" minimum margins, 0.3-0.5" gaps between blocks**, applied consistently.
- **Never add a decorative accent stripe/bar under titles or down a card edge** — a strong tell for AI-generated slides. Use whitespace, a background tint, or a shadow instead.
- **Style every native chart explicitly** (title, data labels, series colors, legend on/off) — the python-pptx default is bare and dated, per the gotcha above.
- **Fonts**: for anything rendered through this project's data path (chart labels, table cells, generated titles), stick to widely-available fonts (Calibri, Arial, Cambria, Times New Roman) — you can't preview PowerPoint's font substitution here, so don't gamble fit on an exotic font.

## QA (do this before calling a deck done)

1. **Structure check** — `python scripts/inspect_deck.py deck.pptx`: lists every slide's shapes (chart type + series count, table dimensions, text), and flags empty titles, leftover placeholder text (`TODO`, `lorem ipsum`, `[insert...`), and long text boxes with `word_wrap` explicitly off.
2. **Content check** — `python scripts/dump_text.py deck.pptx | grep -iE "todo|lorem|\[insert"` — catches missing/placeholder content across titles, tables, and speaker notes.
3. **Visual check** — `python scripts/render_thumbnails.py deck.pptx [prefix]` renders every slide to a JPEG via LibreOffice + Poppler (requires `soffice` and `pdftoppm` on PATH; the script fails with a clear message if either is missing rather than partially succeeding). Look at every image fresh — after writing the generation code you tend to see what you expect, not what rendered. Check specifically for: text overflow/cut-off (most common and most visible defect), overlapping shapes, low-contrast text, and uneven margins.

Re-run whichever checks apply after a fix — don't assume one corrected slide means the rest are still fine.
