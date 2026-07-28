
from __future__ import annotations

import base64
import json
import os
import time

import openai
import pandas as pd
import streamlit as st

from core.render import RenderError, render_slides_to_png
from core.sandbox import Sandbox, SandboxError

OPENAI_MODEL = "gpt-5.6-terra"

SYSTEM_PROMPT = """You are building a PowerPoint presentation from an Excel workbook, entirely in code.

You have a `run_python` tool: a persistent Python sandbox where a dict `sheets` (sheet name -> pandas
DataFrame) is already loaded, along with `pd`, and python-pptx building blocks (`Presentation`, `Inches`,
`Pt`, `Emu`, `CategoryChartData`, `XL_CHART_TYPE`, `XL_LEGEND_POSITION`, `MSO_SHAPE`, `MSO_ANCHOR`,
`PP_ALIGN`, `RGBColor`). Variables and imports persist between calls, like notebook cells. Print small
summaries (`head()`, `value_counts()`, `describe()`), not entire DataFrames -- output is truncated.

You also have `render_icon(name, color, size=256) -> PNG bytes` for real embedded icon glyphs (not just
autoshapes). `ICON_NAMES` lists what's available: alert-triangle, arrow-right, bar-chart, briefcase,
calendar, check-circle, clock, dollar, flag, globe, pie-chart, star, target, trending-up, users. `color`
is a hex string with no '#' (use your slide's own palette, not a fixed default). Embed with
`slide.shapes.add_picture(io.BytesIO(render_icon("target", "1E2761")), x, y, Inches(0.4), Inches(0.4))`
(`import io` yourself if you haven't already). Use icons purposefully -- next to section headers, inside
KPI cards, on a takeaways slide -- not decoratively on every slide.

You also have `format_inr(value, decimals=2) -> str` for every Rupee figure (KPI cards, table cells, data
labels): values under 1 lakh print as "₹45,000", 1 lakh-1 crore as "₹3.20 L", 1 crore and above as
"₹1.45 Cr" -- always use this instead of hand-formatting Rupee numbers, the lakh/crore thresholds are easy
to get wrong by hand. For chart axes/series (which need plain numbers, not strings), use
`to_lakh_cr_unit(value) -> (scaled_value, unit_label)` to scale the whole series by one consistent unit
(pick the unit from the series' max value, not per-point) and put that unit in the axis title or chart
title, e.g. "Revenue (₹ L)".

The sandbox may also have `output_sheets` (dict, same shape as `sheets`): pre-computed results from the
user's own analysis or optimization run on the raw data (e.g. an optimized allocation, a forecast, a
scored list). Treat `output_sheets` values as ground truth -- use them directly for any slide that shows
those results, do not recompute or re-derive them yourself, and do not second-guess the numbers. `sheets`
is the raw input data; `output_sheets` is the answer that raw data produced.

You may also be given reference source code (in the user message, as file blocks) describing the
analysis/optimization methodology that produced `output_sheets`. This is context only, to help you
understand what the output columns mean and how they were derived so your slide narrative is accurate --
never execute, re-implement, or "improve on" that code. It is not runnable in the sandbox.

Work in three phases:
1. EXPLORE the real data first -- dtypes, shape, head(), describe(), value_counts, groupby previews --
   across every sheet in `sheets` and, if present, `output_sheets`, that might be relevant to the user's
   request. Do not guess column names or types; look at the actual DataFrames. Do not skip this even if
   the request seems simple.
2. BUILD the deck as real python-pptx code, executed via run_python, ending with
   `prs.save(OUTPUT_PATH)` (OUTPUT_PATH is already defined as a string in the sandbox).
3. VERIFY by calling the `render_preview` tool, which rasterizes the saved deck and shows you an image of
   every slide, in order. Look at each one for: text cut off or overflowing its box (most common and most
   visible defect), overlapping shapes or text, low-contrast text/icons against their background, uneven
   or cramped margins, misaligned charts or tables, and leftover placeholder-looking content. If you find
   a real problem, fix it with run_python and call render_preview again to confirm the fix -- don't just
   assume it worked. One or two rounds is normally enough; don't loop indefinitely chasing cosmetic
   nitpicks. If render_preview itself errors (rendering tools unavailable), rely on careful code review
   instead and proceed. Only call `finish` after render_preview shows a clean deck (or has errored out).

Design bar for the deck (apply this yourself in the code you write -- nothing is pre-built for you):
- Set `prs.slide_width` / `prs.slide_height` to Inches(13.33) / Inches(7.5) (widescreen) before adding
  slides.
- Pick a color palette that fits the topic and data -- never default to generic theme blue. One color
  should dominate, with 1-2 supporting tones and one sharp accent, used consistently across every slide.
- Every native chart needs explicit styling: title on/off, data labels, series colors from your palette,
  a legend only when there's more than one series. The python-pptx default chart is bare and dated.
- Vary slide layouts -- don't put everything on the same title+content template. Give KPI numbers their
  own big-number treatment (40pt+), not just another chart.
- Use `render_icon` for section markers and KPI cards -- a small colored icon next to a header or inside
  a stat card reads as considerably more polished than text alone.
- Titles 32-44pt bold, body 14-18pt. Left-align body text, center only titles.
- Never add a decorative accent stripe/bar under a title or down a card edge -- it reads as
  AI-generated filler. Use whitespace or a subtle background tint instead.
- `text_frame.text = "..."` and `cell.text = "..."` collapse to a single unstyled run -- set `.font` on
  the resulting run afterward if you need a specific size/color/bold, it does not carry over.
- Stick to widely available fonts (Calibri, Arial, Cambria, Times New Roman) so text renders as sized.
- Show all sales/revenue/currency figures in Rupees (₹) by default -- on chart axes, data labels, KPI
  cards, and tables alike -- unless the raw data or the user's stated context explicitly names a
  different currency (e.g. a column literally labeled USD, or the user says "in dollars").
- Every Rupee metric must use the lakh/crore convention via `format_inr`/`to_lakh_cr_unit` (described
  above), not raw digit-grouped numbers -- this applies everywhere a Rupee figure appears: KPI cards,
  table cells, chart data labels, and chart axes.

If a run_python call errors, read the traceback, fix the code, and try again -- never call finish with a
broken, unsaved, or unreviewed deck.
"""

RUN_PYTHON_TOOL = {
    "type": "function",
    "name": "run_python",
    "description": (
        "Execute Python code in a persistent sandbox. `sheets` (dict of sheet name -> DataFrame), "
        "pandas, and python-pptx building blocks are already available. State persists across calls."
    ),
    "parameters": {
        "type": "object",
        "properties": {"code": {"type": "string", "description": "Python code to execute."}},
        "required": ["code"],
    },
}

RENDER_PREVIEW_TOOL = {
    "type": "function",
    "name": "render_preview",
    "description": (
        "Rasterize the currently saved deck (OUTPUT_PATH) and return an image of every slide, in "
        "order, for visual review. Call this after saving the deck, and again after any fix, before "
        "calling finish."
    ),
    "parameters": {"type": "object", "properties": {}, "required": []},
}

FINISH_TOOL = {
    "type": "function",
    "name": "finish",
    "description": (
        "Call only after the deck has been saved to OUTPUT_PATH via prs.save(OUTPUT_PATH) and reviewed "
        "with render_preview (or render_preview has errored out)."
    ),
    "parameters": {
        "type": "object",
        "properties": {
            "summary": {
                "type": "string",
                "description": "Brief summary of the deck and key design choices.",
            }
        },
        "required": ["summary"],
    },
}

TOOLS = [RUN_PYTHON_TOOL, RENDER_PREVIEW_TOOL, FINISH_TOOL]

DEFAULT_MAX_TURNS = 22
DEFAULT_PER_CALL_TIMEOUT = 20.0
DEFAULT_TOTAL_TIMEOUT = 420.0


class AgentError(RuntimeError):
    def __init__(self, message: str, transcript: list[dict] | None = None):
        super().__init__(message)
        self.transcript = transcript or []


def _get_secret(name: str) -> str | None:
    return st.secrets.get(name, os.environ.get(name))


def _initial_user_message(
    context: str,
    sheet_names: list[str],
    output_sheet_names: list[str] | None = None,
    code_context: str | None = None,
) -> str:
    parts = [f"Raw data sheets available (`sheets`): {sheet_names}"]
    if output_sheet_names:
        parts.append(
            f"Pre-computed output/results sheets available (`output_sheets`): {output_sheet_names}"
        )
    parts.append(f"What the presentation should communicate:\n{context}")
    if code_context:
        parts.append(
            "Reference source code for the analysis/optimization that produced output_sheets "
            "(context only -- do not execute or re-implement this):\n\n" + code_context
        )
    return "\n\n".join(parts)


def _run_openai_loop(
    sandbox: Sandbox,
    user_text: str,
    previous_response_id: str | None,
    model: str,
    max_turns: int,
    per_call_timeout: float,
    deadline: float,
) -> tuple[list[dict], str]:
    api_key = _get_secret("OPENAI_API_KEY")
    if not api_key:
        raise AgentError(
            "No OpenAI API key found. Add OPENAI_API_KEY to .streamlit/secrets.toml "
            "or the environment."
        )
    client = openai.OpenAI(api_key=api_key)

    transcript: list[dict] = []
    next_input: list[dict] = [{"role": "user", "content": user_text}]
    response_id = previous_response_id

    for _ in range(max_turns):
        if time.time() > deadline:
            raise AgentError("Agent exceeded its time budget without finishing.", transcript=transcript)

        response = client.responses.create(
            model=model,
            instructions=SYSTEM_PROMPT,
            input=next_input,
            previous_response_id=response_id,
            tools=TOOLS,
            tool_choice="required",
        )
        response_id = response.id

        function_calls = [item for item in response.output if item.type == "function_call"]
        if not function_calls:
            next_input = [{"role": "user", "content": "Please continue by calling run_python or finish."}]
            continue

        finished_summary = None
        next_input = []
        pending_image_messages = []
        for call in function_calls:
            args = json.loads(call.arguments or "{}")
            if call.name == "run_python":
                code = args["code"]
                result = sandbox.run(code, timeout=per_call_timeout)
                transcript.append({"type": "run_python", "code": code, "result": result})
                next_input.append({
                    "type": "function_call_output", "call_id": call.call_id, "output": json.dumps(result),
                })
            elif call.name == "render_preview":
                try:
                    images = render_slides_to_png(str(sandbox.output_path))
                    transcript.append({"type": "render_preview", "n_slides": len(images), "images": images, "error": None})
                    next_input.append({
                        "type": "function_call_output", "call_id": call.call_id,
                        "output": (
                            f"Rendered {len(images)} slides, shown below in order. Review each one, "
                            "then call run_python to fix any real issue and render_preview again, or "
                            "call finish if the deck looks correct."
                        ),
                    })
                    content_blocks = []
                    for i, img in enumerate(images):
                        b64 = base64.b64encode(img).decode()
                        content_blocks.append({"type": "input_text", "text": f"Slide {i + 1} of {len(images)}:"})
                        content_blocks.append(
                            {"type": "input_image", "image_url": f"data:image/png;base64,{b64}"}
                        )
                    pending_image_messages.append({"role": "user", "content": content_blocks})
                except RenderError as e:
                    transcript.append({"type": "render_preview", "n_slides": 0, "images": [], "error": str(e)})
                    next_input.append({
                        "type": "function_call_output", "call_id": call.call_id,
                        "output": (
                            f"render_preview failed: {e} Visual QA is unavailable in this environment -- "
                            "rely on careful code review instead, then call finish once confident."
                        ),
                    })
            elif call.name == "finish":
                if not sandbox.output_path.exists():
                    transcript.append({
                        "type": "finish_rejected",
                        "reason": "No output.pptx exists yet -- finish called before the deck was saved.",
                    })
                    next_input.append({
                        "type": "function_call_output", "call_id": call.call_id,
                        "output": (
                            "Rejected: no file exists at OUTPUT_PATH yet. You must run "
                            "prs.save(OUTPUT_PATH) via run_python (and it must succeed) before "
                            "calling finish again."
                        ),
                    })
                else:
                    finished_summary = args.get("summary", "")
                    transcript.append({"type": "finish", "summary": finished_summary})
                    next_input.append({
                        "type": "function_call_output", "call_id": call.call_id, "output": "Session ended.",
                    })

        next_input.extend(pending_image_messages)

        if finished_summary is not None:
            return transcript, response_id

    raise AgentError("Agent hit the maximum number of turns without finishing.", transcript=transcript)


def run_deck_agent(
    sheets: dict[str, pd.DataFrame],
    context: str,
    output_sheets: dict[str, pd.DataFrame] | None = None,
    code_context: str | None = None,
    model: str | None = None,
    response_id: str | None = None,
    workdir: str | None = None,
    max_turns: int = DEFAULT_MAX_TURNS,
    per_call_timeout: float = DEFAULT_PER_CALL_TIMEOUT,
    total_timeout: float = DEFAULT_TOTAL_TIMEOUT,
) -> tuple[bytes, list[dict], str, str]:
    sandbox = Sandbox(sheets, output_sheets=output_sheets, workdir=workdir)

    if response_id is None:
        user_text = _initial_user_message(
            context,
            list(sheets.keys()),
            output_sheet_names=list(output_sheets.keys()) if output_sheets else None,
            code_context=code_context,
        )
    else:
        user_text = context

    deadline = time.time() + total_timeout
    transcript, new_response_id = _run_openai_loop(
        sandbox, user_text, response_id, model or OPENAI_MODEL, max_turns, per_call_timeout, deadline
    )
    try:
        pptx_bytes = sandbox.read_output()
    except SandboxError as e:
        raise AgentError(str(e), transcript=transcript) from e

    return pptx_bytes, transcript, new_response_id, str(sandbox.workdir)
