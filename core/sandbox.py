from __future__ import annotations

import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

import dill
import pandas as pd
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Inches, Pt

from core.formatting import format_inr, to_lakh_cr_unit
from core.icons import ICON_NAMES, render_icon

PROJECT_ROOT = Path(__file__).resolve().parent.parent
MAX_OUTPUT_CHARS = 4000


class SandboxError(RuntimeError):
    pass


def _truncate(text: str) -> str:
    if len(text) <= MAX_OUTPUT_CHARS:
        return text
    return text[:MAX_OUTPUT_CHARS] + f"\n...[truncated, {len(text) - MAX_OUTPUT_CHARS} more chars]"


class Sandbox:
    def __init__(
        self,
        sheets: dict[str, pd.DataFrame],
        output_sheets: dict[str, pd.DataFrame] | None = None,
        workdir: str | None = None,
    ):
        self.workdir = Path(workdir) if workdir else Path(tempfile.mkdtemp(prefix="ppt_sandbox_"))
        self.workdir.mkdir(parents=True, exist_ok=True)
        self.state_path = self.workdir / "state.pkl"
        self.output_path = self.workdir / "output.pptx"

        if not self.state_path.exists():
            initial_namespace = {
                "sheets": sheets,
                "output_sheets": output_sheets or {},
                "OUTPUT_PATH": str(self.output_path),
                "pd": pd,
                "Presentation": Presentation,
                "Inches": Inches,
                "Pt": Pt,
                "Emu": Emu,
                "CategoryChartData": CategoryChartData,
                "XL_CHART_TYPE": XL_CHART_TYPE,
                "XL_LEGEND_POSITION": XL_LEGEND_POSITION,
                "MSO_SHAPE": MSO_SHAPE,
                "MSO_ANCHOR": MSO_ANCHOR,
                "PP_ALIGN": PP_ALIGN,
                "RGBColor": RGBColor,
                "render_icon": render_icon,
                "ICON_NAMES": ICON_NAMES,
                "format_inr": format_inr,
                "to_lakh_cr_unit": to_lakh_cr_unit,
            }
            with open(self.state_path, "wb") as f:
                dill.dump(initial_namespace, f)

    def run(self, code: str, timeout: float = 20.0) -> dict:
        code_path = self.workdir / "snippet.py"
        code_path.write_text(code)

        try:
            result = subprocess.run(
                [sys.executable, "-m", "core.sandbox_worker", str(self.state_path), str(code_path)],
                cwd=str(PROJECT_ROOT),
                capture_output=True,
                text=True,
                timeout=timeout,
            )
        except subprocess.TimeoutExpired:
            return {"stdout": "", "stderr": "", "error": f"Execution timed out after {timeout}s"}

        if result.returncode != 0:
            return {
                "stdout": _truncate(result.stdout),
                "stderr": _truncate(result.stderr),
                "error": f"Sandbox worker crashed (exit {result.returncode}).",
            }

        try:
            parsed = json.loads(result.stdout.strip().splitlines()[-1])
        except (IndexError, json.JSONDecodeError):
            return {
                "stdout": _truncate(result.stdout),
                "stderr": _truncate(result.stderr),
                "error": "Sandbox worker did not return valid JSON output.",
            }

        parsed["stdout"] = _truncate(parsed.get("stdout", ""))
        parsed["stderr"] = _truncate(parsed.get("stderr", ""))
        return parsed

    def read_output(self) -> bytes:
        if not self.output_path.exists():
            raise SandboxError(
                "No output.pptx was found -- the agent must call prs.save(OUTPUT_PATH) "
                "before calling finish()."
            )
        return self.output_path.read_bytes()

    def cleanup(self) -> None:
        shutil.rmtree(self.workdir, ignore_errors=True)
