"""Executes one code snippet against a persisted namespace.

Invoked as: python -m core.sandbox_worker <state_pickle_path> <code_path>

Reads the namespace from state_pickle_path (dill), execs the code at
code_path against it with stdout/stderr captured, re-persists whatever of
the namespace can be pickled (best-effort, so partial progress survives an
exception), and prints exactly one JSON line to real stdout:
{"stdout": str, "stderr": str, "error": str | null}
"""
from __future__ import annotations

import contextlib
import io
import json
import sys
import traceback

import dill


def main(state_path: str, code_path: str) -> None:
    with open(state_path, "rb") as f:
        namespace = dill.load(f)

    with open(code_path, "r") as f:
        code = f.read()

    stdout_buf, stderr_buf = io.StringIO(), io.StringIO()
    error: str | None = None
    try:
        with contextlib.redirect_stdout(stdout_buf), contextlib.redirect_stderr(stderr_buf):
            exec(compile(code, "<agent>", "exec"), namespace)
    except Exception:
        error = traceback.format_exc()

    picklable_namespace = {}
    for key, value in namespace.items():
        try:
            dill.dumps(value)
        except Exception:
            continue
        picklable_namespace[key] = value

    with open(state_path, "wb") as f:
        dill.dump(picklable_namespace, f)

    print(json.dumps({"stdout": stdout_buf.getvalue(), "stderr": stderr_buf.getvalue(), "error": error}))


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
