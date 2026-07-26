from __future__ import annotations

from pathlib import Path

CODE_EXTENSIONS = {
    ".py", ".ipynb", ".r", ".rmd", ".sql", ".jl", ".m",
    ".js", ".ts", ".java", ".scala", ".go", ".cpp", ".c", ".h",
}
SKIP_DIRS = {".venv", "venv", ".git", "__pycache__", "node_modules", ".idea", ".mypy_cache"}
DEFAULT_MAX_CHARS = 20000


class CodeReadError(RuntimeError):
    pass


def _iter_code_files(root: Path):
    if root.is_file():
        yield root
        return
    for path in sorted(root.rglob("*")):
        if not path.is_file():
            continue
        if any(part in SKIP_DIRS for part in path.parts):
            continue
        if path.suffix.lower() in CODE_EXTENSIONS:
            yield path


def read_code_context(path: str, max_chars: int = DEFAULT_MAX_CHARS) -> str:
    root = Path(path).expanduser()
    if not root.exists():
        raise CodeReadError(f"Path does not exist: {root}")

    files = list(_iter_code_files(root))
    if not files:
        raise CodeReadError(f"No recognized code files found under: {root}")

    blocks: list[str] = []
    used = 0
    skipped: list[str] = []
    for file_path in files:
        try:
            text = file_path.read_text(errors="ignore")
        except OSError:
            continue
        label = str(file_path.relative_to(root)) if root.is_dir() else file_path.name
        block = f"### {label}\n```\n{text}\n```\n"
        if used + len(block) > max_chars:
            skipped.append(label)
            continue
        blocks.append(block)
        used += len(block)

    result = "\n".join(blocks)
    if skipped:
        result += f"\n\n[skipped {len(skipped)} file(s) to stay under the context size cap: {skipped}]"
    return result
