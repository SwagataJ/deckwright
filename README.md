# Excel → PowerPoint Generator

A Streamlit app that turns raw Excel data into a PowerPoint deck. An LLM agent explores your
data in a sandboxed Python environment, builds charts/tables/slides with `python-pptx`, and
renders a visual QA preview before you download the final `.pptx`.

## Features

- Upload a raw data workbook, plus an optional output/results workbook (e.g. from your own
  analysis or optimization).
- Optionally point at a code file/folder describing your methodology — read-only context so
  slide narratives reflect what the analysis actually did.
- Describe the audience/goal in plain text; the agent explores the data, writes and runs Python
  in a sandbox, and assembles the deck.
- Preview rendered slide images before downloading, and iterate with follow-up feedback.

## Requirements

- Python 3.12+
- An OpenAI API key

## Setup

```bash
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

Provide your OpenAI API key via `.streamlit/secrets.toml`:

```bash
cp .streamlit/secrets.toml.example .streamlit/secrets.toml
# then edit .streamlit/secrets.toml and set OPENAI_API_KEY
```

(Alternatively, set the `OPENAI_API_KEY` environment variable.)

## Running

```bash
streamlit run app.py
```

## Project structure

- `app.py` — Streamlit UI/session flow.
- `core/excel_profiler.py` — reads and profiles uploaded workbooks.
- `core/code_reader.py` — reads optional methodology code as read-only context.
- `core/deck_agent.py` — drives the LLM agent loop (OpenAI) that explores data and builds slides.
- `core/sandbox.py` / `core/sandbox_worker.py` — sandboxed Python execution for the agent.
- `core/render.py` — renders slide previews for visual QA.
- `core/formatting.py`, `core/icons.py` — deck styling helpers.
