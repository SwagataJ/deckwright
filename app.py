from __future__ import annotations

import streamlit as st

from core.code_reader import CodeReadError, read_code_context
from core.deck_agent import AgentError, run_deck_agent
from core.excel_profiler import read_workbook

st.set_page_config(page_title="Excel to PPT", layout="wide")
st.title("Excel → PowerPoint Generator")

for key, default in {
    "sheets": None,
    "output_sheets": None,
    "response_id": None,
    "workdir": None,
    "pptx_bytes": None,
    "transcript": [],
}.items():
    if key not in st.session_state:
        st.session_state[key] = default


def _reset_session():
    st.session_state.response_id = None
    st.session_state.workdir = None
    st.session_state.pptx_bytes = None
    st.session_state.transcript = []


uploaded = st.file_uploader("Upload raw data Excel workbook", type=["xlsx"])
if uploaded is not None:
    if st.session_state.sheets is None or st.session_state.get("_uploaded_name") != uploaded.name:
        st.session_state.sheets = read_workbook(uploaded)
        st.session_state._uploaded_name = uploaded.name
        _reset_session()

output_uploaded = st.file_uploader(
    "Upload output/results Excel workbook (optional -- results of your own analysis "
    "or optimization on the raw data)",
    type=["xlsx"],
)
if output_uploaded is not None:
    if (
        st.session_state.output_sheets is None
        or st.session_state.get("_output_uploaded_name") != output_uploaded.name
    ):
        st.session_state.output_sheets = read_workbook(output_uploaded)
        st.session_state._output_uploaded_name = output_uploaded.name
        _reset_session()
elif st.session_state.get("_output_uploaded_name") is not None:
    st.session_state.output_sheets = None
    st.session_state._output_uploaded_name = None
    _reset_session()

code_path = st.text_input(
    "Path to a code file or folder describing your analysis/optimization methodology (optional)",
    key="code_path",
    help="Read only, for context -- never executed. Used so slide narratives reflect what the "
    "analysis actually did.",
)
code_context = None
if code_path.strip():
    try:
        code_context = read_code_context(code_path.strip())
        st.caption(f"Loaded code context from {code_path.strip()} ({len(code_context)} chars).")
    except CodeReadError as e:
        st.warning(str(e))

if st.session_state.sheets:
    with st.expander("Preview raw data sheets", expanded=False):
        for name, df in st.session_state.sheets.items():
            st.subheader(name)
            st.dataframe(df.head())

    if st.session_state.output_sheets:
        with st.expander("Preview output/results sheets", expanded=False):
            for name, df in st.session_state.output_sheets.items():
                st.subheader(name)
                st.dataframe(df.head())

    context = st.text_area(
        "What should this presentation communicate? (audience, goal, key questions...)",
        key="context_text",
        height=120,
    )

    if st.button("Generate presentation", type="primary", disabled=not context.strip()):
        with st.spinner("Exploring the data and building the deck..."):
            try:
                pptx_bytes, transcript, response_id, workdir = run_deck_agent(
                    st.session_state.sheets,
                    context,
                    output_sheets=st.session_state.output_sheets,
                    code_context=code_context,
                )
                st.session_state.pptx_bytes = pptx_bytes
                st.session_state.transcript = transcript
                st.session_state.response_id = response_id
                st.session_state.workdir = workdir
            except AgentError as e:
                st.session_state.transcript = e.transcript
                st.error(str(e))

if st.session_state.transcript:
    with st.expander("What the assistant did", expanded=False):
        for entry in st.session_state.transcript:
            if entry["type"] == "run_python":
                st.code(entry["code"], language="python")
                result = entry["result"]
                if result.get("stdout"):
                    st.text(result["stdout"])
                if result.get("error"):
                    st.warning(result["error"])
            elif entry["type"] == "render_preview":
                if entry.get("error"):
                    st.warning(f"Visual QA render failed: {entry['error']}")
                else:
                    st.caption(f"Visual QA: rendered {entry['n_slides']} slide(s) for review")
                    cols = st.columns(min(entry["n_slides"], 4) or 1)
                    for i, img in enumerate(entry.get("images", [])):
                        cols[i % len(cols)].image(img, caption=f"Slide {i + 1}", use_container_width=True)
            elif entry["type"] == "finish":
                st.success(entry["summary"])

if st.session_state.pptx_bytes:
    st.download_button(
        "Download .pptx",
        data=st.session_state.pptx_bytes,
        file_name="presentation.pptx",
        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
    )

    st.subheader("Not quite right?")
    feedback = st.text_area("Describe what to change", key="feedback_text", height=80)
    if st.button("Regenerate with feedback", disabled=not feedback.strip()):
        with st.spinner("Applying your feedback..."):
            try:
                pptx_bytes, transcript, response_id, workdir = run_deck_agent(
                    st.session_state.sheets,
                    feedback,
                    output_sheets=st.session_state.output_sheets,
                    response_id=st.session_state.response_id,
                    workdir=st.session_state.workdir,
                )
                st.session_state.pptx_bytes = pptx_bytes
                st.session_state.transcript = transcript
                st.session_state.response_id = response_id
                st.session_state.workdir = workdir
                st.rerun()
            except AgentError as e:
                st.session_state.transcript = e.transcript
                st.error(str(e))
