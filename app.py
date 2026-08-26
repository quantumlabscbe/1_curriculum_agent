import os

import streamlit as st

from agent import (
    DOCX_AVAILABLE,
    REPORTLAB_AVAILABLE,
    SUPPORTED_SPEC_EXTENSIONS,
    ClaudeService,
    CurriculumAgent,
    extract_text_from_file,
    generate_offline_guide,
    render_guide_to_docx,
    render_guide_to_pdf,
)

# ==========================================
# CURRICULUM AGENT — standalone app
# Upload a course spec file -> generate a polished instructional guide via
# the master prompt in CurriculumAgent -> export as .docx / .pdf. Offline
# Mode skips Claude entirely (deterministic heuristic fallback), so the
# export pipeline works with no API key.
# ==========================================

st.set_page_config(page_title="Curriculum Agent", layout="wide", page_icon="🎓")

st.title("🎓 Curriculum Agent")
st.caption("Upload a course specification file to generate a polished instructional guide, exportable as DOCX and PDF.")
st.markdown("---")

with st.sidebar:
    st.header("🔌 Mode")
    offline_mode = st.toggle(
        "Offline Mode",
        value=True,
        help="Skip Claude entirely and assemble a heuristic sample guide from the uploaded file, "
             "so you can test the DOCX/PDF export pipeline without an API key.",
    )

    st.header("🔑 Claude Connection")
    user_api_key = st.text_input(
        "Claude API Key",
        type="password",
        value=os.environ.get("ANTHROPIC_API_KEY", ""),
        help="Get a key at platform.claude.com and paste it here. Never commit this value to source control.",
        disabled=offline_mode,
    )
    claude_svc = ClaudeService(api_key=user_api_key)
    if offline_mode:
        st.info("🔌 Offline Mode — no API calls will be made.")
    elif claude_svc.is_active():
        st.success("🟢 Connected to **Claude Opus 5 Live**")
    else:
        st.warning("🟡 Enter your Claude API key above to run live, or leave Offline Mode on.")

st.header("📄 Course Spec")
uploaded = st.file_uploader(
    "Upload a course specification file",
    type=list(SUPPORTED_SPEC_EXTENSIONS),
    help="Plain text or markdown works best. DOCX and PDF text is extracted automatically.",
)
generate = st.button("🚀 Generate Curriculum Guide", disabled=uploaded is None)

# Guide is cached in session_state — Streamlit reruns the whole script on
# every widget click, including a click on the download buttons below, so
# without this the result section would disappear the moment you tried to
# download it. Regenerate only on an explicit "Generate" click or a new
# upload; downloading just re-renders the cached guide.
if "guide_text" not in st.session_state:
    st.session_state.guide_text = None
    st.session_state.guide_source_id = None

current_source_id = getattr(uploaded, "file_id", uploaded.name) if uploaded is not None else None

if generate and uploaded is not None:
    try:
        spec_text = extract_text_from_file(uploaded.name, uploaded.getvalue())
    except ValueError as e:
        st.error(str(e))
        st.stop()

    if not spec_text.strip():
        st.error("No extractable text found in the uploaded file.")
        st.stop()

    with st.spinner("Generating instructional guide..."):
        if offline_mode:
            guide_text = generate_offline_guide(spec_text)
        else:
            agent = CurriculumAgent()
            prompt = agent.build_prompt(spec_text)
            guide_text = "".join(claude_svc.stream_content(prompt, agent.system_prompt))

    if not guide_text.strip():
        st.error("No content was generated.")
        st.stop()

    st.session_state.guide_text = guide_text
    st.session_state.guide_source_id = current_source_id

if st.session_state.guide_text and st.session_state.guide_source_id == current_source_id:
    guide_text = st.session_state.guide_text
    st.success("Guide generated.")
    col1, col2 = st.columns(2)
    with col1:
        if DOCX_AVAILABLE:
            st.download_button(
                label="⬇️ Word (.docx)",
                data=render_guide_to_docx(guide_text),
                file_name="curriculum_guide.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )
        else:
            st.caption("python-docx not installed — .docx export unavailable.")
    with col2:
        if REPORTLAB_AVAILABLE:
            st.download_button(
                label="⬇️ PDF (.pdf)",
                data=render_guide_to_pdf(guide_text),
                file_name="curriculum_guide.pdf",
                mime="application/pdf",
            )
        else:
            st.caption("reportlab not installed — .pdf export unavailable.")
