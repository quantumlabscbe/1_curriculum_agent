"""
Curriculum Agent — engine.

Takes a course-spec file (txt/md/docx/pdf), generates a polished
instructional guide from it via Claude (using the fixed prompt template
below), and exports the guide as .docx and .pdf. Also supports an Offline
Mode that skips Claude entirely (deterministic heuristic fallback), so the
upload -> guide -> export pipeline can be exercised without an API key.

app.py is the Streamlit UI; it only imports from this module.
"""

import io
import os
import re
from typing import Any, List, Optional

try:
    import anthropic
    ANTHROPIC_SDK_AVAILABLE = True
except ImportError:
    ANTHROPIC_SDK_AVAILABLE = False

try:
    import docx as _docx
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False

try:
    import pypdf as _pypdf
    PDF_AVAILABLE = True
except ImportError:
    PDF_AVAILABLE = False

try:
    from reportlab.lib.pagesizes import LETTER as _REPORTLAB_LETTER
    from reportlab.lib.styles import getSampleStyleSheet as _reportlab_styles
    from reportlab.platypus import (
        ListFlowable as _RLListFlowable,
        ListItem as _RLListItem,
        Paragraph as _RLParagraph,
        SimpleDocTemplate as _RLSimpleDocTemplate,
        Spacer as _RLSpacer,
    )
    REPORTLAB_AVAILABLE = True
except ImportError:
    REPORTLAB_AVAILABLE = False


# ==========================================
# 1. FILE INGESTION (spec documents -> plain text)
# ==========================================

SUPPORTED_SPEC_EXTENSIONS = ("txt", "md", "docx", "pdf")


def extract_text_from_file(filename: str, file_bytes: bytes) -> str:
    """Extracts plain text from an uploaded course-spec file. Supports
    .txt, .md, .docx, .pdf."""
    suffix = filename.lower().rsplit(".", 1)[-1] if "." in filename else ""

    if suffix in ("txt", "md"):
        return file_bytes.decode("utf-8", errors="replace")

    if suffix == "docx":
        if not DOCX_AVAILABLE:
            raise ValueError("python-docx is not installed — cannot read .docx files.")
        doc = _docx.Document(io.BytesIO(file_bytes))
        return "\n".join(p.text for p in doc.paragraphs)

    if suffix == "pdf":
        if not PDF_AVAILABLE:
            raise ValueError("pypdf is not installed — cannot read .pdf files.")
        reader = _pypdf.PdfReader(io.BytesIO(file_bytes))
        return "\n".join((page.extract_text() or "") for page in reader.pages)

    raise ValueError(f"Unsupported file type '.{suffix}'. Supported: {SUPPORTED_SPEC_EXTENSIONS}")


# ==========================================
# 2. CLAUDE SERVICE
# ==========================================

class ClaudeService:
    def __init__(self, api_key: str = None, model_name: str = "claude-opus-5"):
        self.api_key = api_key or os.environ.get("ANTHROPIC_API_KEY")
        self.model_name = model_name
        self.client = None
        if ANTHROPIC_SDK_AVAILABLE and self.api_key:
            try:
                self.client = anthropic.Anthropic(api_key=self.api_key)
            except Exception:
                self.client = None

    def is_active(self) -> bool:
        return self.client is not None

    def stream_content(self, prompt: str, system_instruction: str = None):
        if not self.is_active():
            yield "⚠️ No live connection. Enter a valid Claude API key in the sidebar, or use Offline Mode."
            return
        try:
            with self.client.messages.stream(
                model=self.model_name,
                max_tokens=4096,
                system=system_instruction,
                messages=[{"role": "user", "content": prompt}],
            ) as stream:
                for text in stream.text_stream:
                    yield text
        except Exception as e:
            yield f"\n\n⚠️ **Claude API Error:** {str(e)}"


# ==========================================
# 3. CURRICULUM AGENT
# Master prompt, fixed. Only the "curriculum specification" swapped in at
# the end changes per run — everything else (role, structure, 4 sections,
# output format) is exactly the specification given for this agent.
# ==========================================

MASTER_PROMPT_TEMPLATE = """Act as an expert AI Curriculum Designer and Instructional Specialist. Your task is to design a concise, high-impact learning module based on the provided curriculum specification.

Follow these structural and pedagogical guidelines strictly:

### [1. Module Overview & Objectives]
- Module Title: <derive a concise title from the curriculum specification below>
- Purpose: <1-2 sentences on what the module achieves, derived from the specification>
- Target Audience: <derived from the specification, or a reasonable default if not stated>

### [2. Core Learning Outcomes]
Ensure the instruction and assessments evaluate 2-4 outcomes derived from the specification's objectives and requirements. Phrase each as "Verb Phrase: explanation" (e.g. "Identify & Categorize: differentiate X from Y based on Z").

### [3. Content Breakdown to Deliver]
Organize the delivery into three clear instructional sections:
- Section A, Section B, Section C — each derived from the specification's content areas, with a short description of what each section covers.

### [4. Practical Exercises & Deliverables]
Include three hands-on student activities derived from the specification's practical/application requirements.

### Output Format:
Provide a polished, clear, and scannable instructional guide ready for classroom or corporate training deployment.

--- CURRICULUM SPECIFICATION ---
{spec_text}
--- END CURRICULUM SPECIFICATION ---"""


class CurriculumAgent:
    system_prompt = "Act as an expert AI Curriculum Designer and Instructional Specialist."

    def build_prompt(self, spec_text: str) -> str:
        return MASTER_PROMPT_TEMPLATE.format(spec_text=spec_text)


def generate_offline_guide(spec_text: str) -> str:
    """Deterministic, non-LLM fallback matching the master prompt's section
    template, for testing/demoing the upload -> guide -> export pipeline
    without an API key. Heuristic only — not a substitute for real
    generation, and clearly labeled as such."""
    first_line = spec_text.strip().splitlines()[0][:80] if spec_text.strip() else "Untitled Module"
    return (
        "> ⚠️ OFFLINE MODE — this guide was assembled heuristically without calling Claude, "
        "for testing the export pipeline only. Turn off Offline Mode and add a live API key for "
        "real instructional design.\n\n"
        "### [1. Module Overview & Objectives]\n"
        f"- Module Title: {first_line}\n"
        "- Purpose: *(offline mode does not synthesize this — see the raw spec in Section A below)*\n"
        "- Target Audience: *(offline mode does not synthesize this — see the raw spec in Section A below)*\n\n"
        "### [2. Core Learning Outcomes]\n"
        "- *(offline mode placeholder — connect a live API key for real outcomes)*\n\n"
        "### [3. Content Breakdown to Deliver]\n"
        "**Section A**: Raw spec content, unprocessed since no LLM was called:\n\n"
        f"{spec_text.strip()}\n\n"
        "**Section B**: *(offline mode placeholder)*\n\n"
        "**Section C**: *(offline mode placeholder)*\n\n"
        "### [4. Practical Exercises & Deliverables]\n"
        "- *(offline mode placeholder — connect a live API key for real exercises)*\n"
    )


# ==========================================
# 4. GUIDE EXPORT (markdown -> .docx / .pdf)
# ==========================================

_BOLD_RE = re.compile(r"\*\*(.+?)\*\*")
_ITALIC_RE = re.compile(r"\*(.+?)\*")


def render_guide_to_docx(guide_markdown: str) -> bytes:
    """Renders a CurriculumAgent-style markdown guide (### headings,
    '- ' bullets, '**bold**', '> blockquote') into a .docx file."""
    if not DOCX_AVAILABLE:
        raise RuntimeError("python-docx is not installed — cannot generate a .docx file.")

    doc = _docx.Document()

    def add_markdown_paragraph(text: str, style: Optional[str] = None):
        p = doc.add_paragraph(style=style)
        pos = 0
        for m in _BOLD_RE.finditer(text):
            if m.start() > pos:
                p.add_run(text[pos:m.start()])
            p.add_run(m.group(1)).bold = True
            pos = m.end()
        if pos < len(text):
            p.add_run(text[pos:])
        return p

    for line in guide_markdown.splitlines():
        stripped = line.strip()
        if not stripped:
            continue
        if stripped.startswith("### "):
            doc.add_heading(stripped[4:].strip(" []"), level=2)
        elif stripped.startswith("> "):
            add_markdown_paragraph(stripped[2:]).italic = True
        elif stripped.startswith("- "):
            add_markdown_paragraph(stripped[2:], style="List Bullet")
        else:
            add_markdown_paragraph(stripped)

    buffer = io.BytesIO()
    doc.save(buffer)
    return buffer.getvalue()


def render_guide_to_pdf(guide_markdown: str) -> bytes:
    """Renders a CurriculumAgent-style markdown guide into a .pdf file."""
    if not REPORTLAB_AVAILABLE:
        raise RuntimeError("reportlab is not installed — cannot generate a .pdf file.")

    def to_markup(text: str) -> str:
        text = _BOLD_RE.sub(r"<b>\1</b>", text)
        return _ITALIC_RE.sub(r"<i>\1</i>", text)

    styles = _reportlab_styles()
    buffer = io.BytesIO()
    doc = _RLSimpleDocTemplate(buffer, pagesize=_REPORTLAB_LETTER)
    story: List[Any] = []
    bullets: List[str] = []

    def flush_bullets():
        if bullets:
            story.append(_RLListFlowable(
                [_RLListItem(_RLParagraph(to_markup(b), styles["Normal"])) for b in bullets],
                bulletType="bullet",
            ))
            bullets.clear()
        story.append(_RLSpacer(1, 6))

    for line in guide_markdown.splitlines():
        stripped = line.strip()
        if not stripped:
            continue
        if stripped.startswith("### "):
            flush_bullets()
            story.append(_RLParagraph(to_markup(stripped[4:].strip(" []")), styles["Heading2"]))
        elif stripped.startswith("> "):
            flush_bullets()
            story.append(_RLParagraph(to_markup(stripped[2:]), styles["Italic"]))
        elif stripped.startswith("- "):
            bullets.append(stripped[2:])
        else:
            flush_bullets()
            story.append(_RLParagraph(to_markup(stripped), styles["Normal"]))
    flush_bullets()

    doc.build(story)
    return buffer.getvalue()
