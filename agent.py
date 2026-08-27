"""
Curriculum Agent — engine.

Takes a course-spec file (txt/md/docx/pdf), generates a polished
instructional guide from it via Claude (using the fixed prompt template
below), and exports the guide as .docx and .pdf. Also supports an Offline
Mode that skips Claude entirely (deterministic heuristic fallback), so the
upload -> guide -> export pipeline can be exercised without an API key.

app.py is the Streamlit UI; it only imports from this module.
"""

import datetime
import io
import os
import re
from typing import Any, Dict, List, Optional
from xml.sax.saxutils import escape as _xml_escape

try:
    import anthropic
    ANTHROPIC_SDK_AVAILABLE = True
except ImportError:
    ANTHROPIC_SDK_AVAILABLE = False

try:
    import docx as _docx
    from docx.enum.text import WD_ALIGN_PARAGRAPH as _WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement as _OxmlElement
    from docx.oxml.ns import qn as _qn
    from docx.shared import Inches as _Inches, Pt as _Pt, RGBColor as _RGBColor
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False

try:
    import pypdf as _pypdf
    PDF_AVAILABLE = True
except ImportError:
    PDF_AVAILABLE = False

try:
    from reportlab.lib.colors import HexColor as _RLHexColor
    from reportlab.lib.enums import TA_CENTER as _RL_TA_CENTER
    from reportlab.lib.pagesizes import LETTER as _REPORTLAB_LETTER
    from reportlab.lib.styles import (
        ParagraphStyle as _RLParagraphStyle,
        getSampleStyleSheet as _reportlab_styles,
    )
    from reportlab.lib.units import inch as _RL_INCH
    from reportlab.lib.utils import ImageReader as _RLImageReader
    from reportlab.pdfbase import pdfmetrics as _RLPdfMetrics
    from reportlab.pdfbase.ttfonts import TTFont as _RLTTFont
    from reportlab.platypus import (
        HRFlowable as _RLHRFlowable,
        Image as _RLImage,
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
# the end changes per run — everything else (role, structure, required
# sections, output format) is exactly the specification given for this
# agent. Output must match the business-formal training-brief section set
# used by render_guide_to_docx: Learning Objectives, Topics Covered,
# Activities, Learning Outcomes (in that order, no other sections).
# ==========================================

REQUIRED_SECTIONS = ["Learning Objectives", "Topics Covered", "Activities", "Learning Outcomes"]

MASTER_PROMPT_TEMPLATE = """Act as an expert AI Curriculum Designer and Instructional Specialist. Your task is to design a concise, business-formal training session brief based on the provided curriculum specification.

Follow this exact output structure — do not add, remove, reorder, or rename sections, and do not add overview paragraphs, tables, or any commentary outside it:

TITLE: <a concise training session title derived from the specification>

### Learning Objectives
- <one bullet per objective, stating instructional intent — what the session aims to teach — 2 to 5 bullets>

### Topics Covered
- <one bullet per major topic, each a short descriptive clause, derived from the specification's content areas>

### Activities
- <one bullet per hands-on exercise, naming the activity and briefly describing it, derived from the specification's practical/application requirements>

### Learning Outcomes
- <one bullet per outcome, stating a measurable, participant-facing result — what learners will be able to do after the session — 2 to 5 bullets>

Rules:
- Output ONLY the TITLE line and the four sections above, in that exact order. Nothing else.
- Keep every bullet to one line, no sub-bullets, no bold/markdown emphasis inside bullets.
- Learning Objectives and Learning Outcomes must read as distinct: Objectives describe what the session teaches; Outcomes describe what participants can measurably do afterward. Do not restate the same sentence in both.
- Be concise — only include as many bullets as the specification actually supports. Do not pad.

--- CURRICULUM SPECIFICATION ---
{spec_text}
--- END CURRICULUM SPECIFICATION ---"""


class CurriculumAgent:
    system_prompt = "Act as an expert AI Curriculum Designer and Instructional Specialist."

    def build_prompt(self, spec_text: str) -> str:
        return MASTER_PROMPT_TEMPLATE.format(spec_text=spec_text)


_OFFLINE_KEYWORDS = {
    "Learning Objectives": ("audience", "goal", "objective", "aim", "purpose", "intend"),
    "Activities": ("lab", "exercise", "activity", "hands-on", "hands on", "workshop", "practice", "project"),
    "Learning Outcomes": ("outcome", "able to", "will be able", "demonstrate", "assessment", "evaluate"),
}
_OFFLINE_MAX_BULLETS = 6


def _bucket_offline_line(line: str) -> str:
    """Keyword heuristic bucketing a raw spec line into one of the four
    required sections — defaults to Topics Covered, since most spec lines
    describe content areas rather than intent/activities/outcomes."""
    lowered = line.lower()
    for section, keywords in _OFFLINE_KEYWORDS.items():
        if any(kw in lowered for kw in keywords):
            return section
    return "Topics Covered"


def generate_offline_guide(spec_text: str) -> str:
    """Deterministic, non-LLM fallback matching the master prompt's section
    template, for testing/demoing the upload -> guide -> export pipeline
    without an API key. Buckets the uploaded spec's own lines into the four
    required sections via simple keyword heuristics, so the exported guide
    reflects the actual uploaded content rather than static filler. Only
    falls back to a placeholder for a section with no matching lines.
    Heuristic only — not a substitute for real generation."""
    lines = [
        re.sub(r"^[-*•\d.\)\s]+", "", raw).strip()
        for raw in spec_text.strip().splitlines()
    ]
    lines = [line for line in lines if line]

    title = lines[0][:80] if lines else "Untitled Training Session"
    body_lines = lines[1:]

    sections: Dict[str, List[str]] = {name: [] for name in REQUIRED_SECTIONS}
    for line in body_lines:
        sections[_bucket_offline_line(line)].append(line[:200])

    parts = [f"TITLE: {title}\n"]
    for name in REQUIRED_SECTIONS:
        parts.append(f"### {name}")
        bullets = sections[name][:_OFFLINE_MAX_BULLETS]
        if not bullets:
            bullets = [f"(offline mode — no spec content matched '{name}'; connect a live API key for real content)"]
        parts.extend(f"- {b}" for b in bullets)
        parts.append("")
    return "\n".join(parts)


# ==========================================
# 4. GUIDE EXPORT (markdown -> .docx / .pdf)
# ==========================================

_BOLD_RE = re.compile(r"\*\*(.+?)\*\*")
_ITALIC_RE = re.compile(r"\*(.+?)\*")

# ---- Brand constants for the .docx / .pdf training-brief layout ----
_ASSETS_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets")
_LOGO_EXTENSIONS = ("png", "jpg", "jpeg")
_LOGO_WIDTH_IN = 1.8


def _resolve_logo_path() -> Optional[str]:
    """Finds the brand logo in assets/, whichever image format it was
    dropped in (png/jpg/jpeg), so swapping the file never needs a code
    change. Returns None if no logo file is present yet."""
    for ext in _LOGO_EXTENSIONS:
        candidate = os.path.join(_ASSETS_DIR, f"logo.{ext}")
        if os.path.isfile(candidate):
            return candidate
    return None
_DEFAULT_SUBTITLE = "Training Session Brief"

_NAVY_HEX = "1A3D6D"
_DARK_GRAY_HEX = "222222"
_GRAY_HEX = "6E6E6E"
_LIGHT_GRAY_HEX = "CCCCCC"


def _parse_training_brief_markdown(guide_markdown: str) -> Dict[str, Any]:
    """Parses the CurriculumAgent output format ('TITLE: ...' line plus
    '### <Section>' / '- bullet' blocks) into a title + ordered bullets per
    REQUIRED_SECTIONS. Unrecognized sections are dropped — the training
    brief format allows only the four required sections."""
    title = "Untitled Training Session"
    sections: Dict[str, List[str]] = {name: [] for name in REQUIRED_SECTIONS}
    current: Optional[str] = None

    for raw_line in guide_markdown.splitlines():
        line = raw_line.strip()
        if not line:
            continue
        if line.upper().startswith("TITLE:"):
            title = line.split(":", 1)[1].strip() or title
            current = None
            continue
        if line.startswith("#"):
            heading = line.lstrip("#").strip(" []")
            matched = next((s for s in REQUIRED_SECTIONS if s.lower() == heading.lower()), None)
            current = matched
            continue
        if line.startswith("- ") and current:
            bullet = _BOLD_RE.sub(r"\1", line[2:].strip())
            bullet = _ITALIC_RE.sub(r"\1", bullet)
            if bullet:
                sections[current].append(bullet)

    return {"title": title, "sections": sections}


def _set_paragraph_border(paragraph, **edges) -> None:
    """Adds thin borders to a paragraph via OXML (python-docx has no direct
    API for this). edges keys are 'top'/'bottom', values are
    {'color': hex, 'sz': eighths-of-a-point, 'space': pt}."""
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = pPr.find(_qn("w:pBdr"))
    if pBdr is None:
        pBdr = _OxmlElement("w:pBdr")
        pPr.append(pBdr)
    for edge, spec in edges.items():
        el = _OxmlElement(f"w:{edge}")
        el.set(_qn("w:val"), "single")
        el.set(_qn("w:sz"), str(spec.get("sz", 6)))
        el.set(_qn("w:space"), str(spec.get("space", 1)))
        el.set(_qn("w:color"), spec.get("color", "000000"))
        pBdr.append(el)


def render_guide_to_docx(
    guide_markdown: str,
    subtitle: str = _DEFAULT_SUBTITLE,
    duration: Optional[str] = None,
    audience: Optional[str] = None,
) -> bytes:
    """Renders a CurriculumAgent guide into the fixed business-formal
    training-brief .docx layout: centered logo masthead, navy title, Target
    Audience and Duration lines (populated from `audience`/`duration` when
    given, otherwise a hand-fillable blank), the four required sections
    (Learning Objectives / Topics Covered / Activities / Learning Outcomes)
    as hanging-indent bullets, and a running footer with copyright. US
    Letter, 0.75in margins throughout."""
    if not DOCX_AVAILABLE:
        raise RuntimeError("python-docx is not installed — cannot generate a .docx file.")

    parsed = _parse_training_brief_markdown(guide_markdown)
    navy = _RGBColor.from_string(_NAVY_HEX)
    dark_gray = _RGBColor.from_string(_DARK_GRAY_HEX)
    gray = _RGBColor.from_string(_GRAY_HEX)

    doc = _docx.Document()

    section = doc.sections[0]
    section.page_width = _Inches(8.5)
    section.page_height = _Inches(11)
    section.left_margin = section.right_margin = _Inches(0.75)
    section.top_margin = section.bottom_margin = _Inches(0.75)

    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = _Pt(10)

    # ---- Masthead: logo, title, subtitle, rule ----
    logo_path = _resolve_logo_path()
    if logo_path:
        logo_p = doc.add_paragraph()
        logo_p.alignment = _WD_ALIGN_PARAGRAPH.CENTER
        logo_p.paragraph_format.space_after = _Pt(8)
        logo_p.add_run().add_picture(logo_path, width=_Inches(_LOGO_WIDTH_IN))
    else:
        logo_p = doc.add_paragraph()
        logo_p.alignment = _WD_ALIGN_PARAGRAPH.CENTER
        logo_p.paragraph_format.space_after = _Pt(8)
        run = logo_p.add_run("[Company logo — place a logo.png/.jpg in assets/]")
        run.font.size = _Pt(9)
        run.font.color.rgb = gray
        run.italic = True

    title_p = doc.add_paragraph()
    title_p.paragraph_format.space_before = _Pt(0)
    title_p.paragraph_format.space_after = _Pt(2)
    title_run = title_p.add_run(parsed["title"].upper())
    title_run.bold = True
    title_run.font.size = _Pt(20)
    title_run.font.color.rgb = navy
    title_run.font.name = "Calibri"

    subtitle_p = doc.add_paragraph()
    subtitle_p.paragraph_format.space_before = _Pt(0)
    subtitle_p.paragraph_format.space_after = _Pt(6)
    subtitle_run = subtitle_p.add_run(subtitle)
    subtitle_run.italic = True
    subtitle_run.font.size = _Pt(11)
    subtitle_run.font.color.rgb = gray

    rule_p = doc.add_paragraph()
    rule_p.paragraph_format.space_before = _Pt(0)
    rule_p.paragraph_format.space_after = _Pt(12)
    rule_p.paragraph_format.line_spacing = _Pt(1)
    rule_run = rule_p.add_run("")
    rule_run.font.size = _Pt(1)
    _set_paragraph_border(rule_p, bottom={"color": _NAVY_HEX, "sz": 8, "space": 1})

    # ---- Target Audience + Duration fields: labeled lines, populated from
    # the caller when known, otherwise a hand-fillable blank ----
    def add_meta_line(label: str, value: Optional[str], space_after_pt: int) -> None:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = _Pt(0)
        p.paragraph_format.space_after = _Pt(space_after_pt)
        label_run = p.add_run(f"{label}: ")
        label_run.bold = True
        label_run.font.size = _Pt(11)
        label_run.font.color.rgb = navy
        value_run = p.add_run(value if value else "_" * 40)
        value_run.font.size = _Pt(11)
        value_run.font.color.rgb = dark_gray

    add_meta_line("Target Audience", audience, space_after_pt=6)
    add_meta_line("Duration", duration, space_after_pt=16)

    # ---- Sections ----
    def add_section_heading(text: str):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = _Pt(14)
        p.paragraph_format.space_after = _Pt(6)
        run = p.add_run(text)
        run.bold = True
        run.font.size = _Pt(12)
        run.font.color.rgb = navy
        run.font.name = "Calibri"
        _set_paragraph_border(p, bottom={"color": _NAVY_HEX, "sz": 6, "space": 3})

    def add_bullet(text: str):
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.left_indent = _Inches(0.25)
        pf.first_line_indent = _Inches(-0.25)
        pf.space_before = _Pt(0)
        pf.space_after = _Pt(6)
        pf.line_spacing = 1.15
        run = p.add_run("•  " + text)
        run.font.name = "Calibri"
        run.font.size = _Pt(10)
        run.font.color.rgb = dark_gray

    for name in REQUIRED_SECTIONS:
        add_section_heading(name)
        bullets = parsed["sections"].get(name) or []
        if not bullets:
            add_bullet("(none provided)")
        else:
            for bullet in bullets:
                add_bullet(bullet)

    # ---- Footer: top border, centered copyright ----
    footer = section.footer
    footer_p = footer.paragraphs[0]
    footer_p.alignment = _WD_ALIGN_PARAGRAPH.CENTER
    footer_p.paragraph_format.space_before = _Pt(4)
    _set_paragraph_border(footer_p, top={"color": _LIGHT_GRAY_HEX, "sz": 4, "space": 4})
    copyright_run = footer_p.add_run(f"© {datetime.date.today().year} Big B Labs. All rights reserved.")
    copyright_run.font.size = _Pt(8)
    copyright_run.font.color.rgb = gray

    buffer = io.BytesIO()
    doc.save(buffer)
    return buffer.getvalue()


# ReportLab only ships the 14 standard PDF fonts (no Calibri), so the PDF
# would otherwise fall back to Helvetica while the .docx uses Calibri —
# the two outputs would visibly differ. Register the real Calibri TTFs when
# present on the machine so both formats render with the same typeface;
# fall back to Helvetica silently if Calibri isn't installed (e.g. non-Windows).
_PDF_FONT_DIRS = [os.path.join(os.environ.get("WINDIR", "C:\\Windows"), "Fonts"), "/usr/share/fonts/truetype/msttcorefonts", "/Library/Fonts"]
_PDF_FONT_REGULAR = "Helvetica"
_PDF_FONT_BOLD = "Helvetica-Bold"
_PDF_FONT_ITALIC = "Helvetica-Oblique"
_pdf_fonts_registered = False


def _register_pdf_fonts() -> None:
    global _PDF_FONT_REGULAR, _PDF_FONT_BOLD, _PDF_FONT_ITALIC, _pdf_fonts_registered
    if _pdf_fonts_registered:
        return
    _pdf_fonts_registered = True
    for folder in _PDF_FONT_DIRS:
        regular, bold, italic = (os.path.join(folder, n) for n in ("calibri.ttf", "calibrib.ttf", "calibrii.ttf"))
        if os.path.isfile(regular) and os.path.isfile(bold) and os.path.isfile(italic):
            try:
                _RLPdfMetrics.registerFont(_RLTTFont("Calibri", regular))
                _RLPdfMetrics.registerFont(_RLTTFont("Calibri-Bold", bold))
                _RLPdfMetrics.registerFont(_RLTTFont("Calibri-Italic", italic))
                _RLPdfMetrics.registerFontFamily(
                    "Calibri", normal="Calibri", bold="Calibri-Bold",
                    italic="Calibri-Italic", boldItalic="Calibri-Bold",
                )
                _PDF_FONT_REGULAR, _PDF_FONT_BOLD, _PDF_FONT_ITALIC = "Calibri", "Calibri-Bold", "Calibri-Italic"
            except Exception:
                pass
            return


def render_guide_to_pdf(
    guide_markdown: str,
    subtitle: str = _DEFAULT_SUBTITLE,
    duration: Optional[str] = None,
    audience: Optional[str] = None,
) -> bytes:
    """Renders a CurriculumAgent guide into the same business-formal
    training-brief layout as render_guide_to_docx: centered logo masthead,
    navy title, Target Audience and Duration lines (populated from
    `audience`/`duration` when given, otherwise a hand-fillable blank), the
    four required sections as bullets, and a running footer with copyright
    on every page. US Letter, 0.75in margins throughout."""
    if not REPORTLAB_AVAILABLE:
        raise RuntimeError("reportlab is not installed — cannot generate a .pdf file.")

    _register_pdf_fonts()
    parsed = _parse_training_brief_markdown(guide_markdown)
    navy = _RLHexColor(f"#{_NAVY_HEX}")
    dark_gray = _RLHexColor(f"#{_DARK_GRAY_HEX}")
    gray = _RLHexColor(f"#{_GRAY_HEX}")
    light_gray = _RLHexColor(f"#{_LIGHT_GRAY_HEX}")

    base = _reportlab_styles()["Normal"]
    placeholder_style = _RLParagraphStyle("BriefLogoPlaceholder", parent=base, fontName=_PDF_FONT_ITALIC, fontSize=8.5, textColor=gray, spaceAfter=8, leading=11, alignment=_RL_TA_CENTER)
    title_style = _RLParagraphStyle("BriefTitle", parent=base, fontName=_PDF_FONT_BOLD, fontSize=20, textColor=navy, spaceAfter=2, leading=24)
    subtitle_style = _RLParagraphStyle("BriefSubtitle", parent=base, fontName=_PDF_FONT_ITALIC, fontSize=11, textColor=gray, spaceAfter=6, leading=14)
    meta_style = _RLParagraphStyle("BriefMeta", parent=base, fontName=_PDF_FONT_REGULAR, fontSize=11, textColor=dark_gray, spaceAfter=6, leading=14)
    duration_style = _RLParagraphStyle("BriefDuration", parent=meta_style, spaceAfter=16)
    heading_style = _RLParagraphStyle("BriefHeading", parent=base, fontName=_PDF_FONT_BOLD, fontSize=12, textColor=navy, spaceBefore=14, spaceAfter=4, leading=15)
    bullet_style = _RLParagraphStyle("BriefBullet", parent=base, fontName=_PDF_FONT_REGULAR, fontSize=10, textColor=dark_gray, spaceAfter=6, leading=13, leftIndent=18, firstLineIndent=-18)

    def meta_line(label: str, value: Optional[str], style) -> Any:
        text = _xml_escape(value) if value else "_" * 40
        return _RLParagraph(f'<font color="#{_NAVY_HEX}"><b>{label}: </b></font>' + text, style)

    margin = 0.75 * _RL_INCH
    buffer = io.BytesIO()
    doc = _RLSimpleDocTemplate(
        buffer, pagesize=_REPORTLAB_LETTER,
        leftMargin=margin, rightMargin=margin, topMargin=margin, bottomMargin=margin,
    )
    story: List[Any] = []

    # ---- Masthead: logo, title, subtitle, rule ----
    logo_path = _resolve_logo_path()
    if logo_path:
        try:
            reader = _RLImageReader(logo_path)
            iw, ih = reader.getSize()
            target_w = _LOGO_WIDTH_IN * _RL_INCH
            logo_img = _RLImage(logo_path, width=target_w, height=target_w * (ih / iw))
            logo_img.hAlign = "CENTER"
            story.append(logo_img)
            story.append(_RLSpacer(1, 8))
        except Exception:
            story.append(_RLParagraph(_xml_escape("[Company logo — place a logo.png/.jpg in assets/]"), placeholder_style))
    else:
        story.append(_RLParagraph(_xml_escape("[Company logo — place a logo.png/.jpg in assets/]"), placeholder_style))

    story.append(_RLParagraph(_xml_escape(parsed["title"].upper()), title_style))
    story.append(_RLParagraph(_xml_escape(subtitle), subtitle_style))
    story.append(_RLHRFlowable(width="100%", thickness=1, color=navy, spaceBefore=0, spaceAfter=12))

    # ---- Target Audience + Duration fields ----
    story.append(meta_line("Target Audience", audience, meta_style))
    story.append(meta_line("Duration", duration, duration_style))

    # ---- Sections ----
    for name in REQUIRED_SECTIONS:
        story.append(_RLParagraph(_xml_escape(name), heading_style))
        story.append(_RLHRFlowable(width="100%", thickness=0.75, color=navy, spaceBefore=0, spaceAfter=8))
        bullets = parsed["sections"].get(name) or ["(none provided)"]
        for bullet in bullets:
            story.append(_RLParagraph("•  " + _xml_escape(bullet), bullet_style))

    # ---- Footer: drawn on every page (canvas, not a flowable) ----
    def draw_footer(canvas, _doc):
        canvas.saveState()
        page_w, _page_h = _REPORTLAB_LETTER
        line_y = 0.55 * _RL_INCH
        canvas.setStrokeColor(light_gray)
        canvas.setLineWidth(0.5)
        canvas.line(margin, line_y, page_w - margin, line_y)
        canvas.setFillColor(gray)
        canvas.setFont(_PDF_FONT_REGULAR, 8)
        canvas.drawCentredString(page_w / 2, line_y - 12, f"© {datetime.date.today().year} Big B Labs. All rights reserved.")
        canvas.restoreState()

    doc.build(story, onFirstPage=draw_footer, onLaterPages=draw_footer)
    return buffer.getvalue()
