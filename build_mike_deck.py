"""Build Mike's graphic-heavy, literature-backed presentation (Slidedeck_Mike.pptx).

Preserves the FSU Creative Theme (masters, layouts, Garnet/Gold branding,
embedded Open Sans fonts, top-right FSU logo, and Garnet footer bar) from
Slidedeck.pptx while embedding 300-DPI flat-vector diagrams & UI mockups from
assets/ (generated via render_graphics.py).

Run via:
    uv run --with matplotlib --with pillow python3 render_graphics.py
    uv run --with python-pptx python3 build_mike_deck.py
"""

from __future__ import annotations

from pathlib import Path
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

BASE_DIR = Path(__file__).resolve().parent
TEMPLATE_PPTX = BASE_DIR / "Slidedeck.pptx"
OUTPUT_PPTX = BASE_DIR / "Slidedeck_Mike.pptx"
ASSETS_DIR = BASE_DIR / "assets"

# FSU Creative Theme Palette
GARNET = RGBColor(0x78, 0x2F, 0x40)
DARK_GARNET = RGBColor(0x52, 0x1B, 0x28)
GOLD = RGBColor(0xCE, 0xB8, 0x88)
DARK_GOLD = RGBColor(0x8C, 0x6D, 0x2E)
SLATE = RGBColor(0x41, 0x55, 0x63)
TEAL = RGBColor(0x2B, 0x7A, 0x75)

WHITE = RGBColor(0xFF, 0xFF, 0xFF)
INK = RGBColor(0x22, 0x22, 0x22)
MUTED = RGBColor(0x5A, 0x5F, 0x66)
BORDER = RGBColor(0xD8, 0xD4, 0xCE)
LIGHT_BG = RGBColor(0xF6, 0xF5, 0xF2)
LIGHT_GARNET = RGBColor(0xF8, 0xEF, 0xF1)
LIGHT_SLATE = RGBColor(0xEE, 0xF2, 0xF5)
LIGHT_TEAL = RGBColor(0xEB, 0xF5, 0xF4)
SOFT_CREAM = RGBColor(0xF5, 0xEE, 0xE2)

FONT_HEAD = "Open Sans SemiBold"
FONT_BODY = "Open Sans"


def clear_existing_slides(prs: Presentation) -> None:
    sld_id_lst = prs.slides._sldIdLst
    for sld_id in list(sld_id_lst):
        prs.part.drop_rel(sld_id.rId)
        sld_id_lst.remove(sld_id)


def set_notes(slide, text: str) -> None:
    tf = slide.notes_slide.notes_text_frame
    tf.clear()
    for i, line in enumerate(text.strip().splitlines()):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = line


def disable_shadow(shape) -> None:
    shape.shadow.inherit = False


def set_shape_border(shape, color: RGBColor | None, width_pt: float = 1.0) -> None:
    if color is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = color
        shape.line.width = Pt(width_pt)


def zero_margins(tf, lr: float = 0.0, tb: float = 0.0) -> None:
    tf.margin_left = Inches(lr)
    tf.margin_right = Inches(lr)
    tf.margin_top = Inches(tb)
    tf.margin_bottom = Inches(tb)


def add_rect(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    fill: RGBColor | None = None,
    border: RGBColor | None = None,
    border_pt: float = 1.0,
    rounded: bool = False,
    radius: float = 0.06,
):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shp = slide.shapes.add_shape(shape_type, Inches(left), Inches(top), Inches(width), Inches(height))
    if rounded:
        try:
            shp.adjustments[0] = radius
        except Exception:
            pass
    if fill is None:
        shp.fill.background()
    else:
        shp.fill.solid()
        shp.fill.fore_color.rgb = fill
    set_shape_border(shp, border, border_pt)
    disable_shadow(shp)
    zero_margins(shp.text_frame)
    return shp


def add_label_shape(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str,
    fill: RGBColor | None,
    text_color: RGBColor,
    font_size: float = 13,
    font_name: str = FONT_HEAD,
    bold: bool = True,
    align: PP_ALIGN = PP_ALIGN.CENTER,
    border: RGBColor | None = None,
    border_pt: float = 1.0,
    rounded: bool = False,
    radius: float = 0.16,
    pad_lr: float = 0.10,
):
    shp = add_rect(
        slide, left, top, width, height, fill=fill, border=border, border_pt=border_pt, rounded=rounded, radius=radius
    )
    tf = shp.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    zero_margins(tf, lr=pad_lr, tb=0.02)
    for idx, line in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        r = p.add_run()
        r.text = line
        r.font.name = font_name
        r.font.size = Pt(font_size)
        r.font.bold = bold
        r.font.color.rgb = text_color
    return shp


def add_textbox(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str = "",
    font_name: str = FONT_BODY,
    font_size: float = 14,
    bold: bool = False,
    italic: bool = False,
    color: RGBColor = INK,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    valign: MSO_ANCHOR = MSO_ANCHOR.TOP,
    margin_lr: float = 0.04,
    margin_tb: float = 0.02,
    line_spacing: float = 1.14,
):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    zero_margins(tf, lr=margin_lr, tb=margin_tb)
    if text:
        for idx, line in enumerate(text.split("\n")):
            p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
            p.alignment = align
            p.line_spacing = line_spacing
            r = p.add_run()
            r.text = line
            r.font.name = font_name
            r.font.size = Pt(font_size)
            r.font.bold = bold
            r.font.italic = italic
            r.font.color.rgb = color
    return tb


def setup_visual_slide(prs: Presentation, title: str, subtitle: str, slide_num: int, kicker: str | None = None):
    """Create a clean, spacious FSU content slide optimized for big visual graphics."""
    slide = prs.slides.add_slide(prs.slide_layouts[8])  # BLANK layout (keeps FSU logo & Garnet footer)
    for ph in slide.placeholders:
        idx = ph.placeholder_format.idx
        if idx == 10:
            ph.text = "Dec 7, 2026"
            for p in ph.text_frame.paragraphs:
                for r in p.runs:
                    r.font.name = FONT_BODY
                    r.font.size = Pt(11)
                    r.font.color.rgb = WHITE
        elif idx == 12:
            ph.text = str(slide_num)
            for p in ph.text_frame.paragraphs:
                p.alignment = PP_ALIGN.RIGHT
                for r in p.runs:
                    r.font.name = FONT_BODY
                    r.font.size = Pt(11)
                    r.font.color.rgb = WHITE

    if kicker:
        kicker_w = max(2.65, len(kicker) * 0.115 + 0.40)
        add_label_shape(
            slide,
            left=0.65,
            top=0.22,
            width=kicker_w,
            height=0.28,
            text=kicker,
            fill=LIGHT_GARNET,
            text_color=GARNET,
            font_size=10.5,
            align=PP_ALIGN.CENTER,
            rounded=True,
            radius=0.22,
        )
        title_top = 0.52
        sub_top = 1.00
        line_top = 1.34
    else:
        title_top = 0.28
        sub_top = 0.84
        line_top = 1.24

    add_textbox(
        slide,
        left=0.65,
        top=title_top,
        width=11.10,
        height=0.52,
        text=title,
        font_name=FONT_HEAD,
        font_size=26,
        bold=True,
        color=GARNET,
    )
    if subtitle:
        add_textbox(
            slide,
            left=0.65,
            top=sub_top,
            width=11.10,
            height=0.34,
            text=subtitle,
            font_name=FONT_BODY,
            font_size=13.5,
            color=MUTED,
        )
    add_rect(slide, left=0.65, top=line_top, width=12.03, height=0.03, fill=GOLD, border=None)
    return slide, line_top + 0.14


def add_citation_bar(slide, text: str) -> None:
    """Clean low-profile citation strip right above the Garnet footer."""
    add_textbox(
        slide,
        left=0.65,
        top=6.44,
        width=12.03,
        height=0.36,
        text=text,
        font_name=FONT_BODY,
        font_size=10.5,
        italic=True,
        color=MUTED,
        valign=MSO_ANCHOR.MIDDLE,
    )


def add_picture(slide, filename: str, left: float, top: float, width: float) -> None:
    path = ASSETS_DIR / filename
    if not path.exists():
        raise FileNotFoundError(f"Missing graphic asset: {path}. Run render_graphics.py first.")
    slide.shapes.add_picture(str(path), Inches(left), Inches(top), width=Inches(width))


# ---------------------------------------------------------------------------
# Slide Builders (10 Visual Slides)
# ---------------------------------------------------------------------------

def build_slide_1(prs: Presentation) -> None:
    """Slide 1: Visual Section Hero."""
    slide = prs.slides.add_slide(prs.slide_layouts[4])  # SECTION_HEADER
    for ph in slide.placeholders:
        idx = ph.placeholder_format.idx
        if idx in (0, 1):
            ph.text = ""
        elif idx == 10:
            ph.text = "Dec 7, 2026"
            for p in ph.text_frame.paragraphs:
                for r in p.runs:
                    r.font.name = FONT_BODY
                    r.font.size = Pt(11)
                    r.font.color.rgb = SOFT_CREAM
        elif idx == 12:
            ph.text = "1"
            for p in ph.text_frame.paragraphs:
                p.alignment = PP_ALIGN.RIGHT
                for r in p.runs:
                    r.font.name = FONT_BODY
                    r.font.size = Pt(11)
                    r.font.color.rgb = SOFT_CREAM

    add_label_shape(
        slide, 0.80, 1.15, 4.70, 0.40,
        text="RESPONSIBLE USE OF AI IN RESEARCH  •  PART 2 OF 3",
        fill=DARK_GARNET, text_color=GOLD, font_size=11, border=GOLD, border_pt=1.0, rounded=True, radius=0.18,
    )
    add_textbox(
        slide, 0.80, 1.78, 11.40, 1.75,
        text="Process of Research &\nAI-Integrated Methods",
        font_name=FONT_HEAD, font_size=44, bold=True, color=WHITE, line_spacing=1.08,
    )
    add_rect(slide, 0.80, 3.70, 2.40, 0.06, fill=GOLD, border=None)
    add_textbox(
        slide, 0.80, 3.98, 10.60, 0.60,
        text="Tracking & Documenting AI Across the Research Lifecycle",
        font_name=FONT_BODY, font_size=21, color=SOFT_CREAM,
    )
    add_textbox(
        slide, 0.80, 4.98, 5.50, 0.40,
        text="Mike  •  10-Minute Overview",
        font_name=FONT_HEAD, font_size=15, bold=True, color=GOLD,
    )

    pill_y = 5.68
    pills = [
        (0.80, 3.25, "1. Inputs (Bobby)", DARK_GARNET, SOFT_CREAM, False),
        (4.50, 3.95, "2. Process & Methods (Mike)", GOLD, DARK_GARNET, True),
        (8.90, 3.55, "3. Outputs (Mary)", DARK_GARNET, SOFT_CREAM, False),
    ]
    for px, pw, label, fc, tc, active in pills:
        add_label_shape(
            slide, px, pill_y, pw, 0.58,
            text=label, fill=fc, text_color=tc,
            font_size=13.5, font_name=FONT_HEAD if active else FONT_BODY, bold=active,
            border=GOLD if active else RGBColor(0xA6, 0x7A, 0x84), border_pt=1.5 if active else 1.0,
            rounded=True, radius=0.16,
        )
    for ax in (4.12, 8.51):
        arr = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(ax), Inches(pill_y + 0.17), Inches(0.32), Inches(0.24))
        arr.fill.solid()
        arr.fill.fore_color.rgb = GOLD
        set_shape_border(arr, None)
        disable_shadow(arr)

    set_notes(
        slide,
        """[Timing: 0:00 – 0:20]
- Handoff from Bobby: Bobby covered what goes INTO AI tools (data privacy, security, permissions).
- My 10 minutes focus on the PROCESS—how to track AI while you work, how to handle agentic AI with Git alongside everyday non-coding tools, and concrete examples from published STEM, Humanities, and Social Sciences literature.
- This sets up Mary's segment on OUTPUTS, disclosure, and research integrity.""",
    )


def build_slide_2(prs: Presentation) -> None:
    """Slide 2: Memory Fades. Documentation Doesn't."""
    slide, top = setup_visual_slide(
        prs,
        title="Memory Fades. Documentation Doesn't.",
        subtitle="Capture four lightweight facts while you work — don't reconstruct from memory at submission.",
        slide_num=2,
    )
    add_picture(slide, "g2_memory_vs_trail.png", left=0.65, top=top + 0.04, width=12.03)
    set_notes(
        slide,
        """[Timing: 0:20 – 1:05]
- Most researchers only think about documenting AI when a journal form asks "Did you use generative AI?"
- Five months into a project, nobody remembers which model version ran, what prompt shaped an analysis, or what changed—and cloud models silently update behind the scenes.
- Treat AI like a research instrument or collaborator. Capture four simple things as you go:
  1. Tool & Version (model name + date)
  2. Role & Prompts (boundaries of what AI did vs. did not do)
  3. Human Check (how you verified, tested, or corrected outputs)
  4. Saved Trail (where the log, version history, or code lives).""",
    )


def build_slide_3(prs: Presentation) -> None:
    """Slide 3: Log at Milestones, Not Keystrokes."""
    slide, top = setup_visual_slide(
        prs,
        title="Track at Milestones, Not Keystrokes",
        subtitle="A five-station checkpoint rhythm across the research lifecycle.",
        slide_num=3,
    )
    add_picture(slide, "g3_lifecycle_arc.png", left=0.65, top=top + 0.08, width=12.03)
    set_notes(
        slide,
        """[Timing: 1:05 – 1:50]
- Tracking doesn't mean bureaucratic keystroke logging. Drop a lightweight checkpoint at each phase you already have:
  1. Design & Lit: save search/synthesis prompts, note planned AI use in preregistration, verify every citation.
  2. Data Prep: track cleaning scripts, OCR/transcription checks, and draft codebooks.
  3. Analysis: keep script runs, prompt iterations, and qualitative analytic memos.
  4. Drafting: save named pre- and post-AI manuscript snapshots.
  5. Archival: distill the log into a crisp Methods statement and share clean artifacts (stripped of sensitive data).
- Notice the green bar across the bottom: every single milestone ends with human verification.""",
    )


def build_slide_4(prs: Presentation) -> None:
    """Slide 4: Everyday Tools (No Code Required)."""
    slide, top = setup_visual_slide(
        prs,
        title="Everyday Tracking Tools (No Code Required)",
        subtitle="Familiar tools already handle most writing, archival, and qualitative workflows.",
        slide_num=4,
    )
    add_picture(slide, "g4_ui_mockups.png", left=0.65, top=top + 0.04, width=12.03)
    set_notes(
        slide,
        """[Timing: 1:50 – 2:50]
- You don't need programming tools to document AI responsibly. Four everyday options cover most workflows:
  1. Lightweight AI Use Log: a single shared Excel/Google Sheet table right in your project folder + PDF exports of key chats before they get buried.
  2. Word Track Changes & Google Docs Version History: name versions explicitly before and after an AI pass (e.g., v2_pre-AI → v3_human-reviewed) and keep author comments explaining edits.
  3. Preregistration & Archival Repositories: Timely update—OSF stopped allowing new OSF Projects on Nov 16, 2026 (existing projects go read-only Feb 19, 2027), though OSF Registries remain active for preregistration. For active versioned files use FSU OneDrive/SharePoint (remembering data-security limits for PII/PHI), and archive frozen, citable snapshots with DOIs on Zenodo or FSU's DigiNole.
  4. Lab Notebooks (LabArchives, Notion, OneNote) & Qualitative Memos (NVivo, MAXQDA, Dedoose): keep your analytic rationale right next to the primary passage or bench note.
- Now: these work great when YOU copy-paste from a chat window. What changes when AI edits your project files directly?""",
    )


def build_slide_5(prs: Presentation) -> None:
    """Slide 5: Agentic AI & Git."""
    slide, top = setup_visual_slide(
        prs,
        title="When AI Edits Your Files Directly: Enter Git",
        subtitle="Agentic tools modify whole folders at once — Git is 'Track Changes' for an entire project.",
        slide_num=5,
    )
    add_picture(slide, "g5_git_agentic.png", left=0.65, top=top + 0.02, width=12.03)
    add_citation_bar(
        slide,
        "Literature tie-in: Bridgeford et al. (2026), PLOS Computational Biology — recommends Git commits as safety nets to review & revert AI coding edits.",
    )
    set_notes(
        slide,
        """[Timing: 2:50 – 4:05]
- Look at the left side: with conversational AI (ChatGPT, Claude Web), you copy-paste into one document. Manual logs keep up easily.
- With agentic AI—tools like Claude Code or Replit, which show up in our afternoon case studies—one prompt can edit five files across a project folder in seconds. Manual logs break down immediately.
- Look at the right side: think of Git simply as "Track Changes for an entire project folder." Only three concepts matter:
  1. Snapshots (Commits): save a checkpoint before and after every AI session.
  2. Sandboxes (Branches): let an agent test edits on a side branch without touching your verified main work.
  3. Redlines (Diffs): inspect every single line added (green) or removed (red) before accepting.
- Point-and-click tools like GitHub Desktop and VS Code mean zero command-line coding required—and linking GitHub to Zenodo automatically mints a permanent citable DOI on release (and protects your workflow from platform churn like the OSF Projects sunset).
- Bridgeford et al. (2026, PLOS Comp Biol) highlight Git commits as an essential safety net so you can revert instantly when an AI agent goes astray.""",
    )


def build_slide_6(prs: Presentation) -> None:
    """Slide 6: Literature Spotlight — STEM."""
    slide, top = setup_visual_slide(
        prs,
        title="STEM: Auditable AI Code & Prompt Repositories",
        subtitle="Real-world life science frameworks pair archived prompts, Git diffs, and synthetic tests.",
        slide_num=6,
        kicker="LITERATURE SPOTLIGHT  •  STEM",
    )
    add_picture(slide, "g6_stem_lit.png", left=0.65, top=top + 0.04, width=12.03)
    add_citation_bar(
        slide,
        "Sharpton, Davis II & Alexiev (2026), PLOS Comp Biol (DOI: 10.1371/journal.pcbi.1014776; github.com/SharptonLab/PromptLab)  •  Bridgeford et al. (2026), PLOS Comp Biol (DOI: 10.1371/journal.pcbi.1014428)",
    )
    set_notes(
        slide,
        """[Timing: 4:05 – 5:00]
- Let's look at concrete published examples from the last year across all three divisions—starting with STEM.
- Sharpton, Davis II & Alexiev (2026) in PLOS Computational Biology publish an open companion repository (SharptonLab/PromptLab) storing exact model settings, versioned prompt logs, and verification scripts alongside analysis code.
- Complementing that, Bridgeford et al. (2026) in PLOS Computational Biology ("Twelve quick tips for AI-assisted coding in science") emphasize breaking AI-assisted work into small Git commits—caching verified checkpoints so any hallucinated bug can be spotted in a diff and reverted immediately.
- Notice the key STEM pattern: Prompts + Git history + independent synthetic benchmark tests.""",
    )


def build_slide_7(prs: Presentation) -> None:
    """Slide 7: Literature Spotlight — Humanities."""
    slide, top = setup_visual_slide(
        prs,
        title="Humanities: Transparent Archival Transcription",
        subtitle="Benchmarking LLM manuscript transcription against scholar ground truth — and closing the disclosure gap.",
        slide_num=7,
        kicker="LITERATURE SPOTLIGHT  •  HUMANITIES",
    )
    add_picture(slide, "g7_humanities_lit.png", left=0.65, top=top + 0.04, width=12.03)
    add_citation_bar(
        slide,
        "Humphries, Leddy, Downton et al. (2025), Historical Methods 58(3):175–193 (DOI: 10.1080/01615440.2025.2500309)  •  Ma, Zhang & Wisnicki (2025), arXiv:2507.03216",
    )
    set_notes(
        slide,
        """[Timing: 5:00 – 5:55]
- In the Humanities, Humphries, Leddy, Downton et al. (2025) published a landmark study in Historical Methods evaluating commercial LLMs on 18th- and 19th-century handwritten archival English documents.
- Notice how they documented their process: they saved exact model versions and paleographic prompts ("keep original spelling, mark illegible words"), audited outputs against human ground-truth transcriptions to catch silent modernization or hallucinations, and openly reported error rates (dropping as low as 1.8% character error rate and 3.5% word error rate).
- Underneath, Ma, Zhang & Wisnicki (2025) surveyed Digital Humanities scholars and found a real gap: actual AI adoption for OCR, translation, and editing is growing fast, while formal methodological disclosure lags behind.
- You don't need Git here—named Word/Docs versions plus a transparent preface or footnote closes that gap cleanly.""",
    )


def build_slide_8(prs: Presentation) -> None:
    """Slide 8: Literature Spotlight — Social Sciences."""
    slide, top = setup_visual_slide(
        prs,
        title="Social Sciences: Human–LLM Qualitative Coding",
        subtitle="Benchmarking LLMs against human coders with open OSF codebooks, prompts, and reliability audits.",
        slide_num=8,
        kicker="LITERATURE SPOTLIGHT  •  SOCIAL SCIENCES",
    )
    add_picture(slide, "g8_socsci_lit.png", left=0.65, top=top + 0.04, width=12.03)
    add_citation_bar(
        slide,
        "Than, Fan, Law, Nelson & McCall (2025), Sociological Methods & Research 54(3):849–888 (DOI: 10.1177/00491241251339188; Open OSF Archive: osf.io/wg82k)",
    )
    set_notes(
        slide,
        """[Timing: 5:55 – 6:50]
- In Social Sciences, Than, Fan, Law, Nelson & McCall (2025) in Sociological Methods & Research ("Updating 'The Future of Coding'") systematically tested GPT-4, Llama 3, and Gemma against human hand-coding.
- Look at the workflow on the left: humans build the gold-standard codebook, run benchmarked LLMs with documented prompts, and audit agreement code-by-code—flagging nuanced themes where human judgment must override the model (illustrated on the right).
- Even better: they deposited the full replication package on OSF (osf.io/wg82k)—codebook, exact prompt templates, scripts, and agreement scores—so any reviewer can inspect how conclusions were reached.
- Note for new studies starting today: existing public OSF archives like osf.io/wg82k remain permanently readable, while new projects should deposit the same 4-part replication package on Zenodo, FSU's DigiNole, or a disciplinary repo (e.g., ICPSR or QDR).""",
    )


def build_slide_9(prs: Presentation) -> None:
    """Slide 9: Four Visual Habits + Handoff to Mary."""
    slide, top = setup_visual_slide(
        prs,
        title="Four Habits to Start Tomorrow",
        subtitle="Simple process habits make disclosure effortless when it's time to publish.",
        slide_num=9,
    )
    add_picture(slide, "g9_habits_strip.png", left=0.65, top=top + 0.04, width=12.03)

    # Bottom Garnet Handoff Hero Banner
    by = 4.44
    bh = 2.18
    add_rect(slide, 0.65, by, 12.03, bh, fill=GARNET, border=None, rounded=False)
    add_rect(slide, 0.65, by, 12.03, 0.09, fill=GOLD, border=None)

    add_textbox(
        slide, 1.00, by + 0.28, 7.35, 1.25,
        text="“You can’t responsibly disclose or defend\nyour outputs if you didn’t track your process.”",
        font_name=FONT_HEAD, font_size=21, bold=True, color=WHITE, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.18,
    )
    add_textbox(
        slide, 1.00, by + 1.56, 7.35, 0.40,
        text="Up Next: Mary  —  Outputs of Research & Research Misconduct",
        font_name=FONT_BODY, font_size=14, color=SOFT_CREAM,
    )

    # Vertical gold divider
    add_rect(slide, 8.68, by + 0.34, 0.03, bh - 0.60, fill=GOLD, border=None)

    # Right Q&A Callout
    add_textbox(
        slide, 8.95, by + 0.36, 3.45, 0.42,
        text="CLARIFICATORY Q&A",
        font_name=FONT_HEAD, font_size=12, bold=True, color=GOLD, align=PP_ALIGN.CENTER,
    )
    add_label_shape(
        slide, 9.10, by + 0.88, 3.15, 0.72,
        text="Questions?\n(~2 minutes)",
        fill=GOLD, text_color=DARK_GARNET, font_size=15, rounded=True, radius=0.18,
    )

    set_notes(
        slide,
        """[Timing: 6:50 – 7:40 speaking | 7:40 – 10:00 Q&A]
- Wrap up with four effortless habits:
  1. Decide Day 1 where AI is allowed and where the log lives.
  2. Match the tool—Docs, OneDrive/SharePoint, archival repos (Zenodo/DigiNole), and notebooks for writing & qualitative work; Git for code & agentic tools.
  3. Log human verification, not just prompts.
  4. Keep the trail share-ready so Mary's stage (disclosure & research integrity) is painless.
- Pause for ~2 minutes of clarificatory questions, then hand off to Mary.""",
    )


def build_slide_10(prs: Presentation) -> None:
    """Slide 10: Afternoon Case Study Discussion (Streamlined Visual Cards)."""
    slide, top = setup_visual_slide(
        prs,
        title="Case Study Discussion: Process & Methods Lens",
        subtitle="Afternoon Think-Pair-Share  •  Key Process Questions for Our 3 Workshop Cases",
        slide_num=10,
    )

    cases = [
        (
            "CASE 1: Job Outcomes",
            "Replit • Spencer Fdn • Elsevier / OUP",
            SLATE,
            "g10_case1.png",
            [
                "How do you verify 'vibe-coded' simulation math?",
                "What Git / version trail backs a live public dashboard?",
            ],
        ),
        (
            "CASE 2: Triage Chatbot",
            "Gemini • FDOH • Springer / Sage",
            GARNET,
            "g10_case2.png",
            [
                "How do you track prompt & silent model drift?",
                "Who approves & logs updates across FSU + FDOH?",
            ],
        ),
        (
            "CASE 3: Elderly QoL",
            "Claude Code • NIH/NIA • Mobility + Interviews",
            TEAL,
            "g10_case3.png",
            [
                "How do Git diffs audit multi-file agentic edits?",
                "How do you separate real interviews from composite cases?",
            ],
        ),
    ]

    cw = 3.83
    gap = 0.27
    cy = top + 0.04
    ch = 5.18
    for idx, (ctitle, cmeta, accent, img_name, qs) in enumerate(cases):
        cx = 0.65 + idx * (cw + gap)
        add_rect(slide, cx, cy, cw, ch, fill=WHITE, border=BORDER, border_pt=1.0, rounded=False)
        add_label_shape(
            slide, cx, cy, cw, 0.54, text=ctitle, fill=accent, text_color=WHITE, font_size=15, align=PP_ALIGN.LEFT, pad_lr=0.16
        )
        # Visual graphic header inside card
        add_picture(slide, img_name, left=cx + 0.12, top=cy + 0.66, width=cw - 0.24)
        # Tag line
        add_textbox(
            slide, cx + 0.14, cy + 2.12, cw - 0.28, 0.34,
            text=cmeta, font_name=FONT_HEAD, font_size=11.2, color=accent, align=PP_ALIGN.CENTER,
        )
        add_rect(slide, cx + 0.20, cy + 2.50, cw - 0.40, 0.02, fill=BORDER, border=None)

        # Two crisp visual question tiles
        for qi, qtxt in enumerate(qs):
            qy = cy + 2.66 + qi * 1.18
            add_rect(slide, cx + 0.16, qy, cw - 0.32, 1.02, fill=LIGHT_BG, border=BORDER, border_pt=0.8, rounded=True, radius=0.08)
            add_rect(slide, cx + 0.16, qy, 0.09, 1.02, fill=accent, border=None)
            add_textbox(
                slide, cx + 0.34, qy + 0.08, cw - 0.56, 0.86,
                text=qtxt, font_name=FONT_HEAD, font_size=13.5, color=INK, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.16,
            )

    set_notes(
        slide,
        """[Afternoon Session: 1:15 – 2:00pm Think-Pair-Share | Appendix Slide]
- Streamlined visual discussion prompts mapped directly to JP's three draft cases on Slide 3 of Slidedeck.pptx.
- Keep slide text scannable while using mike_facilitator_guide.md for deeper follow-up probes and key takeaways.""",
    )


def main() -> None:
    prs = Presentation(str(TEMPLATE_PPTX))
    clear_existing_slides(prs)

    build_slide_1(prs)
    build_slide_2(prs)
    build_slide_3(prs)
    build_slide_4(prs)
    build_slide_5(prs)
    build_slide_6(prs)
    build_slide_7(prs)
    build_slide_8(prs)
    build_slide_9(prs)
    build_slide_10(prs)

    prs.save(str(OUTPUT_PPTX))
    print(f"Successfully built {OUTPUT_PPTX} with {len(prs.slides)} slides.")


if __name__ == "__main__":
    main()
