"""Build Mike's fully editable, literature-backed presentation (Slidedeck_Mike.pptx).

Preserves the FSU Creative Theme (masters, layouts, ACCENT_1..4 theme color
bindings, top-right FSU logo, Garnet footer bar, and Open Sans typography) from
Slidedeck.pptx. Every card, panel, header, pill, table row, code diff, bar chart,
arrow, and label is built as a native editable PowerPoint shape/textbox; only
tiny standalone decorative icons are embedded as high-res 512x512 transparent
PNGs (standard OOXML <a:blip r:embed>) for 100% Google Slides + PowerPoint
compatibility.

Run via:
    uv run --with resvg-py python3 render_icons.py
    uv run --with python-pptx python3 build_mike_deck.py
"""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Sequence

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE, MSO_THEME_COLOR
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

BASE_DIR = Path(__file__).resolve().parent
TEMPLATE_PPTX = BASE_DIR / "Slidedeck.pptx"
OUTPUT_PPTX = BASE_DIR / "Slidedeck_Mike.pptx"
ICONS_DIR = BASE_DIR / "assets" / "icons"

NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"


@dataclass(frozen=True)
class ThemeCol:
    theme_color: MSO_THEME_COLOR
    brightness: float = 0.0


ColorSpec = RGBColor | ThemeCol | None

# FSU Creative Theme-Bound Palette (binds directly to Slidedeck.pptx theme1.xml)
GARNET = ThemeCol(MSO_THEME_COLOR.ACCENT_1)                 # #782F40
DARK_GARNET = ThemeCol(MSO_THEME_COLOR.ACCENT_1, -0.32)     # ~#52202B
LIGHT_GARNET = ThemeCol(MSO_THEME_COLOR.ACCENT_1, 0.88)     # ~#F7EEF0
BORDER_GARNET = ThemeCol(MSO_THEME_COLOR.ACCENT_1, 0.65)    # ~#DFC0C7

GOLD = ThemeCol(MSO_THEME_COLOR.ACCENT_2)                   # #CEB888
DARK_GOLD = ThemeCol(MSO_THEME_COLOR.ACCENT_2, -0.36)       # ~#8A7342
GOLD_ARROW = ThemeCol(MSO_THEME_COLOR.ACCENT_2, -0.16)      # ~#B3965B
LIGHT_GOLD = ThemeCol(MSO_THEME_COLOR.ACCENT_2, 0.80)       # ~#F7F3EA
SOFT_CREAM = ThemeCol(MSO_THEME_COLOR.ACCENT_2, 0.72)       # ~#F3ECDE

SLATE = ThemeCol(MSO_THEME_COLOR.ACCENT_3)                  # #415563
MID_SLATE = ThemeCol(MSO_THEME_COLOR.ACCENT_3, 0.22)        # ~#5E7484
LIGHT_SLATE = ThemeCol(MSO_THEME_COLOR.ACCENT_3, 0.87)      # ~#ECF0F3
BORDER_SLATE = ThemeCol(MSO_THEME_COLOR.ACCENT_3, 0.62)     # ~#B7C4CD

TEAL = ThemeCol(MSO_THEME_COLOR.ACCENT_4, -0.40)            # ~#2C7570 (WCAG AA)
SOFT_TEAL = ThemeCol(MSO_THEME_COLOR.ACCENT_4)              # #5BB8B2
LIGHT_TEAL = ThemeCol(MSO_THEME_COLOR.ACCENT_4, 0.84)       # ~#EBF6F5

WHITE = ThemeCol(MSO_THEME_COLOR.BACKGROUND_1)              # #FFFFFF

# Neutral & Semantic UI Accents
INK = RGBColor(0x22, 0x22, 0x22)
MUTED = RGBColor(0x5A, 0x5F, 0x66)
BORDER = RGBColor(0xD6, 0xD1, 0xCA)
SUBTLE_LINE = RGBColor(0xE6, 0xE2, 0xDC)
LIGHT_BG = RGBColor(0xF6, 0xF5, 0xF2)
DARK_CODE_HDR = RGBColor(0x2F, 0x3E, 0x46)
SOFT_RED = RGBColor(0xFD, 0xEC, 0xEC)
BORDER_RED = RGBColor(0xDF, 0xAA, 0xAA)
RED_INK = RGBColor(0xB4, 0x23, 0x18)
SOFT_GREEN = RGBColor(0xE8, 0xF7, 0xEE)
GREEN_INK = RGBColor(0x16, 0x65, 0x34)
ORANGE_FLAG = RGBColor(0xD9, 0x82, 0x45)
HIGHLIGHT_YELLOW = RGBColor(0xFD, 0xE6, 0x8A)
DOT_RED = RGBColor(0xE5, 0x98, 0x9B)
DOT_GREEN = RGBColor(0x84, 0xD2, 0xC5)
PILL_MUTED_BORDER = RGBColor(0xA6, 0x7A, 0x84)

FONT_HEAD = "Open Sans SemiBold"
FONT_BODY = "Open Sans"
FONT_MONO = "Consolas"


# ---------------------------------------------------------------------------
# Core OOXML & Native Shape Helpers
# ---------------------------------------------------------------------------

def apply_color(color_fmt, spec: ColorSpec) -> None:
    if spec is None:
        return
    if isinstance(spec, ThemeCol):
        color_fmt.theme_color = spec.theme_color
        if spec.brightness:
            color_fmt.brightness = spec.brightness
    else:
        color_fmt.rgb = spec


def clear_existing_slides(prs: Presentation) -> None:
    sld_id_lst = prs.slides._sldIdLst
    for sld_id in list(sld_id_lst):
        prs.part.drop_rel(sld_id.rId)
        sld_id_lst.remove(sld_id)


def disable_shadow(shape) -> None:
    shape.shadow.inherit = False
    # Zero out theme effectRef (subtle top-light sheen) so flat shapes & two-part headers stay seamless
    style = shape._element.find("{http://schemas.openxmlformats.org/presentationml/2006/main}style")
    if style is not None:
        eff = style.find(f"{{{NS_A}}}effectRef")
        if eff is not None:
            eff.set("idx", "0")


def set_shape_border(
    shape,
    color: ColorSpec,
    width_pt: float = 1.0,
    dash: MSO_LINE_DASH_STYLE | None = None,
) -> None:
    if color is None:
        shape.line.fill.background()
    else:
        apply_color(shape.line.color, color)
        shape.line.width = Pt(width_pt)
        if dash is not None:
            shape.line.dash_style = dash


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
    fill: ColorSpec = None,
    border: ColorSpec = None,
    border_pt: float = 1.0,
    rounded: bool = False,
    radius: float = 0.08,
    top_rounded_only: bool = False,
    dash: MSO_LINE_DASH_STYLE | None = None,
):
    if top_rounded_only:
        shape_type = MSO_SHAPE.ROUND_2_SAME_RECTANGLE
    elif rounded:
        shape_type = MSO_SHAPE.ROUNDED_RECTANGLE
    else:
        shape_type = MSO_SHAPE.RECTANGLE
    shp = slide.shapes.add_shape(shape_type, Inches(left), Inches(top), Inches(width), Inches(height))
    if top_rounded_only:
        try:
            shp.adjustments[0] = radius
            shp.adjustments[1] = 0.0
        except Exception:
            pass
    elif rounded:
        try:
            shp.adjustments[0] = radius
        except Exception:
            pass
    if fill is None:
        shp.fill.background()
    else:
        shp.fill.solid()
        apply_color(shp.fill.fore_color, fill)
    set_shape_border(shp, border, border_pt, dash=dash)
    disable_shadow(shp)
    zero_margins(shp.text_frame)
    return shp


def add_circle(
    slide,
    cx: float,
    cy: float,
    r: float,
    fill: ColorSpec = None,
    border: ColorSpec = None,
    border_pt: float = 1.0,
):
    shp = slide.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(cx - r), Inches(cy - r), Inches(2 * r), Inches(2 * r)
    )
    if fill is None:
        shp.fill.background()
    else:
        shp.fill.solid()
        apply_color(shp.fill.fore_color, fill)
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
    fill: ColorSpec,
    text_color: ColorSpec,
    font_size: float = 13,
    font_name: str = FONT_HEAD,
    bold: bool = True,
    italic: bool = False,
    align: PP_ALIGN = PP_ALIGN.CENTER,
    valign: MSO_ANCHOR = MSO_ANCHOR.MIDDLE,
    border: ColorSpec = None,
    border_pt: float = 1.0,
    rounded: bool = False,
    radius: float = 0.16,
    top_rounded_only: bool = False,
    pad_lr: float = 0.08,
    pad_tb: float = 0.02,
    line_spacing: float = 1.12,
):
    shp = add_rect(
        slide,
        left,
        top,
        width,
        height,
        fill=fill,
        border=border,
        border_pt=border_pt,
        rounded=rounded,
        radius=radius,
        top_rounded_only=top_rounded_only,
    )
    tf = shp.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    zero_margins(tf, lr=pad_lr, tb=pad_tb)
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
        apply_color(r.font.color, text_color)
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
    color: ColorSpec = INK,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    valign: MSO_ANCHOR = MSO_ANCHOR.TOP,
    margin_lr: float = 0.03,
    margin_tb: float = 0.01,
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
            apply_color(r.font.color, color)
    return tb


def add_connector_arrow(
    slide,
    x1: float,
    y1: float,
    x2: float,
    y2: float,
    color: ColorSpec = GOLD_ARROW,
    width_pt: float = 2.4,
    end_arrow: bool = True,
    arrow_w: str = "med",
    arrow_len: str = "med",
    dash: MSO_LINE_DASH_STYLE | None = None,
    connector_type: MSO_CONNECTOR = MSO_CONNECTOR.STRAIGHT,
):
    conn = slide.shapes.add_connector(
        connector_type, Inches(x1), Inches(y1), Inches(x2), Inches(y2)
    )
    apply_color(conn.line.color, color)
    conn.line.width = Pt(width_pt)
    if dash is not None:
        conn.line.dash_style = dash
    disable_shadow(conn)
    if end_arrow:
        ln = conn._element.spPr.find(f"{{{NS_A}}}ln")
        if ln is not None:
            tail = etree.SubElement(ln, f"{{{NS_A}}}tailEnd")
            tail.set("type", "triangle")
            tail.set("w", arrow_w)
            tail.set("len", arrow_len)
    return conn


def add_icon(
    slide,
    icon_name: str,
    left: float,
    top: float,
    width: float,
    height: float | None = None,
):
    """Embed a tiny standalone high-res transparent PNG icon via standard OOXML <a:blip>.

    Uses 512x512 transparent PNGs (generated from SVG sources by render_icons.py)
    so icons survive PowerPoint save round-trips and upload cleanly to Google Slides.
    """
    png_path = ICONS_DIR / f"{icon_name}.png"
    if not png_path.exists():
        raise FileNotFoundError(
            f"Missing PNG icon '{icon_name}' in {ICONS_DIR}. Run render_icons.py first."
        )

    return (
        slide.shapes.add_picture(str(png_path), Inches(left), Inches(top), width=Inches(width), height=Inches(height))
        if height is not None
        else slide.shapes.add_picture(str(png_path), Inches(left), Inches(top), width=Inches(width))
    )


def add_circle_icon(
    slide,
    cx: float,
    cy: float,
    r: float,
    icon_name: str,
    fill: ColorSpec,
    border: ColorSpec = None,
    border_pt: float = 1.0,
    icon_scale: float = 1.18,
    halo_fill: ColorSpec = None,
):
    """Draw a native circle badge (with optional soft outer halo) + centered PNG icon."""
    if halo_fill is not None:
        add_circle(slide, cx, cy, r + 0.09, fill=halo_fill, border=None)
    add_circle(slide, cx, cy, r, fill=fill, border=border, border_pt=border_pt)
    sz = r * icon_scale
    add_icon(slide, icon_name, cx - sz / 2, cy - sz / 2, width=sz, height=sz)


def add_panel_with_header(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    title: str,
    header_fill: ColorSpec,
    body_fill: ColorSpec = LIGHT_BG,
    border: ColorSpec = BORDER,
    border_pt: float = 1.1,
    header_h: float = 0.50,
    title_size: float = 11.5,
    badge_text: str | None = None,
    badge_fill: ColorSpec = None,
    badge_text_color: ColorSpec = WHITE,
    badge_border: ColorSpec = None,
    badge_w: float = 1.36,
):
    """Draw a clean rounded panel with flush top-rounded header bar and optional badge."""
    # Universal cross-viewer top-rounded header bar (works identically in PowerPoint, Keynote, Quick Look)
    add_rect(slide, left, top, width, height, fill=body_fill, border=border, border_pt=border_pt, rounded=True, radius=0.04)
    hdr_radius = min(0.32, (0.04 * min(width, height)) / max(header_h, 0.20) * 1.15)
    add_rect(
        slide,
        left,
        top,
        width,
        header_h,
        fill=header_fill,
        border=None,
        rounded=True,
        radius=hdr_radius,
    )
    add_rect(
        slide,
        left,
        top + header_h * 0.55,
        width,
        header_h * 0.45,
        fill=header_fill,
        border=None,
        rounded=False,
    )
    title_left = left + 0.20
    title_w = width - (title_left - left) - (badge_w + 0.28 if badge_text else 0.16)
    add_textbox(
        slide,
        title_left,
        top + 0.02,
        title_w,
        header_h - 0.04,
        text=title,
        font_name=FONT_HEAD,
        font_size=title_size,
        bold=True,
        color=WHITE,
        valign=MSO_ANCHOR.MIDDLE,
        margin_lr=0.02,
    )

    if badge_text:
        bh = min(0.30, header_h - 0.16)
        add_label_shape(
            slide,
            left + width - badge_w - 0.16,
            top + (header_h - bh) / 2,
            badge_w,
            bh,
            text=badge_text,
            fill=badge_fill,
            text_color=badge_text_color,
            border=badge_border,
            border_pt=0.8,
            font_size=8.8,
            rounded=True,
            radius=0.35,
            pad_lr=0.04,
        )
    return top + header_h


def setup_visual_slide(prs: Presentation, title: str, slide_num: int, kicker: str | None = None):
    """Create a clean FSU content slide on BLANK layout (keeps FSU logo & Garnet footer)."""
    slide = prs.slides.add_slide(prs.slide_layouts[8])
    for ph in slide.placeholders:
        idx = ph.placeholder_format.idx
        if idx == 10:
            ph.text = "Dec 7, 2026"
            for p in ph.text_frame.paragraphs:
                for r in p.runs:
                    r.font.name = FONT_BODY
                    r.font.size = Pt(11)
                    apply_color(r.font.color, WHITE)
        elif idx == 12:
            ph.text = str(slide_num)
            for p in ph.text_frame.paragraphs:
                p.alignment = PP_ALIGN.RIGHT
                for r in p.runs:
                    r.font.name = FONT_BODY
                    r.font.size = Pt(11)
                    apply_color(r.font.color, WHITE)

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
            radius=0.30,
        )
        title_top = 0.56
        line_top = 1.14
        content_top = 1.32
    else:
        title_top = 0.42
        line_top = 1.08
        content_top = 1.24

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
    add_rect(slide, left=0.65, top=line_top, width=12.03, height=0.03, fill=GOLD, border=None)
    return slide, content_top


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


# ---------------------------------------------------------------------------
# Slide Builders — Slides 1 to 5 (100% Native Editable PPTX + High-Res PNG Icons)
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
                    apply_color(r.font.color, SOFT_CREAM)
        elif idx == 12:
            ph.text = "1"
            for p in ph.text_frame.paragraphs:
                p.alignment = PP_ALIGN.RIGHT
                for r in p.runs:
                    r.font.name = FONT_BODY
                    r.font.size = Pt(11)
                    apply_color(r.font.color, SOFT_CREAM)

    add_label_shape(
        slide, 0.80, 1.35, 4.70, 0.40,
        text="RESPONSIBLE USE OF AI IN RESEARCH  •  PART 2 OF 3",
        fill=DARK_GARNET, text_color=GOLD, font_size=11, border=GOLD, border_pt=1.0, rounded=True, radius=0.22,
    )
    add_textbox(
        slide, 0.80, 2.00, 11.40, 1.75,
        text="Process of Research &\nAI-Integrated Methods",
        font_name=FONT_HEAD, font_size=44, bold=True, color=WHITE, line_spacing=1.08,
    )
    add_rect(slide, 0.80, 3.92, 2.40, 0.06, fill=GOLD, border=None)
    add_textbox(
        slide, 0.80, 4.24, 5.50, 0.40,
        text="Mike  •  10-Minute Overview",
        font_name=FONT_HEAD, font_size=16, bold=True, color=GOLD,
    )

    pill_y = 5.48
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
            border=GOLD if active else PILL_MUTED_BORDER, border_pt=1.5 if active else 1.0,
            rounded=True, radius=0.18,
        )
    for ax in (4.12, 8.51):
        arr = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(ax), Inches(pill_y + 0.17), Inches(0.32), Inches(0.24))
        arr.fill.solid()
        apply_color(arr.fill.fore_color, GOLD)
        set_shape_border(arr, None)
        disable_shadow(arr)


def build_slide_2(prs: Presentation) -> None:
    """Slide 2: Document AI Like Any Research Instrument (100% Native Editable)."""
    slide, top = setup_visual_slide(
        prs,
        title="Document AI Like Any Research Instrument",
        slide_num=2,
    )

    panel_top = top + 0.14
    panel_h = 3.92
    panel_w = 5.42
    left_x = 0.65
    right_x = 0.65 + 6.61  # 7.26 -> right edge 12.68

    body_top = add_panel_with_header(
        slide, left_x, panel_top, panel_w, panel_h,
        title="STANDARD RESEARCH METHODS",
        header_fill=SLATE,
        body_fill=LIGHT_BG,
        border=BORDER,
        header_h=0.54,
        title_size=11.5,
        badge_text="Already routine",
        badge_fill=MID_SLATE,
        badge_text_color=WHITE,
        badge_border=BORDER_SLATE,
        badge_w=1.34,
    )
    add_panel_with_header(
        slide, right_x, panel_top, panel_w, panel_h,
        title="AI-INTEGRATED METHODS",
        header_fill=GARNET,
        body_fill=LIGHT_BG,
        border=BORDER_GARNET,
        border_pt=1.2,
        header_h=0.54,
        title_size=11.5,
        badge_text="Log in real time",
        badge_fill=GOLD,
        badge_text_color=DARK_GARNET,
        badge_w=1.38,
    )

    left_rows = [
        ("Equipment / Software", "Name & version", "sliders_slate"),
        ("Protocol / Rubric", "Steps & parameters", "clipboard_slate"),
        ("Quality Control", "Calibration & checks", "shield_check_slate"),
        ("Research Notebook", "Dated working log", "notebook_slate"),
    ]
    right_rows = [
        ("AI Model & Date", "Tool + snapshot", GARNET, "calendar_tag_white"),
        ("Role & Prompts", "Scope + key prompts", DARK_GOLD, "prompt_bubble_white"),
        ("Human Check", "Verified & edited", TEAL, "check_white"),
        ("Saved Trail", "Log, docs, or Git", SLATE, "folder_trail_white"),
    ]

    row_h = 0.68
    row_gap = 0.12
    row_start_y = body_top + 0.15

    for i in range(4):
        ry = row_start_y + i * (row_h + row_gap)
        cy = ry + row_h / 2

        # Left sub-card
        ltitle, lsub, licon = left_rows[i]
        add_rect(slide, left_x + 0.18, ry, panel_w - 0.36, row_h, fill=WHITE, border=BORDER, border_pt=1.0, rounded=True, radius=0.14)
        add_rect(slide, left_x + 0.18, ry + 0.04, 0.08, row_h - 0.08, fill=SLATE, border=None)
        add_circle_icon(
            slide, left_x + 0.62, cy, 0.23, licon,
            fill=LIGHT_SLATE, border=BORDER_SLATE, border_pt=1.0, icon_scale=1.18,
        )
        add_textbox(slide, left_x + 0.98, ry + 0.08, 4.10, 0.28, text=ltitle, font_name=FONT_HEAD, font_size=12.2, bold=True, color=INK, valign=MSO_ANCHOR.MIDDLE)
        add_textbox(slide, left_x + 0.98, ry + 0.36, 4.10, 0.24, text=lsub, font_name=FONT_BODY, font_size=10.2, color=MUTED, valign=MSO_ANCHOR.MIDDLE)

        # Center Gold connector arrow (1-to-1 parity)
        add_connector_arrow(
            slide, left_x + panel_w + 0.14, cy, right_x - 0.14, cy,
            color=GOLD_ARROW, width_pt=2.8, arrow_w="med", arrow_len="med",
        )

        # Right sub-card
        rtitle, rsub, rcol, ricon = right_rows[i]
        add_rect(slide, right_x + 0.18, ry, panel_w - 0.36, row_h, fill=WHITE, border=BORDER, border_pt=1.0, rounded=True, radius=0.14)
        add_rect(slide, right_x + 0.18, ry + 0.04, 0.09, row_h - 0.08, fill=rcol, border=None)
        add_circle_icon(
            slide, right_x + 0.62, cy, 0.23, ricon,
            fill=rcol, border=None, icon_scale=1.18 if ricon != "check_white" else 1.05,
        )
        add_textbox(slide, right_x + 0.98, ry + 0.08, 4.10, 0.28, text=rtitle, font_name=FONT_HEAD, font_size=12.2, bold=True, color=INK, valign=MSO_ANCHOR.MIDDLE)
        add_textbox(slide, right_x + 0.98, ry + 0.36, 4.10, 0.24, text=rsub, font_name=FONT_BODY, font_size=10.2, color=MUTED, valign=MSO_ANCHOR.MIDDLE)

    # Bottom Strip: 4 Real-World "Don't wait for:" Triggers
    strip_y = panel_top + panel_h + 0.20
    strip_h = 0.88
    strip_cy = strip_y + strip_h / 2
    add_rect(slide, 0.65, strip_y, 12.03, strip_h, fill=LIGHT_GARNET, border=BORDER_GARNET, border_pt=1.2, rounded=True, radius=0.16)

    add_label_shape(
        slide, 0.82, strip_cy - 0.28, 1.94, 0.56,
        text="Don't wait for:",
        fill=GARNET, text_color=WHITE, font_size=11.5, rounded=True, radius=0.18,
    )

    triggers = [
        ("Journal Disclosure", "doc_form_garnet"),
        ("Model Drift", "model_drift_garnet"),
        ("Team Handoff", "team_people_garnet"),
        ("Peer Review", "magnifier_garnet"),
    ]
    chip_x0 = 2.94
    chip_gap = 0.18
    chip_w = 2.25
    chip_h = 0.60
    for idx, (tlbl, ticon) in enumerate(triggers):
        cx0 = chip_x0 + idx * (chip_w + chip_gap)
        add_rect(slide, cx0, strip_cy - chip_h / 2, chip_w, chip_h, fill=WHITE, border=BORDER_GARNET, border_pt=1.0, rounded=True, radius=0.16)
        add_circle_icon(
            slide, cx0 + 0.33, strip_cy, 0.20, ticon,
            fill=LIGHT_GARNET, border=BORDER_GARNET, border_pt=0.9, icon_scale=1.18,
        )
        add_textbox(
            slide, cx0 + 0.60, strip_cy - 0.18, chip_w - 0.66, 0.36,
            text=tlbl, font_name=FONT_HEAD, font_size=10.6, bold=True, color=INK, valign=MSO_ANCHOR.MIDDLE, margin_lr=0.02,
        )


def build_slide_3(prs: Presentation) -> None:
    """Slide 3: Track at Milestones, Not Keystrokes (Noisy Chats -> 4 Clean Checkpoints)."""
    slide, top = setup_visual_slide(
        prs,
        title="Track at Milestones, Not Keystrokes",
        slide_num=3,
    )

    # --- BAND 1: MESSY DAY-TO-DAY ITERATION (SKIP) ---
    b1_y = top + 0.12
    b1_h = 1.56
    add_rect(
        slide, 0.65, b1_y, 12.03, b1_h,
        fill=LIGHT_BG, border=BORDER, border_pt=1.1, rounded=True, radius=0.08, dash=MSO_LINE_DASH_STYLE.DASH,
    )

    # Left label column inside Band 1
    add_label_shape(
        slide, 0.86, b1_y + 0.20, 1.98, 0.30,
        text="DAY-TO-DAY CHATS", fill=LIGHT_SLATE, text_color=SLATE, border=BORDER_SLATE, border_pt=0.9,
        font_size=8.8, rounded=True, radius=0.30,
    )
    add_textbox(
        slide, 0.86, b1_y + 0.58, 2.26, 0.34,
        text="Messy iteration", font_name=FONT_HEAD, font_size=13.5, bold=True, color=SLATE, valign=MSO_ANCHOR.MIDDLE,
    )
    add_textbox(
        slide, 0.86, b1_y + 0.94, 2.26, 0.34,
        text="Skip — no log needed", font_size=10.5, italic=True, color=MUTED, valign=MSO_ANCHOR.MIDDLE,
    )
    add_connector_arrow(slide, 3.24, b1_y + 0.18, 3.24, b1_y + b1_h - 0.18, color=BORDER, width_pt=1.0, end_arrow=False, dash=MSO_LINE_DASH_STYLE.DASH)

    # Right noisy scattered chat pills (9 casual throwaway prompts across 2 staggered rows)
    row_a = [
        (3.46, 1.72, "brainstorm titles"),
        (5.34, 1.54, "fix R syntax"),
        (7.04, 1.88, "rephrase sentence"),
        (9.08, 1.66, "explain concept"),
        (10.90, 1.56, "try prompt v2"),
    ]
    row_b = [
        (3.84, 1.74, "test edge case"),
        (5.76, 1.88, "shorten abstract"),
        (7.82, 1.76, "format citation"),
        (9.76, 2.06, "quick sanity check"),
    ]
    for ry, items in [(b1_y + 0.24, row_a), (b1_y + 0.86, row_b)]:
        for px, pw, plbl in items:
            shp = add_rect(
                slide, px, ry, pw, 0.44,
                fill=WHITE, border=BORDER, border_pt=0.9, rounded=True, radius=0.45, dash=MSO_LINE_DASH_STYLE.DASH,
            )
            tf = shp.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            zero_margins(tf, lr=0.06, tb=0.02)
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            r = p.add_run()
            r.text = plbl
            r.font.name = FONT_BODY
            r.font.size = Pt(9.8)
            r.font.italic = True
            apply_color(r.font.color, MUTED)

    # --- TRANSITION: 4 DOWNWARD GOLD ARROWS + CENTER MICRO-PILL ---
    b2_y = b1_y + b1_h + 0.54
    cw = 2.82
    cgap = 0.25
    card_xs = [0.65 + i * (cw + cgap) for i in range(4)]
    for cx0 in card_xs:
        cx_mid = cx0 + cw / 2
        add_connector_arrow(
            slide, cx_mid, b1_y + b1_h + 0.05, cx_mid, b2_y - 0.06,
            color=GOLD_ARROW, width_pt=2.8, arrow_w="med", arrow_len="med",
        )

    add_label_shape(
        slide, 5.42, b1_y + b1_h + 0.11, 2.49, 0.30,
        text="SAVE ONLY CHECKPOINTS", fill=LIGHT_GOLD, text_color=DARK_GOLD, border=GOLD, border_pt=0.9,
        font_size=8.6, rounded=True, radius=0.35,
    )

    # --- BAND 2: 4 CLEAN SAVED MILESTONE CARDS (TOOL-AGNOSTIC) ---
    b2_h = 2.18
    milestones = [
        (GARNET, LIGHT_GARNET, "flag_white", "1. Scope & Plan", "Planned AI role", "Boundaries set"),
        (SLATE, LIGHT_SLATE, "funnel_white", "2. Data & Sources", "Cleaned or transcribed", "Sample audited"),
        (TEAL, LIGHT_TEAL, "barchart_white", "3. Analysis & Coding", "Final run or codebook", "Outputs verified"),
        (DARK_GOLD, LIGHT_GOLD, "pen_doc_white", "4. Final Draft & Share", "Pre/post-AI + Methods", "Author reviewed"),
    ]

    for (col, halo, icon_name, mtitle, msub, mcheck), cx0 in zip(milestones, card_xs):
        cx_mid = cx0 + cw / 2
        add_rect(slide, cx0, b2_y, cw, b2_h, fill=WHITE, border=BORDER, border_pt=1.1, rounded=True, radius=0.06)
        add_rect(slide, cx0 + 0.05, b2_y, cw - 0.10, 0.10, fill=col, border=None, rounded=False)
        add_circle_icon(
            slide, cx_mid, b2_y + 0.56, 0.32, icon_name,
            fill=col, border=WHITE, border_pt=2.0, icon_scale=1.10, halo_fill=halo,
        )
        add_textbox(
            slide, cx0 + 0.10, b2_y + 0.99, cw - 0.20, 0.30,
            text=mtitle, font_name=FONT_HEAD, font_size=12.2, bold=True, color=col, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
        )
        add_textbox(
            slide, cx0 + 0.10, b2_y + 1.29, cw - 0.20, 0.26,
            text=msub, font_size=10.0, color=MUTED, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
        )
        # Teal human verification pill
        pill_x = cx0 + 0.22
        pill_w = cw - 0.44
        pill_y = b2_y + 1.66
        pill_h = 0.36
        add_rect(slide, pill_x, pill_y, pill_w, pill_h, fill=LIGHT_TEAL, border=TEAL, border_pt=0.9, rounded=True, radius=0.36)
        add_circle_icon(slide, pill_x + 0.22, pill_y + pill_h / 2, 0.11, "check_white", fill=TEAL, icon_scale=1.08)
        add_textbox(
            slide, pill_x + 0.40, pill_y + 0.02, pill_w - 0.46, pill_h - 0.04,
            text=mcheck, font_name=FONT_HEAD, font_size=9.6, bold=True, color=TEAL, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE, margin_lr=0.02,
        )

    # --- BAND 3: SIMPLE LITMUS TEST STRIP ---
    b3_y = b2_y + b2_h + 0.20
    b3_h = 0.66
    add_rect(slide, 0.65, b3_y, 12.03, b3_h, fill=LIGHT_GOLD, border=GOLD, border_pt=1.2, rounded=True, radius=0.20)
    add_label_shape(
        slide, 0.80, b3_y + 0.11, 2.22, 0.44,
        text="Simple Litmus Test:", fill=GARNET, text_color=WHITE, font_size=10.8, rounded=True, radius=0.26,
    )
    add_textbox(
        slide, 3.18, b3_y + 0.06, 9.32, b3_h - 0.12,
        text="If it changed your data, analysis, or published wording — log a milestone. If not, move on.",
        font_name=FONT_HEAD, font_size=12.0, bold=True, color=INK, valign=MSO_ANCHOR.MIDDLE,
    )


def build_slide_4(prs: Presentation) -> None:
    """Slide 4: Everyday Tracking Tools (No Code Required) — 4 Native Editable UI Mockups."""
    slide, top = setup_visual_slide(
        prs,
        title="Everyday Tracking Tools (No Code Required)",
        slide_num=4,
    )

    w, h = 5.82, 2.40
    gap_x, gap_y = 0.39, 0.24
    x_left = 0.65
    x_right = x_left + w + gap_x
    y_top = top + 0.14
    y_bot = y_top + h + gap_y

    # --- Panel 1: Lightweight AI Use Log (Excel / Sheets) ---
    btop = add_panel_with_header(
        slide, x_left, y_top, w, h,
        title="1. Lightweight AI Use Log  (Excel / Sheets)",
        header_fill=GARNET, body_fill=WHITE, border=BORDER, header_h=0.38, title_size=10.5,
    )
    cols = [("Date", 0.90), ("Tool", 1.24), ("Role", 2.12), ("Verified", 1.20)]
    cx = x_left + 0.18
    hy = btop + 0.12
    for cname, cw in cols:
        add_label_shape(
            slide, cx, hy, cw - 0.06, 0.28,
            text=cname, fill=LIGHT_GARNET, text_color=GARNET, border=BORDER, border_pt=0.7,
            font_size=9.0, rounded=True, radius=0.14, pad_lr=0.02,
        )
        cx += cw

    log_rows = [
        ("Oct 12", "Claude", SLATE, "Drafted R plot"),
        ("Oct 18", "Gemini", GARNET, "OCR Spanish letter"),
        ("Oct 24", "GPT-5", TEAL, "Initial theme codes"),
    ]
    for r_i, (dt, tool, tcol, role) in enumerate(log_rows):
        ry = hy + 0.34 + r_i * 0.36
        bg = WHITE if r_i % 2 == 0 else LIGHT_BG
        add_rect(slide, x_left + 0.18, ry, w - 0.36, 0.32, fill=bg, border=SUBTLE_LINE, border_pt=0.7, rounded=True, radius=0.10)
        add_textbox(slide, x_left + 0.22, ry, 0.80, 0.32, text=dt, font_size=9.0, color=MUTED, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
        add_label_shape(slide, x_left + 1.14, ry + 0.05, 1.00, 0.22, text=tool, fill=tcol, text_color=WHITE, font_size=8.4, rounded=True, radius=0.35, pad_lr=0.02)
        add_textbox(slide, x_left + 2.30, ry, 2.15, 0.32, text=role, font_size=9.2, color=INK, valign=MSO_ANCHOR.MIDDLE)
        add_circle_icon(slide, x_left + 5.02, ry + 0.16, 0.10, "check_white", fill=TEAL, icon_scale=1.10)

    add_textbox(
        slide, x_left + 0.20, y_top + h - 0.30, w - 0.40, 0.24,
        text="Tip: Save PDF exports of key chats right beside the log",
        font_size=9.0, italic=True, color=MUTED, valign=MSO_ANCHOR.MIDDLE,
    )

    # --- Panel 2: Word & Google Docs (Track Changes + Versions) ---
    btop = add_panel_with_header(
        slide, x_right, y_top, w, h,
        title="2. Word & Google Docs  (Track Changes + Versions)",
        header_fill=DARK_GOLD, body_fill=WHITE, border=BORDER, header_h=0.38, title_size=10.5,
    )
    add_rect(slide, x_right + 0.18, btop + 0.14, 3.40, 1.74, fill=LIGHT_BG, border=BORDER, border_pt=0.9, rounded=True, radius=0.08)
    add_textbox(slide, x_right + 0.30, btop + 0.22, 3.16, 0.24, text="Manuscript_Draft.docx", font_name=FONT_HEAD, font_size=9.5, bold=True, color=INK)

    # Native rich-text paragraph with real red strikethrough + Teal underline
    tb_doc = add_textbox(slide, x_right + 0.30, btop + 0.50, 3.16, 0.88, margin_lr=0.02, margin_tb=0.02)
    tf = tb_doc.text_frame
    p1 = tf.paragraphs[0]
    p1.line_spacing = 1.25
    r1 = p1.add_run()
    r1.text = "Participants reported that"
    r1.font.name = FONT_BODY
    r1.font.size = Pt(9.4)
    apply_color(r1.font.color, INK)

    p2 = tf.add_paragraph()
    p2.line_spacing = 1.25
    r_del = p2.add_run()
    r_del.text = "AI-suggested phrasing"
    r_del.font.name = FONT_BODY
    r_del.font.size = Pt(9.4)
    apply_color(r_del.font.color, RED_INK)
    r_del.font._element.set("strike", "sngStrike")

    r_sp = p2.add_run()
    r_sp.text = "  "
    r_sp.font.size = Pt(9.4)

    r_ins = p2.add_run()
    r_ins.text = "verified wording"
    r_ins.font.name = FONT_HEAD
    r_ins.font.size = Pt(9.4)
    r_ins.font.bold = True
    r_ins.font.underline = True
    apply_color(r_ins.font.color, TEAL)

    p3 = tf.add_paragraph()
    p3.line_spacing = 1.25
    r3 = p3.add_run()
    r3.text = "reflected community needs."
    r3.font.name = FONT_BODY
    r3.font.size = Pt(9.4)
    apply_color(r3.font.color, INK)

    # Version history pills
    for vi, (vlbl, vbg, vfg) in enumerate([("v1_raw", WHITE, MUTED), ("v2_pre-AI", LIGHT_GOLD, DARK_GOLD), ("v3_reviewed ✓", LIGHT_TEAL, TEAL)]):
        add_label_shape(
            slide, x_right + 0.28 + vi * 1.08, btop + 1.50, 1.00, 0.26,
            text=vlbl, fill=vbg, text_color=vfg, border=BORDER, border_pt=0.8,
            font_size=8.0, rounded=True, radius=0.22, pad_lr=0.02,
        )

    # Author comment sticky + Gold connector
    add_connector_arrow(slide, x_right + 3.44, btop + 0.86, x_right + 3.74, btop + 0.86, color=GOLD, width_pt=1.6, arrow_w="sm", arrow_len="sm")
    add_rect(slide, x_right + 3.76, btop + 0.36, 1.88, 1.18, fill=LIGHT_GOLD, border=GOLD, border_pt=1.1, rounded=True, radius=0.10)
    add_textbox(slide, x_right + 3.88, btop + 0.44, 1.66, 0.24, text="Author Comment", font_name=FONT_HEAD, font_size=9.0, bold=True, color=DARK_GOLD)
    add_textbox(slide, x_right + 3.88, btop + 0.72, 1.66, 0.74, text="Edited AI copyedit\nback to original\nparticipant term.", font_size=8.8, color=INK, line_spacing=1.16)

    # --- Panel 3: Preregistration & Archival Repos ---
    btop = add_panel_with_header(
        slide, x_left, y_bot, w, h,
        title="3. Preregistration & Archival Repos",
        header_fill=TEAL, body_fill=WHITE, border=BORDER, header_h=0.38, title_size=10.5,
    )
    repos = [
        ("OSF Registries", "Timestamped AI preregistration", "LOCKED", GARNET, LIGHT_GARNET),
        ("FSU OneDrive / SharePoint", "Active files + version history", "ACTIVE", SLATE, LIGHT_SLATE),
        ("Zenodo / FSU DigiNole", "Frozen archive & citable DOI", "v1 → v2 • DOI", TEAL, LIGHT_TEAL),
    ]
    for idx, (fname, fdesc, badge, bcol, bbg) in enumerate(repos):
        iy = btop + 0.14 + idx * 0.52
        add_rect(slide, x_left + 0.18, iy, w - 0.36, 0.44, fill=LIGHT_BG if idx % 2 else WHITE, border=BORDER, border_pt=0.8, rounded=True, radius=0.14)
        add_circle(slide, x_left + 0.42, iy + 0.22, 0.10, fill=bcol, border=None)
        add_textbox(slide, x_left + 0.62, iy + 0.03, 3.35, 0.20, text=fname, font_name=FONT_HEAD, font_size=9.6, bold=True, color=INK, valign=MSO_ANCHOR.MIDDLE)
        add_textbox(slide, x_left + 0.62, iy + 0.22, 3.35, 0.19, text=fdesc, font_size=8.4, color=MUTED, valign=MSO_ANCHOR.MIDDLE)
        add_label_shape(
            slide, x_left + 4.12, iy + 0.09, 1.38, 0.26,
            text=badge, fill=bbg, text_color=bcol, border=bcol, border_pt=0.9,
            font_size=8.2, rounded=True, radius=0.28, pad_lr=0.02,
        )

    add_textbox(
        slide, x_left + 0.20, y_bot + h - 0.30, w - 0.40, 0.24,
        text="Note: OSF Projects sunset Nov 2026 — use Registries + Zenodo / DigiNole",
        font_name=FONT_HEAD, font_size=8.5, bold=True, color=TEAL, valign=MSO_ANCHOR.MIDDLE,
    )

    # --- Panel 4: Lab Notebooks & Qualitative Audit Trails ---
    btop = add_panel_with_header(
        slide, x_right, y_bot, w, h,
        title="4. Lab Notebooks & Qualitative Audit Trails",
        header_fill=SLATE, body_fill=WHITE, border=BORDER, header_h=0.38, title_size=10.5,
    )
    add_rect(slide, x_right + 0.18, btop + 0.14, 2.76, 1.74, fill=LIGHT_BG, border=BORDER, border_pt=0.9, rounded=True, radius=0.08)
    add_textbox(slide, x_right + 0.30, btop + 0.22, 2.50, 0.24, text="Transcript / Bench Note", font_name=FONT_HEAD, font_size=9.2, bold=True, color=SLATE)
    for li, lw_val in enumerate([2.36, 2.12, 2.42, 1.88, 2.22]):
        ly = btop + 0.58 + li * 0.24
        if li in (1, 2):
            add_rect(slide, x_right + 0.28, ly - 0.06, lw_val, 0.15, fill=HIGHLIGHT_YELLOW, border=None)
        add_rect(slide, x_right + 0.32, ly, lw_val - 0.10, 0.035, fill=INK if li in (1, 2) else MUTED, border=None, rounded=True, radius=0.5)

    # Analytic Memo sticky card
    add_rect(slide, x_right + 3.12, btop + 0.22, 2.52, 1.58, fill=LIGHT_SLATE, border=SLATE, border_pt=1.1, rounded=True, radius=0.10)
    add_textbox(slide, x_right + 3.26, btop + 0.30, 2.26, 0.26, text="Analytic Memo", font_name=FONT_HEAD, font_size=9.8, bold=True, color=SLATE)
    add_textbox(slide, x_right + 3.26, btop + 0.62, 2.26, 0.24, text="AI code:  'Social isolation'", font_size=9.0, color=MUTED)
    add_textbox(slide, x_right + 3.26, btop + 0.90, 2.26, 0.26, text="Human:  'Transport barrier'", font_name=FONT_HEAD, font_size=9.0, bold=True, color=GARNET)
    add_label_shape(
        slide, x_right + 3.26, btop + 1.32, 2.24, 0.34,
        text="Decision rationale saved ✓",
        fill=WHITE, text_color=TEAL, border=TEAL, border_pt=0.9,
        font_size=8.8, rounded=True, radius=0.22, pad_lr=0.04,
    )


def build_slide_5(prs: Presentation) -> None:
    """Slide 5: Agentic AI & Git (100% Native Editable)."""
    slide, top = setup_visual_slide(
        prs,
        title="When AI Edits Your Files Directly: Enter Git",
        slide_num=5,
    )

    panel_y = top + 0.14
    panel_h = 4.86

    # === LEFT PANEL: Chat (1->1) vs Agentic (1->Many) ===
    lx, lw = 0.65, 5.14
    ltop = add_panel_with_header(
        slide, lx, panel_y, lw, panel_h,
        title="Why Manual Logs Break with Agentic AI",
        header_fill=GARNET, body_fill=LIGHT_BG, border=BORDER, header_h=0.48, title_size=11.5,
    )

    # Top card: Chat AI
    c1y, c1h = ltop + 0.16, 1.42
    add_rect(slide, lx + 0.20, c1y, lw - 0.40, c1h, fill=WHITE, border=BORDER, border_pt=1.0, rounded=True, radius=0.09)
    add_textbox(slide, lx + 0.36, c1y + 0.10, 1.80, 0.28, text="Chat AI", font_name=FONT_HEAD, font_size=10.8, bold=True, color=SLATE, valign=MSO_ANCHOR.MIDDLE)
    add_label_shape(slide, lx + 3.16, c1y + 0.10, 1.62, 0.28, text="Manual log works ✓", fill=LIGHT_TEAL, text_color=TEAL, font_size=8.6, rounded=True, radius=0.28)

    chat_cy = c1y + 0.88
    add_label_shape(slide, lx + 0.48, chat_cy - 0.27, 1.12, 0.54, text="Chat", fill=LIGHT_SLATE, text_color=SLATE, border=SLATE, border_pt=1.2, font_size=10.2, rounded=True, radius=0.20)
    add_connector_arrow(slide, lx + 1.68, chat_cy, lx + 3.26, chat_cy, color=SLATE, width_pt=2.2, arrow_w="med", arrow_len="med")
    add_textbox(slide, lx + 1.82, chat_cy - 0.28, 1.30, 0.24, text="copy-paste", font_size=8.8, color=MUTED, align=PP_ALIGN.CENTER)
    add_icon(slide, "doc_page_slate", lx + 3.40, chat_cy - 0.28, width=0.56, height=0.56)
    add_textbox(slide, lx + 4.02, chat_cy - 0.16, 0.80, 0.32, text="1 Doc", font_name=FONT_HEAD, font_size=10.0, bold=True, color=INK, valign=MSO_ANCHOR.MIDDLE)

    # Bottom card: Agentic AI (1 -> 5 files)
    c2y = c1y + c1h + 0.18
    c2h = panel_y + panel_h - c2y - 0.18
    add_rect(slide, lx + 0.20, c2y, lw - 0.40, c2h, fill=LIGHT_GARNET, border=GARNET, border_pt=1.3, rounded=True, radius=0.07)
    add_textbox(slide, lx + 0.36, c2y + 0.10, 4.40, 0.28, text="Agentic AI  (Claude Code, Replit, Cursor)", font_name=FONT_HEAD, font_size=10.4, bold=True, color=GARNET, valign=MSO_ANCHOR.MIDDLE)

    hub_cx, hub_cy = lx + 1.08, c2y + 1.18
    add_circle(slide, hub_cx, hub_cy, 0.44, fill=GARNET, border=WHITE, border_pt=2.2)
    add_textbox(slide, hub_cx - 0.38, hub_cy - 0.30, 0.76, 0.60, text="AI\nAgent", font_name=FONT_HEAD, font_size=10.0, bold=True, color=WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

    files = ["clean.py", "model.R", "fig1.png", "data.csv", "notes.md"]
    for fi, fn in enumerate(files):
        fy = c2y + 0.56 + fi * 0.36
        add_connector_arrow(slide, hub_cx + 0.46, hub_cy, lx + 3.04, fy, color=GARNET, width_pt=1.6, arrow_w="sm", arrow_len="sm")
        add_label_shape(
            slide, lx + 3.10, fy - 0.14, 1.66, 0.28,
            text=fn, fill=WHITE, text_color=INK, border=GARNET, border_pt=0.9,
            font_size=9.0, rounded=True, radius=0.22,
        )

    add_label_shape(
        slide, lx + 0.36, c2y + c2h - 0.40, 2.16, 0.28,
        text="Manual logs fall behind !", fill=SOFT_RED, text_color=RED_INK, border=BORDER_RED, border_pt=0.9,
        font_size=8.6, rounded=True, radius=0.28,
    )

    # === RIGHT PANEL: Git Branch Rail + Red/Green Diff ===
    rx, rw = 6.06, 6.62
    rtop = add_panel_with_header(
        slide, rx, panel_y, rw, panel_h,
        title='Git: "Track Changes" for an Entire Project Folder',
        header_fill=SLATE, body_fill=LIGHT_SLATE, border=BORDER, header_h=0.48, title_size=11.5,
    )

    # Top card: Snapshots & Sandboxes
    b1y, b1h = rtop + 0.16, 1.72
    add_rect(slide, rx + 0.20, b1y, rw - 0.40, b1h, fill=WHITE, border=BORDER, border_pt=1.0, rounded=True, radius=0.08)
    add_textbox(slide, rx + 0.36, b1y + 0.08, 5.80, 0.26, text="Snapshots (Commits)  &  Sandboxes (Branches)", font_name=FONT_HEAD, font_size=10.2, bold=True, color=SLATE, valign=MSO_ANCHOR.MIDDLE)

    ym = b1y + 0.72
    yb = b1y + 1.28
    # Main branch rail
    add_connector_arrow(slide, rx + 0.68, ym, rx + 5.92, ym, color=SLATE, width_pt=3.0, end_arrow=False)
    # Sandbox branch diverge -> flat -> merge
    add_connector_arrow(slide, rx + 1.56, ym + 0.06, rx + 2.60, yb, color=DARK_GOLD, width_pt=2.4, arrow_w="sm", arrow_len="sm")
    add_connector_arrow(slide, rx + 2.62, yb, rx + 4.46, yb, color=DARK_GOLD, width_pt=2.4, end_arrow=False)
    add_connector_arrow(slide, rx + 4.48, yb, rx + 5.34, ym + 0.12, color=TEAL, width_pt=2.4, arrow_w="sm", arrow_len="sm")

    # Nodes & Labels
    add_circle(slide, rx + 1.40, ym, 0.16, fill=SLATE, border=WHITE, border_pt=2.0)
    add_textbox(slide, rx + 0.75, ym - 0.40, 1.30, 0.24, text="1. Pre-AI", font_name=FONT_HEAD, font_size=9.2, bold=True, color=SLATE, align=PP_ALIGN.CENTER)

    add_circle(slide, rx + 3.54, yb, 0.16, fill=DARK_GOLD, border=WHITE, border_pt=2.0)
    add_textbox(slide, rx + 2.34, yb + 0.16, 2.40, 0.24, text="2. Agent Sandbox Edit", font_name=FONT_HEAD, font_size=9.2, bold=True, color=DARK_GOLD, align=PP_ALIGN.CENTER)

    add_circle_icon(slide, rx + 5.46, ym, 0.18, "check_white", fill=TEAL, border=WHITE, border_pt=1.5, icon_scale=1.05)
    add_textbox(slide, rx + 4.86, ym - 0.40, 1.20, 0.24, text="3. Verified", font_name=FONT_HEAD, font_size=9.2, bold=True, color=TEAL, align=PP_ALIGN.CENTER)

    # Middle card: Red/Green Diff Window
    dy, dh = b1y + b1h + 0.16, 1.56
    dtop = add_panel_with_header(
        slide, rx + 0.20, dy, rw - 0.40, dh,
        title="Redlines (Diff)  —  clean_data.py",
        header_fill=DARK_CODE_HDR, body_fill=WHITE, border=BORDER, header_h=0.36, title_size=9.8,
    )
    add_label_shape(
        slide, rx + 0.30, dtop + 0.10, rw - 0.60, 0.34,
        text='-  df = df[df["score"] > 0]              # original',
        fill=SOFT_RED, text_color=RED_INK, font_name=FONT_MONO, font_size=9.0, bold=False, align=PP_ALIGN.LEFT, pad_lr=0.12,
    )
    add_label_shape(
        slide, rx + 0.30, dtop + 0.50, rw - 0.60, 0.34,
        text='+  df = df[df["score"].between(1, 5)]    # AI edit ✓',
        fill=SOFT_GREEN, text_color=GREEN_INK, font_name=FONT_MONO, font_size=9.0, bold=False, align=PP_ALIGN.LEFT, pad_lr=0.12,
    )
    add_textbox(
        slide, rx + 0.34, dtop + 0.90, rw - 0.68, 0.24,
        text="Every line changed across every file — reviewed before accepting",
        font_size=8.6, italic=True, color=MUTED, valign=MSO_ANCHOR.MIDDLE,
    )

    # Bottom accessibility pill
    add_label_shape(
        slide, rx + 0.20, dy + dh + 0.16, rw - 0.40, 0.44,
        text="No command line needed:   GitHub Desktop   •   VS Code   •   GitHub → Zenodo (DOI)",
        fill=LIGHT_TEAL, text_color=TEAL, border=TEAL, border_pt=1.0,
        font_size=9.6, rounded=True, radius=0.28,
    )

    add_citation_bar(
        slide,
        "Literature tie-in: Bridgeford et al. (2026), PLOS Computational Biology — recommends Git commits as safety nets to review & revert AI coding edits.",
    )


# ---------------------------------------------------------------------------
# Slide Builders — Slides 6 to 10 (100% Native Editable PPTX + High-Res PNG Icons)
# ---------------------------------------------------------------------------

def build_slide_6(prs: Presentation) -> None:
    """Slide 6: Literature Spotlight — STEM (100% Native Editable)."""
    slide, top = setup_visual_slide(
        prs,
        title="STEM: Auditable AI Code & Prompt Repositories",
        slide_num=6,
        kicker="LITERATURE SPOTLIGHT  •  STEM",
    )

    py = top + 0.18
    ph = 4.46

    # LEFT: SharptonLab / PromptLab GitHub Repo UI
    lx, lw = 0.65, 5.76
    btop = add_panel_with_header(
        slide, lx, py, lw, ph,
        title="SharptonLab / PromptLab  (GitHub)",
        header_fill=SLATE, body_fill=WHITE, border=BORDER, header_h=0.40, title_size=10.8,
    )
    add_label_shape(
        slide, lx + 0.24, btop + 0.14, 1.38, 0.28,
        text="branch: main", fill=LIGHT_SLATE, text_color=SLATE, border=BORDER, border_pt=0.8,
        font_size=8.8, rounded=True, radius=0.22,
    )
    add_label_shape(
        slide, lx + lw - 2.18, btop + 0.14, 1.94, 0.28,
        text="24 prompts • 6 models", fill=LIGHT_TEAL, text_color=TEAL, border=TEAL, border_pt=0.8,
        font_size=8.8, rounded=True, radius=0.22,
    )

    tree = [
        ("code/  &  statistics/", "Failure-annotated task prompts", SLATE),
        ("documentation/", "AI disclosure & log templates", GARNET),
        ("tests/SUMMARY.md", "144-cell 6-model audit (94.4% pass)", TEAL),
        ("resubmission-evidence", "3-reviewer Git branch + Zenodo DOI", DARK_GOLD),
    ]
    for i, (path_txt, desc, col) in enumerate(tree):
        ty = btop + 0.58 + i * 0.84
        add_rect(slide, lx + 0.24, ty, lw - 0.48, 0.68, fill=LIGHT_BG if i % 2 else WHITE, border=BORDER, border_pt=0.9, rounded=True, radius=0.14)
        add_rect(slide, lx + 0.24, ty + 0.04, 0.09, 0.60, fill=col, border=None)
        add_textbox(slide, lx + 0.46, ty + 0.07, lw - 0.80, 0.28, text=path_txt, font_name=FONT_MONO, font_size=10.2, bold=True, color=col, valign=MSO_ANCHOR.MIDDLE)
        add_textbox(slide, lx + 0.46, ty + 0.36, lw - 0.80, 0.24, text=desc, font_size=9.4, color=MUTED, valign=MSO_ANCHOR.MIDDLE)

    # CENTER ARROW
    cy_mid = py + ph / 2
    add_textbox(slide, 6.46, cy_mid - 0.56, 0.90, 0.44, text="Audit &\nVerify", font_name=FONT_HEAD, font_size=9.8, bold=True, color=DARK_GOLD, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.BOTTOM)
    add_connector_arrow(slide, 6.54, cy_mid + 0.02, 7.28, cy_mid + 0.02, color=GOLD_ARROW, width_pt=3.4, arrow_w="med", arrow_len="med")

    # RIGHT: Scientific Validation Panel
    rx, rw = 7.42, 5.26
    rtop = add_panel_with_header(
        slide, rx, py, rw, ph,
        title="What Makes STEM AI Auditable",
        header_fill=TEAL, body_fill=WHITE, border=BORDER, header_h=0.52, title_size=11.8,
    )

    checks = [
        ("Tested Prompt & Log Library", "Sharpton et al. (2026) — PromptLab + Zenodo", GARNET),
        ("Git Commits as Safety Nets", "Bridgeford et al. (2026) — Revert bad AI edits", SLATE),
        ("Human-Authored Test Verification", "Catch silent logic bugs & 'paper tests'", TEAL),
    ]
    for i, (ct, cs, cc) in enumerate(checks):
        cy_row = rtop + 0.22 + i * 0.96
        add_rect(slide, rx + 0.22, cy_row, rw - 0.44, 0.80, fill=LIGHT_BG, border=BORDER, border_pt=0.8, rounded=True, radius=0.14)
        add_circle_icon(slide, rx + 0.58, cy_row + 0.40, 0.20, "check_white", fill=cc, icon_scale=1.05)
        add_textbox(slide, rx + 0.90, cy_row + 0.11, rw - 1.24, 0.28, text=ct, font_name=FONT_HEAD, font_size=11.0, bold=True, color=INK, valign=MSO_ANCHOR.MIDDLE)
        add_textbox(slide, rx + 0.90, cy_row + 0.42, rw - 1.24, 0.26, text=cs, font_size=9.4, color=MUTED, valign=MSO_ANCHOR.MIDDLE)

    # Validation Suite PASS bar
    vy = py + ph - 0.72
    add_rect(slide, rx + 0.22, vy, rw - 0.44, 0.52, fill=LIGHT_TEAL, border=TEAL, border_pt=1.0, rounded=True, radius=0.18)
    add_textbox(slide, rx + 0.36, vy, 1.44, 0.52, text="6-Model Panel:", font_name=FONT_HEAD, font_size=9.5, bold=True, color=TEAL, valign=MSO_ANCHOR.MIDDLE)
    add_rect(slide, rx + 1.84, vy + 0.14, 2.22, 0.24, fill=TEAL, border=None, rounded=True, radius=0.35)
    add_textbox(slide, rx + 4.14, vy, 0.86, 0.52, text="94.4% ✓", font_name=FONT_HEAD, font_size=9.6, bold=True, color=TEAL, valign=MSO_ANCHOR.MIDDLE)

    add_citation_bar(
        slide,
        "Sharpton, Davis II & Alexiev (2026), PLOS Comp Biol (DOI: 10.1371/journal.pcbi.1014776; github.com/SharptonLab/PromptLab)  •  Bridgeford et al. (2026), PLOS Comp Biol (DOI: 10.1371/journal.pcbi.1014428)",
    )


def build_slide_7(prs: Presentation) -> None:
    """Slide 7: Literature Spotlight — Humanities (100% Native Editable)."""
    slide, top = setup_visual_slide(
        prs,
        title="Humanities: Transparent Archival Transcription",
        slide_num=7,
        kicker="LITERATURE SPOTLIGHT  •  HUMANITIES",
    )

    # TOP SECTION: 4-Stage Visual Archival Transcription Workflow
    wf_y, wf_h = top + 0.16, 3.00
    add_rect(slide, 0.65, wf_y, 12.03, wf_h, fill=LIGHT_BG, border=BORDER, border_pt=1.1, rounded=True, radius=0.05)
    add_textbox(
        slide, 0.90, wf_y + 0.12, 11.40, 0.32,
        text="Archival Transcription Workflow  —  Humphries et al. (2025), Historical Methods",
        font_name=FONT_HEAD, font_size=11.5, bold=True, color=GARNET, valign=MSO_ANCHOR.MIDDLE,
    )

    box_w = 2.50
    gap = 0.50
    bx_list = [0.91 + i * (box_w + gap) for i in range(4)]
    by, bh = wf_y + 0.56, 2.22

    # Gold arrows between stages
    for i in range(3):
        add_connector_arrow(
            slide, bx_list[i] + box_w + 0.08, by + bh / 2, bx_list[i + 1] - 0.08, by + bh / 2,
            color=GOLD_ARROW, width_pt=3.0, arrow_w="med", arrow_len="med",
        )

    # Stage 1: Primary Scan
    x0 = bx_list[0]
    add_rect(slide, x0, by, box_w, bh, fill=WHITE, border=BORDER, border_pt=1.1, rounded=True, radius=0.08)
    add_rect(slide, x0 + 0.48, by + 0.24, 1.54, 1.24, fill=LIGHT_GOLD, border=GOLD, border_pt=1.2, rounded=True, radius=0.06)
    add_icon(slide, "manuscript_waves_gold", x0 + 0.62, by + 0.39, width=1.26, height=0.94)
    add_textbox(slide, x0 + 0.10, by + 1.58, box_w - 0.20, 0.28, text="1. Primary Scan", font_name=FONT_HEAD, font_size=11.0, bold=True, color=INK, align=PP_ALIGN.CENTER)
    add_textbox(slide, x0 + 0.10, by + 1.86, box_w - 0.20, 0.24, text="18th–19th c. manuscript", font_size=9.2, color=MUTED, align=PP_ALIGN.CENTER)

    # Stage 2: LLM Pass
    x1 = bx_list[1]
    add_rect(slide, x1, by, box_w, bh, fill=WHITE, border=GARNET, border_pt=1.2, rounded=True, radius=0.08)
    add_rect(slide, x1 + 0.22, by + 0.26, box_w - 0.44, 1.18, fill=LIGHT_GARNET, border=GARNET, border_pt=0.9, rounded=True, radius=0.10)
    add_textbox(slide, x1 + 0.26, by + 0.34, box_w - 0.52, 0.24, text="Verbatim Prompt", font_name=FONT_HEAD, font_size=9.6, bold=True, color=GARNET, align=PP_ALIGN.CENTER)
    add_textbox(slide, x1 + 0.26, by + 0.62, box_w - 0.52, 0.46, text='"Retain spelling, punctuation,\nline breaks & marginalia"', font_size=8.6, italic=True, color=INK, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    add_textbox(slide, x1 + 0.26, by + 1.12, box_w - 0.52, 0.24, text="API Version + temp=0.0", font_name=FONT_HEAD, font_size=8.4, bold=True, color=MUTED, align=PP_ALIGN.CENTER)
    add_textbox(slide, x1 + 0.10, by + 1.58, box_w - 0.20, 0.28, text="2. LLM Pass", font_name=FONT_HEAD, font_size=11.0, bold=True, color=GARNET, align=PP_ALIGN.CENTER)
    add_textbox(slide, x1 + 0.10, by + 1.86, box_w - 0.20, 0.24, text="Transcribe + cross-model fix", font_size=9.1, color=MUTED, align=PP_ALIGN.CENTER)

    # Stage 3: Scholar Audit
    x2 = bx_list[2]
    add_rect(slide, x2, by, box_w, bh, fill=WHITE, border=TEAL, border_pt=1.2, rounded=True, radius=0.08)
    add_rect(slide, x2 + 0.22, by + 0.26, box_w - 0.44, 1.18, fill=LIGHT_TEAL, border=TEAL, border_pt=0.9, rounded=True, radius=0.10)
    add_circle_icon(slide, x2 + 0.56, by + 0.58, 0.16, "check_white", fill=TEAL, icon_scale=1.05)
    add_textbox(slide, x2 + 0.78, by + 0.44, 1.42, 0.28, text="vs. Human Key", font_name=FONT_HEAD, font_size=9.4, bold=True, color=TEAL, valign=MSO_ANCHOR.MIDDLE)
    add_textbox(slide, x2 + 0.34, by + 0.80, box_w - 0.64, 0.54, text="• Strict vs. modified error\n• Private uncontaminated set", font_size=8.7, color=INK, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.18)
    add_textbox(slide, x2 + 0.10, by + 1.58, box_w - 0.20, 0.28, text="3. Scholar Audit", font_name=FONT_HEAD, font_size=11.0, bold=True, color=TEAL, align=PP_ALIGN.CENTER)
    add_textbox(slide, x2 + 0.10, by + 1.86, box_w - 0.20, 0.24, text="50 private pages × 10 runs", font_size=9.1, color=MUTED, align=PP_ALIGN.CENTER)

    # Stage 4: Transparent Record
    x3 = bx_list[3]
    add_rect(slide, x3, by, box_w, bh, fill=GARNET, border=GARNET, border_pt=1.2, rounded=True, radius=0.08)
    add_textbox(slide, x3 + 0.12, by + 0.24, box_w - 0.24, 0.42, text="1.8% CER", font_name=FONT_HEAD, font_size=19, bold=True, color=GOLD, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    add_textbox(slide, x3 + 0.12, by + 0.68, box_w - 0.24, 0.34, text="3.5% WER", font_name=FONT_HEAD, font_size=14.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    add_label_shape(
        slide, x3 + 0.22, by + 1.10, box_w - 0.44, 0.28,
        text="Modified (HTR + Claude) ✓", fill=DARK_GARNET, text_color=GOLD, border=GOLD, border_pt=0.8,
        font_size=8.1, rounded=True, radius=0.28, pad_lr=0.04,
    )
    add_textbox(slide, x3 + 0.10, by + 1.58, box_w - 0.20, 0.28, text="4. Transparent Record", font_name=FONT_HEAD, font_size=10.8, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_textbox(slide, x3 + 0.10, by + 1.86, box_w - 0.20, 0.24, text="Strict: 3.0% / 9.0% + AI note", font_size=8.9, color=LIGHT_GARNET, align=PP_ALIGN.CENTER)

    # BOTTOM SECTION: Ma, Zhang & Wisnicki (2025) Disclosure Gap
    gy, gh = wf_y + wf_h + 0.22, 1.32
    add_rect(slide, 0.65, gy, 12.03, gh, fill=WHITE, border=BORDER, border_pt=1.1, rounded=True, radius=0.10)
    add_rect(slide, 0.65, gy + 0.06, 0.11, gh - 0.12, fill=DARK_GOLD, border=None)
    add_textbox(
        slide, 0.96, gy + 0.12, 7.60, 0.28,
        text="The Humanities Disclosure Gap  —  Ma, Zhang & Wisnicki (2025) Survey (n = 99)",
        font_name=FONT_HEAD, font_size=10.8, bold=True, color=DARK_GOLD, valign=MSO_ANCHOR.MIDDLE,
    )

    # Progress bar 1: Say Disclosure Necessary (63%)
    add_textbox(slide, 0.96, gy + 0.50, 1.88, 0.26, text="Say Disclose (63%)", font_name=FONT_HEAD, font_size=9.4, bold=True, color=INK, valign=MSO_ANCHOR.MIDDLE)
    add_rect(slide, 2.88, gy + 0.52, 5.20, 0.22, fill=LIGHT_GARNET, border=None, rounded=True, radius=0.35)
    add_rect(slide, 2.88, gy + 0.52, 3.28, 0.22, fill=GARNET, border=None, rounded=True, radius=0.35)
    add_textbox(slide, 6.26, gy + 0.50, 1.90, 0.26, text="Endorse necessity", font_name=FONT_HEAD, font_size=8.6, bold=True, color=GARNET, valign=MSO_ANCHOR.MIDDLE)

    # Progress bar 2: Have Actually Disclosed (28%)
    add_textbox(slide, 0.96, gy + 0.88, 1.88, 0.26, text="Have Disclosed (28%)", font_name=FONT_HEAD, font_size=9.4, bold=True, color=INK, valign=MSO_ANCHOR.MIDDLE)
    add_rect(slide, 2.88, gy + 0.90, 5.20, 0.22, fill=LIGHT_SLATE, border=None, rounded=True, radius=0.35)
    add_rect(slide, 2.88, gy + 0.90, 1.46, 0.22, fill=SLATE, border=None, rounded=True, radius=0.35)
    add_textbox(slide, 4.44, gy + 0.88, 2.20, 0.26, text="Actually disclosed in practice", font_name=FONT_HEAD, font_size=8.6, bold=True, color=SLATE, valign=MSO_ANCHOR.MIDDLE)

    # Right Fix Badge
    add_rect(slide, 8.80, gy + 0.20, 3.64, 0.92, fill=LIGHT_TEAL, border=TEAL, border_pt=1.1, rounded=True, radius=0.14)
    add_textbox(slide, 8.92, gy + 0.28, 3.40, 0.26, text="90% Want Real Substance", font_name=FONT_HEAD, font_size=10.2, bold=True, color=TEAL, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    add_textbox(slide, 8.92, gy + 0.56, 3.40, 0.48, text="Brief (54%) or detailed (36%)\nnotes — not just Yes/No", font_size=9.2, color=INK, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

    add_citation_bar(
        slide,
        "Humphries, Leddy, Downton et al. (2025), Historical Methods 58(3):175–193 (DOI: 10.1080/01615440.2025.2500309)  •  Ma, Zhang & Wisnicki (2025), arXiv:2507.03216",
    )


def build_slide_8(prs: Presentation) -> None:
    """Slide 8: Literature Spotlight — Social Sciences (100% Native Editable)."""
    slide, top = setup_visual_slide(
        prs,
        title="Social Sciences: Human–LLM Qualitative Coding",
        slide_num=8,
        kicker="LITERATURE SPOTLIGHT  •  SOCIAL SCIENCES",
    )

    py, ph = top + 0.18, 4.46

    # LEFT PANEL: Hybrid Qualitative Coding Workflow
    lx, lw = 0.65, 5.86
    ltop = add_panel_with_header(
        slide, lx, py, lw, ph,
        title="Hybrid Qualitative Coding Workflow",
        header_fill=TEAL, body_fill=LIGHT_BG, border=BORDER, header_h=0.52, title_size=11.8,
    )

    # Text Corpus box
    add_rect(slide, lx + 0.24, ltop + 1.18, 1.38, 1.34, fill=WHITE, border=SLATE, border_pt=1.2, rounded=True, radius=0.10)
    add_icon(slide, "doc_page_slate", lx + 0.64, ltop + 1.34, width=0.58, height=0.58)
    add_textbox(slide, lx + 0.30, ltop + 1.98, 1.26, 0.44, text="Text\nCorpus", font_name=FONT_HEAD, font_size=9.8, bold=True, color=SLATE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

    # Split arrows
    add_connector_arrow(slide, lx + 1.66, ltop + 1.66, lx + 2.18, ltop + 0.96, color=GARNET, width_pt=2.2, arrow_w="sm", arrow_len="sm")
    add_connector_arrow(slide, lx + 1.66, ltop + 2.04, lx + 2.18, ltop + 2.74, color=SLATE, width_pt=2.2, arrow_w="sm", arrow_len="sm")

    # Top lane: Human Coders
    add_rect(slide, lx + 2.22, ltop + 0.44, 2.10, 1.00, fill=LIGHT_GARNET, border=GARNET, border_pt=1.2, rounded=True, radius=0.12)
    add_textbox(slide, lx + 2.30, ltop + 0.56, 1.94, 0.28, text="Human Coders", font_name=FONT_HEAD, font_size=10.5, bold=True, color=GARNET, align=PP_ALIGN.CENTER)
    add_textbox(slide, lx + 2.30, ltop + 0.88, 1.94, 0.44, text="Gold-standard\ncodebook", font_size=9.0, color=INK, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

    # Bottom lane: LLMs Benchmarked
    add_rect(slide, lx + 2.22, ltop + 2.24, 2.10, 1.06, fill=LIGHT_SLATE, border=SLATE, border_pt=1.2, rounded=True, radius=0.12)
    add_textbox(slide, lx + 2.28, ltop + 2.34, 1.98, 0.28, text="LLMs Benchmarked", font_name=FONT_HEAD, font_size=10.2, bold=True, color=SLATE, align=PP_ALIGN.CENTER)
    add_textbox(slide, lx + 2.28, ltop + 2.68, 1.98, 0.50, text="GPT-4 • Llama 3/3.1 • Gemma 2\n(Ollama local + prompts)", font_size=8.3, color=INK, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

    # Converge arrows to ICR Audit
    add_connector_arrow(slide, lx + 4.36, ltop + 0.96, lx + 4.74, ltop + 1.62, color=GARNET, width_pt=2.2, arrow_w="sm", arrow_len="sm")
    add_connector_arrow(slide, lx + 4.36, ltop + 2.74, lx + 4.74, ltop + 2.08, color=SLATE, width_pt=2.2, arrow_w="sm", arrow_len="sm")

    # ICR Audit badge
    add_rect(slide, lx + 4.78, ltop + 1.14, 0.94, 1.44, fill=TEAL, border=None, rounded=True, radius=0.16)
    add_circle_icon(slide, lx + 5.25, ltop + 1.56, 0.19, "check_teal", fill=WHITE, icon_scale=1.08)
    add_textbox(slide, lx + 4.82, ltop + 1.88, 0.86, 0.52, text="ICR\nAudit", font_name=FONT_HEAD, font_size=10.4, bold=True, color=WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

    # Bottom caption
    add_textbox(
        slide, lx + 0.24, py + ph - 0.36, lw - 0.48, 0.26,
        text="Human coders define categories & validate every model pass",
        font_size=9.2, italic=True, color=MUTED, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )

    # RIGHT PANEL: Native Editable Agreement Bar Chart + Open Replication Package
    rx, rw = 6.80, 5.88
    add_rect(slide, rx, py, rw, ph, fill=WHITE, border=BORDER, border_pt=1.2, rounded=True, radius=0.05)
    add_textbox(slide, rx + 0.24, py + 0.16, rw - 0.48, 0.30, text="Code-by-Code Agreement Check (Illustrative)", font_name=FONT_HEAD, font_size=11.0, bold=True, color=INK, valign=MSO_ANCHOR.MIDDLE)

    # Legend swatches
    legend_items = [
        (rx + 0.58, GARNET, "Human–Human"),
        (rx + 2.28, TEAL, "Human–LLM (pass)"),
        (rx + 4.18, ORANGE_FLAG, "Flagged"),
    ]
    for lx_s, lcol, llbl in legend_items:
        add_rect(slide, lx_s, py + 0.58, 0.20, 0.15, fill=lcol, border=None)
        add_textbox(slide, lx_s + 0.26, py + 0.52, 1.45, 0.26, text=llbl, font_size=8.8, color=MUTED, valign=MSO_ANCHOR.MIDDLE)

    # Native editable grouped bars + dashed target threshold
    base_y = py + 2.66
    max_h = 1.68
    thresh_y = base_y - 0.80 * max_h
    add_connector_arrow(slide, rx + 0.46, base_y, rx + rw - 0.28, base_y, color=BORDER, width_pt=1.2, end_arrow=False)
    add_connector_arrow(slide, rx + 0.46, thresh_y, rx + rw - 0.28, thresh_y, color=DARK_GOLD, width_pt=1.3, end_arrow=False, dash=MSO_LINE_DASH_STYLE.DASH)
    add_textbox(slide, rx + rw - 1.48, thresh_y - 0.24, 1.24, 0.22, text="Target threshold", font_name=FONT_HEAD, font_size=8.4, bold=True, color=DARK_GOLD, align=PP_ALIGN.RIGHT)

    bar_groups = [
        ("Theme A", 0.90, 0.87, TEAL, False),
        ("Theme B", 0.86, 0.83, TEAL, False),
        ("Theme C\n(nuanced)", 0.84, 0.57, ORANGE_FLAG, True),
    ]
    g_xs = [rx + 1.08, rx + 2.74, rx + 4.40]
    bw = 0.46
    for (glabel, h1, h2, c2, flagged), gx in zip(bar_groups, g_xs):
        b1h = h1 * max_h
        b2h = h2 * max_h
        add_rect(slide, gx - bw - 0.04, base_y - b1h, bw, b1h, fill=GARNET, border=None)
        add_rect(slide, gx + 0.04, base_y - b2h, bw, b2h, fill=c2, border=None)
        add_textbox(slide, gx - 0.68, base_y + 0.06, 1.36, 0.42, text=glabel, font_name=FONT_HEAD, font_size=9.2, bold=True, color=INK, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.TOP)
        if flagged:
            add_textbox(
                slide, gx - 0.08, base_y - b2h - 0.40, 0.92, 0.36,
                text="Human\nreview!", font_name=FONT_HEAD, font_size=8.6, bold=True, color=RED_INK, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.BOTTOM,
            )

    # Bottom Open Replication Package box
    opy = py + ph - 1.18
    add_rect(slide, rx + 0.22, opy, rw - 0.44, 0.98, fill=LIGHT_TEAL, border=TEAL, border_pt=1.1, rounded=True, radius=0.14)
    add_textbox(slide, rx + 0.38, opy + 0.10, rw - 0.76, 0.26, text="SocArXiv Preprint + Appendices:  osf.io/wg82k", font_name=FONT_HEAD, font_size=10.0, bold=True, color=TEAL, valign=MSO_ANCHOR.MIDDLE)
    pkg_pills = ["Codebook", "Prompts", "Agreement", "GitHub Code"]
    pw = 1.22
    pgap = 0.12
    px0 = rx + 0.38
    for pi, plbl in enumerate(pkg_pills):
        add_label_shape(
            slide, px0 + pi * (pw + pgap), opy + 0.46, pw, 0.36,
            text=plbl, fill=WHITE, text_color=SLATE, border=TEAL, border_pt=0.9,
            font_size=9.0, rounded=True, radius=0.22,
        )

    add_citation_bar(
        slide,
        "Than, Fan, Law, Nelson & McCall (2025), Sociological Methods & Research 54(3):849–888 (DOI: 10.1177/00491241251339188; SocArXiv Preprint: osf.io/wg82k)",
    )


def build_slide_9(prs: Presentation) -> None:
    """Slide 9: Four Visual Habits + Handoff to Mary (100% Native Editable)."""
    slide, top = setup_visual_slide(
        prs,
        title="Four Habits to Start Tomorrow",
        slide_num=9,
    )

    habits = [
        (GARNET, LIGHT_GARNET, "1. Decide Day 1", "Set boundaries early", "flag_white"),
        (SLATE, LIGHT_SLATE, "2. Match the Tool", "Docs / Cloud  or  Git", "branch_nodes_white"),
        (TEAL, LIGHT_TEAL, "3. Log Verification", "Human check > prompt", "shield_check_white"),
        (DARK_GOLD, LIGHT_GOLD, "4. Keep Trail Ready", "Easy disclosure later", "share_nodes_white"),
    ]

    cw = 2.81
    gap = 0.263
    cy_card = top + 0.18
    ch_card = 2.82
    for i, (col, halo, htitle, hsub, hicon) in enumerate(habits):
        cx = 0.65 + i * (cw + gap)
        add_rect(slide, cx, cy_card, cw, ch_card, fill=WHITE, border=BORDER, border_pt=1.1, rounded=True, radius=0.05)
        add_rect(slide, cx + 0.05, cy_card, cw - 0.10, 0.10, fill=col, border=None, rounded=False)
        add_circle_icon(
            slide, cx + cw / 2, cy_card + 1.02, 0.48, hicon,
            fill=col, border=WHITE, border_pt=2.2, icon_scale=1.08, halo_fill=halo,
        )
        add_textbox(
            slide, cx + 0.12, cy_card + 1.72, cw - 0.24, 0.34,
            text=htitle, font_name=FONT_HEAD, font_size=13.0, bold=True, color=col, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
        )
        add_textbox(
            slide, cx + 0.12, cy_card + 2.12, cw - 0.24, 0.32,
            text=hsub, font_size=10.8, color=MUTED, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
        )

    # Bottom Garnet Handoff Hero Banner (already native, now theme-bound)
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


def _draw_case1_mini(slide, x: float, y: float, w: float, h: float) -> None:
    """Native mini-diagram for Case 1: simulator.app dashboard + Replit box."""
    add_rect(slide, x, y, w, h, fill=LIGHT_SLATE, border=None, rounded=True, radius=0.12)
    # Mini browser window
    bx, by, bw, bh = x + 0.16, y + 0.18, 1.90, h - 0.36
    btop = add_panel_with_header(
        slide, bx, by, bw, bh,
        title="simulator.app", header_fill=SLATE, body_fill=WHITE, border=BORDER,
        header_h=0.28, title_size=8.4,
    )
    # Mini 4-bar chart inside browser (clear of header bar)
    bars = [(0.28, GARNET), (0.48, TEAL), (0.36, GARNET), (0.54, TEAL)]
    base_y = by + bh - 0.10
    for bi, (bar_h, bcol) in enumerate(bars):
        add_rect(slide, bx + 0.20 + bi * 0.40, base_y - bar_h, 0.24, bar_h, fill=bcol, border=None)
    # Replit box
    rx, ry, rw, rh = x + 2.22, y + 0.20, w - 2.38, h - 0.40
    add_rect(slide, rx, ry, rw, rh, fill=WHITE, border=SLATE, border_pt=1.0, rounded=True, radius=0.12)
    add_textbox(slide, rx + 0.04, ry + 0.08, rw - 0.08, 0.26, text="</> Replit", font_name=FONT_HEAD, font_size=9.2, bold=True, color=SLATE, align=PP_ALIGN.CENTER)
    add_textbox(slide, rx + 0.04, ry + 0.38, rw - 0.08, 0.46, text="Vibe-coded\nlogic?", font_size=8.6, color=GARNET, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)


def _draw_case2_mini(slide, x: float, y: float, w: float, h: float) -> None:
    """Native mini-diagram for Case 2: triage chat bubbles + v1->v2 drift badge."""
    add_rect(slide, x, y, w, h, fill=LIGHT_GARNET, border=None, rounded=True, radius=0.12)
    add_label_shape(
        slide, x + 0.18, y + 0.20, 1.62, 0.44,
        text="User triage query", fill=WHITE, text_color=INK, border=GARNET, border_pt=1.0,
        font_name=FONT_BODY, font_size=8.6, bold=False, rounded=True, radius=0.22,
    )
    add_label_shape(
        slide, x + 0.56, y + 0.74, 1.62, 0.44,
        text="Gemini referral", fill=GARNET, text_color=WHITE, border=None,
        font_size=8.6, rounded=True, radius=0.22,
    )
    rx, ry, rw, rh = x + 2.34, y + 0.20, w - 2.50, h - 0.40
    add_rect(slide, rx, ry, rw, rh, fill=WHITE, border=DARK_GOLD, border_pt=1.0, rounded=True, radius=0.12)
    add_textbox(slide, rx + 0.04, ry + 0.08, rw - 0.08, 0.26, text="v1 → v2?", font_name=FONT_HEAD, font_size=9.4, bold=True, color=DARK_GOLD, align=PP_ALIGN.CENTER)
    add_textbox(slide, rx + 0.04, ry + 0.38, rw - 0.08, 0.46, text="FSU +\nFDOH", font_name=FONT_HEAD, font_size=8.8, bold=True, color=GARNET, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)


def _draw_case3_mini(slide, x: float, y: float, w: float, h: float) -> None:
    """Native mini-diagram for Case 3: Claude Code branching to Scripts + Composite Cases."""
    add_rect(slide, x, y, w, h, fill=LIGHT_TEAL, border=None, rounded=True, radius=0.12)
    hub_cx, hub_cy = x + 0.68, y + h / 2
    add_circle(slide, hub_cx, hub_cy, 0.38, fill=TEAL, border=WHITE, border_pt=1.8)
    add_textbox(slide, hub_cx - 0.34, hub_cy - 0.26, 0.68, 0.52, text="Claude\nCode", font_name=FONT_HEAD, font_size=8.8, bold=True, color=WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    add_connector_arrow(slide, hub_cx + 0.40, hub_cy - 0.12, x + 1.66, y + 0.40, color=TEAL, width_pt=2.0, arrow_w="sm", arrow_len="sm")
    add_connector_arrow(slide, hub_cx + 0.40, hub_cy + 0.12, x + 1.66, y + h - 0.40, color=GARNET, width_pt=2.0, arrow_w="sm", arrow_len="sm")
    add_label_shape(
        slide, x + 1.72, y + 0.19, w - 1.90, 0.42,
        text="Analytics Scripts", fill=WHITE, text_color=TEAL, border=TEAL, border_pt=1.0,
        font_size=8.8, rounded=True, radius=0.18,
    )
    add_label_shape(
        slide, x + 1.72, y + h - 0.61, w - 1.90, 0.42,
        text="Composite Cases", fill=WHITE, text_color=GARNET, border=GARNET, border_pt=1.0,
        font_size=8.8, rounded=True, radius=0.18,
    )


def build_slide_10(prs: Presentation) -> None:
    """Slide 10: Afternoon Case Study Discussion (100% Native Editable — Zero Images)."""
    slide, top = setup_visual_slide(
        prs,
        title="Case Study Discussion: Process & Methods Lens",
        slide_num=10,
    )

    cases = [
        (
            "CASE 1: Job Outcomes",
            "Replit • Spencer Fdn • Elsevier / OUP",
            SLATE,
            _draw_case1_mini,
            [
                "How do you verify 'vibe-coded' simulation math?",
                "What Git / version trail backs a live public dashboard?",
            ],
        ),
        (
            "CASE 2: Triage Chatbot",
            "Gemini • FDOH • Springer / Sage",
            GARNET,
            _draw_case2_mini,
            [
                "How do you track prompt & silent model drift?",
                "Who approves & logs updates across FSU + FDOH?",
            ],
        ),
        (
            "CASE 3: Elderly QoL",
            "Claude Code • NIH/NIA • Mobility + Interviews",
            TEAL,
            _draw_case3_mini,
            [
                "How do Git diffs audit multi-file agentic edits?",
                "How do you separate real interviews from composite cases?",
            ],
        ),
    ]

    cw = 3.83
    gap = 0.27
    cy = top + 0.14
    ch = 5.26
    for idx, (ctitle, cmeta, accent, mini_fn, qs) in enumerate(cases):
        cx = 0.65 + idx * (cw + gap)
        add_rect(slide, cx, cy, cw, ch, fill=WHITE, border=BORDER, border_pt=1.0, rounded=False)
        add_label_shape(
            slide, cx, cy, cw, 0.54, text=ctitle, fill=accent, text_color=WHITE, font_size=15, align=PP_ALIGN.LEFT, pad_lr=0.16
        )
        # 100% Native mini visual header inside card
        mini_fn(slide, cx + 0.12, cy + 0.66, cw - 0.24, 1.38)
        # Tag line
        add_textbox(
            slide, cx + 0.14, cy + 2.12, cw - 0.28, 0.34,
            text=cmeta, font_name=FONT_HEAD, font_size=11.2, bold=True, color=accent, align=PP_ALIGN.CENTER,
        )
        add_rect(slide, cx + 0.20, cy + 2.50, cw - 0.40, 0.02, fill=BORDER, border=None)

        # Two crisp visual question tiles
        for qi, qtxt in enumerate(qs):
            qy = cy + 2.66 + qi * 1.18
            add_rect(slide, cx + 0.16, qy, cw - 0.32, 1.02, fill=LIGHT_BG, border=BORDER, border_pt=0.8, rounded=True, radius=0.08)
            add_rect(slide, cx + 0.16, qy, 0.09, 1.02, fill=accent, border=None)
            add_textbox(
                slide, cx + 0.34, qy + 0.08, cw - 0.58, 0.86,
                text=qtxt, font_name=FONT_HEAD, font_size=13.0, bold=True, color=INK, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.16,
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
    print(f"Successfully built fully editable {OUTPUT_PPTX} with {len(prs.slides)} slides (pure PNG icons, Google Slides compatible).")


if __name__ == "__main__":
    main()
