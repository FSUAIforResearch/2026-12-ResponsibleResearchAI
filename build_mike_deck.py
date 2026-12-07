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
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"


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


def spids_between(slide, start_idx: int, end_idx: int | None = None) -> list[int]:
    """Return OOXML shape IDs for all shapes added in slice [start_idx:end_idx]."""
    shapes = list(slide.shapes)
    return [shp.shape_id for shp in shapes[start_idx:end_idx]]


def add_appear_animations(slide, click_groups: Sequence[Sequence[int]]) -> None:
    """Attach canonical OOXML Instant Appear (<p:timing>) click groups to a slide.

    Uses standard ISO/IEC 29500 PresentationML presetID="1" (Appear) with
    nodeType="clickEffect" on the first shape of each click group and
    nodeType="withEffect" on all remaining shapes in the same group — the most
    reliable animation format across both Google Slides and Microsoft PowerPoint.
    """
    valid_groups = [list(g) for g in click_groups if g]
    if not valid_groups:
        return

    sld = slide._element
    existing = sld.find(f"{{{NS_P}}}timing")
    if existing is not None:
        sld.remove(existing)

    def _p(tag: str, parent=None, **attrib):
        el = etree.Element(f"{{{NS_P}}}{tag}", **attrib) if parent is None else etree.SubElement(parent, f"{{{NS_P}}}{tag}", **attrib)
        return el

    next_id = 1

    def _uid() -> str:
        nonlocal next_id
        val = str(next_id)
        next_id += 1
        return val

    timing = _p("timing")
    tn_lst = _p("tnLst", timing)
    root_par = _p("par", tn_lst)
    root_ctn = _p("cTn", root_par, id=_uid(), dur="indefinite", restart="never", nodeType="tmRoot")
    root_children = _p("childTnLst", root_ctn)

    seq = _p("seq", root_children, concurrent="1", nextAc="seek")
    seq_ctn = _p("cTn", seq, id=_uid(), dur="indefinite", nodeType="mainSeq")
    seq_children = _p("childTnLst", seq_ctn)

    for spids in valid_groups:
        click_par = _p("par", seq_children)
        click_ctn = _p("cTn", click_par, id=_uid(), fill="hold")
        st_outer = _p("stCondLst", click_ctn)
        _p("cond", st_outer, delay="indefinite")
        click_children = _p("childTnLst", click_ctn)

        inner_par = _p("par", click_children)
        inner_ctn = _p("cTn", inner_par, id=_uid(), fill="hold")
        st_inner = _p("stCondLst", inner_ctn)
        _p("cond", st_inner, delay="0")
        inner_children = _p("childTnLst", inner_ctn)

        for idx, spid in enumerate(spids):
            eff_par = _p("par", inner_children)
            eff_ctn = _p(
                "cTn",
                eff_par,
                id=_uid(),
                presetID="1",
                presetClass="entr",
                presetSubtype="0",
                fill="hold",
                grpId="0",
                nodeType="clickEffect" if idx == 0 else "withEffect",
            )
            st_eff = _p("stCondLst", eff_ctn)
            _p("cond", st_eff, delay="0")
            eff_children = _p("childTnLst", eff_ctn)

            set_el = _p("set", eff_children)
            cbhvr = _p("cBhvr", set_el)
            set_ctn = _p("cTn", cbhvr, id=_uid(), dur="1", fill="hold")
            st_set = _p("stCondLst", set_ctn)
            _p("cond", st_set, delay="0")
            tgt_el = _p("tgtEl", cbhvr)
            _p("spTgt", tgt_el, spid=str(spid))
            attr_lst = _p("attrNameLst", cbhvr)
            attr_name = _p("attrName", attr_lst)
            attr_name.text = "style.visibility"
            to_el = _p("to", set_el)
            _p("strVal", to_el, val="visible")

    prev_lst = _p("prevCondLst", seq)
    prev_cond = _p("cond", prev_lst, evt="onPrev", delay="0")
    _p("sldTgt", _p("tgtEl", prev_cond))

    next_lst = _p("nextCondLst", seq)
    next_cond = _p("cond", next_lst, evt="onNext", delay="0")
    _p("sldTgt", _p("tgtEl", next_cond))

    # Insert <p:timing> strictly before <p:extLst> per ISO/IEC 29500 <p:sld> child order
    ext_lst = sld.find(f"{{{NS_P}}}extLst")
    if ext_lst is not None:
        sld.insert(list(sld).index(ext_lst), timing)
    else:
        sld.append(timing)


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

def build_section_cover_slide(
    prs: Presentation,
    part_num: int,
    title: str,
    office: str,
    slide_num: int,
) -> None:
    """Reusable dark-Garnet FSU SECTION_HEADER cover slide for Parts 1–3."""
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
            ph.text = str(slide_num)
            for p in ph.text_frame.paragraphs:
                p.alignment = PP_ALIGN.RIGHT
                for r in p.runs:
                    r.font.name = FONT_BODY
                    r.font.size = Pt(11)
                    apply_color(r.font.color, SOFT_CREAM)

    add_label_shape(
        slide, 0.80, 1.35, 4.70, 0.40,
        text=f"RESPONSIBLE USE OF AI IN RESEARCH  •  PART {part_num} OF 3",
        fill=DARK_GARNET, text_color=GOLD, font_size=11, border=GOLD, border_pt=1.0, rounded=True, radius=0.22,
    )
    add_textbox(
        slide, 0.80, 2.00, 11.40, 1.75,
        text=title,
        font_name=FONT_HEAD, font_size=44, bold=True, color=WHITE, line_spacing=1.08,
    )
    add_rect(slide, 0.80, 3.92, 2.40, 0.06, fill=GOLD, border=None)
    add_textbox(
        slide, 0.80, 4.24, 7.50, 0.40,
        text=f"{office}  •  10-Minute Overview",
        font_name=FONT_HEAD, font_size=16, bold=True, color=GOLD,
    )

    pill_y = 5.48
    pill_specs = [
        (1, 0.80, 2.85, "1. Inputs (ITS)"),
        (2, 4.11, 5.05, "2. Process & Methods (AI for Research)"),
        (3, 9.62, 2.83, "3. Outputs (RISE)"),
    ]
    for p_idx, px, pw, label in pill_specs:
        active = p_idx == part_num
        add_label_shape(
            slide, px, pill_y, pw, 0.58,
            text=label,
            fill=GOLD if active else DARK_GARNET,
            text_color=DARK_GARNET if active else SOFT_CREAM,
            font_size=13.2, font_name=FONT_HEAD if active else FONT_BODY, bold=active,
            border=GOLD if active else PILL_MUTED_BORDER, border_pt=1.5 if active else 1.0,
            rounded=True, radius=0.18,
        )
    for ax in (3.72, 9.23):
        arr = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(ax), Inches(pill_y + 0.17), Inches(0.32), Inches(0.24))
        arr.fill.solid()
        apply_color(arr.fill.fore_color, GOLD)
        set_shape_border(arr, None)
        disable_shadow(arr)


def build_cover_its(prs: Presentation, slide_num: int = 1) -> None:
    """Part 1 of 3 Section Cover — ITS."""
    build_section_cover_slide(
        prs,
        part_num=1,
        title="Inputs of Research &\nData Security",
        office="ITS",
        slide_num=slide_num,
    )


def build_cover_ai_for_research(prs: Presentation, slide_num: int = 2) -> None:
    """Part 2 of 3 Section Cover — AI for Research."""
    build_section_cover_slide(
        prs,
        part_num=2,
        title="Process of Research &\nAI-Integrated Methods",
        office="AI for Research",
        slide_num=slide_num,
    )


def build_cover_rise(prs: Presentation, slide_num: int = 11) -> None:
    """Part 3 of 3 Section Cover — RISE."""
    build_section_cover_slide(
        prs,
        part_num=3,
        title="Outputs of Research &\nResearch Misconduct",
        office="RISE",
        slide_num=slide_num,
    )


def build_cover_case_studies(prs: Presentation, slide_num: int = 12) -> None:
    """Afternoon Session Section Cover — Case Study Discussions."""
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
            ph.text = str(slide_num)
            for p in ph.text_frame.paragraphs:
                p.alignment = PP_ALIGN.RIGHT
                for r in p.runs:
                    r.font.name = FONT_BODY
                    r.font.size = Pt(11)
                    apply_color(r.font.color, SOFT_CREAM)

    add_label_shape(
        slide, 0.80, 1.35, 5.10, 0.40,
        text="RESPONSIBLE USE OF AI IN RESEARCH  •  AFTERNOON SESSION",
        fill=DARK_GARNET, text_color=GOLD, font_size=11, border=GOLD, border_pt=1.0, rounded=True, radius=0.22,
    )
    add_textbox(
        slide, 0.80, 2.00, 11.40, 1.75,
        text="Case Study\nDiscussions",
        font_name=FONT_HEAD, font_size=44, bold=True, color=WHITE, line_spacing=1.08,
    )
    add_rect(slide, 0.80, 3.92, 2.40, 0.06, fill=GOLD, border=None)
    add_textbox(
        slide, 0.80, 4.24, 9.20, 0.40,
        text="Think – Pair – Share  •  ITS, AI for Research & RISE",
        font_name=FONT_HEAD, font_size=16, bold=True, color=GOLD,
    )

    pill_y = 5.48
    case_pills = [
        "Case 1: Job Outcomes Simulator",
        "Case 2: Mental Health Chatbot",
        "Case 3: Elderly Mobility Study",
    ]
    pw = 3.70
    pgap = 0.275
    for idx, label in enumerate(case_pills):
        px = 0.80 + idx * (pw + pgap)
        add_label_shape(
            slide, px, pill_y, pw, 0.58,
            text=label,
            fill=GOLD, text_color=DARK_GARNET,
            font_size=13.2, font_name=FONT_HEAD, bold=True,
            border=GOLD, border_pt=1.5, rounded=True, radius=0.18,
        )


def build_slide_2(prs: Presentation, slide_num: int = 3) -> None:
    """Slide 3: Document AI Like Any Research Instrument (100% Native Editable)."""
    slide, top = setup_visual_slide(
        prs,
        title="Document AI Like Any Research Instrument",
        slide_num=slide_num,
    )

    panel_top = top + 0.14
    panel_h = 3.92
    panel_w = 5.42
    left_x = 0.65
    right_x = 0.65 + 6.61  # 7.26 -> right edge 12.68

    # Left panel + 4 standard rows (visible immediately on slide entry)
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
        ltitle, lsub, licon = left_rows[i]
        add_rect(slide, left_x + 0.18, ry, panel_w - 0.36, row_h, fill=WHITE, border=BORDER, border_pt=1.0, rounded=True, radius=0.14)
        add_rect(slide, left_x + 0.18, ry + 0.04, 0.08, row_h - 0.08, fill=SLATE, border=None)
        add_circle_icon(
            slide, left_x + 0.62, cy, 0.23, licon,
            fill=LIGHT_SLATE, border=BORDER_SLATE, border_pt=1.0, icon_scale=1.18,
        )
        add_textbox(slide, left_x + 0.98, ry + 0.08, 4.10, 0.28, text=ltitle, font_name=FONT_HEAD, font_size=12.2, bold=True, color=INK, valign=MSO_ANCHOR.MIDDLE)
        add_textbox(slide, left_x + 0.98, ry + 0.36, 4.10, 0.24, text=lsub, font_name=FONT_BODY, font_size=10.2, color=MUTED, valign=MSO_ANCHOR.MIDDLE)

    # CLICK 1: Right AI-Integrated Methods panel + Gold arrows + 4 AI rows
    m_click1 = len(slide.shapes)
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
    for i in range(4):
        ry = row_start_y + i * (row_h + row_gap)
        cy = ry + row_h / 2
        add_connector_arrow(
            slide, left_x + panel_w + 0.14, cy, right_x - 0.14, cy,
            color=GOLD_ARROW, width_pt=2.8, arrow_w="med", arrow_len="med",
        )
        rtitle, rsub, rcol, ricon = right_rows[i]
        add_rect(slide, right_x + 0.18, ry, panel_w - 0.36, row_h, fill=WHITE, border=BORDER, border_pt=1.0, rounded=True, radius=0.14)
        add_rect(slide, right_x + 0.18, ry + 0.04, 0.09, row_h - 0.08, fill=rcol, border=None)
        add_circle_icon(
            slide, right_x + 0.62, cy, 0.23, ricon,
            fill=rcol, border=None, icon_scale=1.18 if ricon != "check_white" else 1.05,
        )
        add_textbox(slide, right_x + 0.98, ry + 0.08, 4.10, 0.28, text=rtitle, font_name=FONT_HEAD, font_size=12.2, bold=True, color=INK, valign=MSO_ANCHOR.MIDDLE)
        add_textbox(slide, right_x + 0.98, ry + 0.36, 4.10, 0.24, text=rsub, font_name=FONT_BODY, font_size=10.2, color=MUTED, valign=MSO_ANCHOR.MIDDLE)

    # CLICK 2: Bottom Strip — 4 Real-World "Don't wait for:" Triggers
    m_click2 = len(slide.shapes)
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

    add_appear_animations(slide, [spids_between(slide, m_click1, m_click2), spids_between(slide, m_click2)])


def build_slide_3(prs: Presentation, slide_num: int = 4) -> None:
    """Slide 4: Track at Milestones, Not Keystrokes (Minimal 2-Zone Layout)."""
    slide, top = setup_visual_slide(
        prs,
        title="Track at Milestones, Not Keystrokes",
        slide_num=slide_num,
    )

    # --- ZONE 1: QUIET 1-LINE "SKIP THE MESSY CHATS" STRIP ---
    s1_y = top + 0.24
    s1_h = 0.56
    add_rect(
        slide, 1.35, s1_y, 10.63, s1_h,
        fill=LIGHT_BG, border=SUBTLE_LINE, border_pt=0.9, rounded=True, radius=0.28,
    )
    tb_skip = add_textbox(slide, 1.55, s1_y + 0.04, 10.23, s1_h - 0.08, valign=MSO_ANCHOR.MIDDLE)
    p_skip = tb_skip.text_frame.paragraphs[0]
    p_skip.alignment = PP_ALIGN.CENTER
    r_lead = p_skip.add_run()
    r_lead.text = "Skip the messy chats:   "
    r_lead.font.name = FONT_HEAD
    r_lead.font.size = Pt(12.4)
    r_lead.font.bold = True
    apply_color(r_lead.font.color, SLATE)

    r_ex = p_skip.add_run()
    r_ex.text = "brainstorming   •   prompt tweaks   •   debugging"
    r_ex.font.name = FONT_BODY
    r_ex.font.size = Pt(12.2)
    r_ex.font.italic = True
    apply_color(r_ex.font.color, MUTED)

    # --- CLICK 1: OPEN HORIZONTAL 1 -> 2 -> 3 -> 4 MILESTONE TIMELINE ---
    m_click1 = len(slide.shapes)
    add_textbox(
        slide, 0.65, 2.40, 12.03, 0.28,
        text="LOG ONLY THE MILESTONES AI TOUCHED",
        font_name=FONT_HEAD, font_size=10.2, bold=True, color=DARK_GOLD, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )

    cw = 2.70
    cgap = 0.41
    card_xs = [0.65 + i * (cw + cgap) for i in range(4)]
    icon_cy = 3.60
    icon_r = 0.46

    milestones = [
        (GARNET, LIGHT_GARNET, "flag_white", "1. Scope & Plan", "AI role & limits"),
        (SLATE, LIGHT_SLATE, "funnel_white", "2. Data & Sources", "Raw vs. AI-processed\n+ accuracy check"),
        (TEAL, LIGHT_TEAL, "barchart_white", "3. Analysis & Coding", "Final code/codebook\n+ verification"),
        (DARK_GOLD, LIGHT_GOLD, "pen_doc_white", "4. Final Draft & Share", "Pre/post-AI copy\n+ Methods note"),
    ]

    for idx, ((col, halo, icon_name, mtitle, msave), cx0) in enumerate(zip(milestones, card_xs)):
        cx_mid = cx0 + cw / 2
        if idx < 3:
            next_mid = card_xs[idx + 1] + cw / 2
            add_connector_arrow(
                slide, cx_mid + 0.72, icon_cy, next_mid - 0.72, icon_cy,
                color=GOLD_ARROW, width_pt=2.8, arrow_w="med", arrow_len="med",
            )

        add_circle_icon(
            slide, cx_mid, icon_cy, icon_r, icon_name,
            fill=col, border=WHITE, border_pt=2.4, icon_scale=1.08, halo_fill=halo,
        )
        add_textbox(
            slide, cx0, 4.32, cw, 0.38,
            text=mtitle, font_name=FONT_HEAD, font_size=14.8, bold=True, color=col, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
        )
        add_rect(slide, cx_mid - 0.28, 4.78, 0.56, 0.04, fill=col, border=None)
        add_textbox(
            slide, cx0 + 0.06, 4.92, cw - 0.12, 0.66,
            text=msave, font_name=FONT_BODY, font_size=12.4, color=INK, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.TOP, line_spacing=1.22,
        )

    # --- CLICK 2: SINGLE-LINE RULE OF THUMB ---
    m_click2 = len(slide.shapes)
    b3_y = 5.94
    b3_h = 0.66
    add_rect(slide, 0.65, b3_y, 12.03, b3_h, fill=LIGHT_GOLD, border=GOLD, border_pt=1.2, rounded=True, radius=0.22)
    add_label_shape(
        slide, 0.82, b3_y + 0.11, 1.88, 0.44,
        text="Rule of Thumb:", fill=GARNET, text_color=WHITE, font_size=11.0, rounded=True, radius=0.26,
    )
    add_textbox(
        slide, 2.86, b3_y + 0.06, 9.64, b3_h - 0.12,
        text="If AI shaped your methods, data, analysis, or published text — log it once.",
        font_name=FONT_HEAD, font_size=12.4, bold=True, color=INK, valign=MSO_ANCHOR.MIDDLE,
    )

    add_appear_animations(slide, [spids_between(slide, m_click1, m_click2), spids_between(slide, m_click2)])


def build_slide_4(prs: Presentation, slide_num: int = 5) -> None:
    """Slide 5: Everyday Tracking Tools (No Code Required) — 3 Clean, Low-Density Columns."""
    slide, top = setup_visual_slide(
        prs,
        title="Everyday Tracking Tools (No Code Required)",
        slide_num=slide_num,
    )

    cw = 3.81
    gap = 0.30
    cy = top + 0.30
    ch = 4.90
    col_xs = [0.65 + i * (cw + gap) for i in range(3)]
    pad = 0.20
    iw = cw - 2 * pad  # 3.41 in inner content width

    # =========================================================================
    # COLUMN 1: LOG IT (Clean A-D Spreadsheet — 2 Real Rows + 1 Blank Row)
    # =========================================================================
    x1 = col_xs[0]
    b1 = add_panel_with_header(
        slide, x1, cy, cw, ch,
        title="Log It", header_fill=GARNET, body_fill=WHITE, border=BORDER, header_h=0.52, title_size=14.5,
    )
    add_textbox(
        slide, x1 + pad, b1 + 0.18, iw, 0.28,
        text="Excel  •  Google Sheets",
        font_name=FONT_HEAD, font_size=11.6, bold=True, color=GARNET, valign=MSO_ANCHOR.MIDDLE,
    )

    gx = x1 + pad
    gy = b1 + 0.66
    col_defs = [("A", "Date", 0.56), ("B", "Tool", 0.68), ("C", "Role", 1.21), ("D", "Check", 0.96)]
    ltr_h = 0.26
    hdr_h = 0.38
    row_h = 0.72

    cx_cur = gx
    for ltr, cname, cwid in col_defs:
        add_label_shape(
            slide, cx_cur, gy, cwid, ltr_h,
            text=ltr, fill=LIGHT_BG, text_color=MUTED, border=BORDER, border_pt=0.7,
            font_name=FONT_BODY, font_size=8.4, bold=True, rounded=False, pad_lr=0.01,
        )
        add_label_shape(
            slide, cx_cur, gy + ltr_h, cwid, hdr_h,
            text=cname, fill=LIGHT_GARNET, text_color=GARNET, border=BORDER, border_pt=0.7,
            font_name=FONT_HEAD, font_size=9.5, bold=True, rounded=False, pad_lr=0.02,
        )
        cx_cur += cwid

    sheet_rows = [
        ("Oct 12", "Claude", "R scatter plot", "Ran tests"),
        ("Oct 18", "Gemini", "OCR letters", "Audited 20%"),
        ("Oct 24", "GPT-5", "Theme codes", "Human ICR"),
    ]
    for r_idx, row_vals in enumerate(sheet_rows):
        ry = gy + ltr_h + hdr_h + r_idx * row_h
        row_bg = WHITE if r_idx % 2 == 0 else LIGHT_BG
        cx_cur = gx
        for c_idx, ((_, _, cwid), val) in enumerate(zip(col_defs, row_vals)):
            cell_color = MUTED if c_idx == 0 else (TEAL if c_idx == 3 else INK)
            cell_bold = c_idx in (1, 3)
            cell_align = PP_ALIGN.CENTER if c_idx in (0, 1) else PP_ALIGN.LEFT
            add_label_shape(
                slide, cx_cur, ry, cwid, row_h,
                text=val, fill=row_bg, text_color=cell_color, border=BORDER, border_pt=0.7,
                font_name=FONT_HEAD if cell_bold else FONT_BODY,
                font_size=9.4 if c_idx == 0 else 9.6,
                bold=cell_bold, align=cell_align, rounded=False, pad_lr=0.05,
            )
            cx_cur += cwid

    add_textbox(
        slide, x1 + pad, b1 + 3.68, iw, 0.36,
        text="One row per milestone — nothing more.",
        font_size=10.6, italic=True, color=MUTED, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )

    # =========================================================================
    # CLICK 1 — COLUMN 2: SAVE NAMED VERSIONS (Word / Google Docs)
    # =========================================================================
    m_click1 = len(slide.shapes)
    x2 = col_xs[1]
    b2 = add_panel_with_header(
        slide, x2, cy, cw, ch,
        title="Save Named Versions", header_fill=DARK_GOLD, body_fill=WHITE, border=BORDER, header_h=0.52, title_size=14.5,
    )
    add_textbox(
        slide, x2 + pad, b2 + 0.18, iw, 0.28,
        text="Word  •  Google Docs",
        font_name=FONT_HEAD, font_size=11.6, bold=True, color=DARK_GOLD, valign=MSO_ANCHOR.MIDDLE,
    )

    named_files = [
        ("Draft_v1_pre-AI.docx", SLATE),
        ("Draft_v2_AI-edit.docx", DARK_GOLD),
        ("Draft_v3_reviewed.docx", TEAL),
    ]
    for f_idx, (fname, fcol) in enumerate(named_files):
        fy = b2 + 0.66 + f_idx * 0.62
        fh = 0.50
        add_rect(slide, x2 + pad, fy, iw, fh, fill=WHITE if f_idx != 1 else LIGHT_BG, border=BORDER, border_pt=0.9, rounded=True, radius=0.12)
        add_rect(slide, x2 + pad, fy + 0.08, 0.07, fh - 0.16, fill=fcol, border=None)
        add_textbox(
            slide, x2 + pad + 0.18, fy + 0.04, iw - 0.28, fh - 0.08,
            text=fname, font_name=FONT_MONO, font_size=11.0, bold=True, color=INK, valign=MSO_ANCHOR.MIDDLE,
        )

    # Clean, focused Track Changes card
    doc_y = b2 + 2.66
    doc_h = 1.44
    add_rect(slide, x2 + pad, doc_y, iw, doc_h, fill=LIGHT_BG, border=BORDER, border_pt=0.9, rounded=True, radius=0.10)
    add_textbox(
        slide, x2 + pad + 0.18, doc_y + 0.12, iw - 0.36, 0.28,
        text="Track Changes + Comments", font_name=FONT_HEAD, font_size=10.8, bold=True, color=DARK_GOLD,
    )
    tb_doc = add_textbox(slide, x2 + pad + 0.18, doc_y + 0.48, iw - 0.36, 0.84, margin_lr=0.02, margin_tb=0.02)
    tf = tb_doc.text_frame
    p1 = tf.paragraphs[0]
    p1.line_spacing = 1.28
    r1 = p1.add_run()
    r1.text = "Participants reported "
    r1.font.name = FONT_BODY
    r1.font.size = Pt(11.4)
    apply_color(r1.font.color, INK)

    p2 = tf.add_paragraph()
    p2.line_spacing = 1.28
    r_del = p2.add_run()
    r_del.text = "AI phrasing"
    r_del.font.name = FONT_BODY
    r_del.font.size = Pt(11.4)
    apply_color(r_del.font.color, RED_INK)
    r_del.font._element.set("strike", "sngStrike")

    r_sp = p2.add_run()
    r_sp.text = "  "
    r_sp.font.size = Pt(11.4)

    r_ins = p2.add_run()
    r_ins.text = "verified wording."
    r_ins.font.name = FONT_HEAD
    r_ins.font.size = Pt(11.4)
    r_ins.font.bold = True
    r_ins.font.underline = True
    apply_color(r_ins.font.color, TEAL)

    # =========================================================================
    # CLICK 2 — COLUMN 3: PLAN, STORE & ARCHIVE (3 Crisp Lifecycle Cards)
    # =========================================================================
    m_click2 = len(slide.shapes)
    x3 = col_xs[2]
    b3 = add_panel_with_header(
        slide, x3, cy, cw, ch,
        title="Plan, Store & Archive", header_fill=TEAL, body_fill=WHITE, border=BORDER, header_h=0.52, title_size=14.5,
    )
    add_textbox(
        slide, x3 + pad, b3 + 0.18, iw, 0.28,
        text="OSF  •  OneDrive  •  Zenodo / DigiNole",
        font_name=FONT_HEAD, font_size=11.0, bold=True, color=TEAL, valign=MSO_ANCHOR.MIDDLE,
    )

    stages = [
        ("OSF Registries", "Timestamped AI plan", "PLAN", GARNET, LIGHT_GARNET),
        ("FSU OneDrive", "Auto version history", "ACTIVE", SLATE, LIGHT_SLATE),
        ("Zenodo / DigiNole", "Frozen citable outputs", "DOI", TEAL, LIGHT_TEAL),
    ]
    ah = 0.96
    agap = 0.28
    for idx, (aname, adesc, abadge, acol, abg) in enumerate(stages):
        ay = b3 + 0.66 + idx * (ah + agap)
        add_rect(slide, x3 + pad, ay, iw, ah, fill=WHITE if idx != 1 else LIGHT_BG, border=BORDER, border_pt=0.9, rounded=True, radius=0.10)
        add_rect(slide, x3 + pad, ay + 0.12, 0.07, ah - 0.24, fill=acol, border=None)
        add_textbox(
            slide, x3 + pad + 0.18, ay + 0.12, 2.24, 0.32,
            text=aname, font_name=FONT_HEAD, font_size=11.6, bold=True, color=INK, valign=MSO_ANCHOR.MIDDLE,
        )
        add_label_shape(
            slide, x3 + pad + 2.48, ay + 0.14, 0.80, 0.28,
            text=abadge, fill=abg, text_color=acol, border=acol, border_pt=0.8,
            font_size=8.8, rounded=True, radius=0.28, pad_lr=0.02,
        )
        add_textbox(
            slide, x3 + pad + 0.18, ay + 0.50, iw - 0.30, 0.34,
            text=adesc, font_size=10.8, color=MUTED, valign=MSO_ANCHOR.MIDDLE,
        )
        if idx < 2:
            mid_x = x3 + cw / 2
            add_connector_arrow(
                slide, mid_x, ay + ah + 0.04, mid_x, ay + ah + agap - 0.04,
                color=GOLD_ARROW, width_pt=2.0, arrow_w="sm", arrow_len="sm",
            )

    add_appear_animations(slide, [spids_between(slide, m_click1, m_click2), spids_between(slide, m_click2)])


def build_slide_5(prs: Presentation, slide_num: int = 6) -> None:
    """Slide 6: Agentic AI & Git (Clean, Legible Native Editable Layout)."""
    slide, top = setup_visual_slide(
        prs,
        title="When AI Edits Your Files Directly: Enter Git",
        slide_num=slide_num,
    )

    panel_y = top + 0.14
    panel_h = 4.86

    # === LEFT PANEL: Chat (1->1) vs Agentic (1->Many) ===
    lx, lw = 0.65, 5.14
    ltop = add_panel_with_header(
        slide, lx, panel_y, lw, panel_h,
        title="Why Manual Logs Break with Agentic AI",
        header_fill=GARNET, body_fill=LIGHT_BG, border=BORDER, header_h=0.50, title_size=12.4,
    )

    # Top card: Chat AI
    c1y, c1h = ltop + 0.16, 1.42
    add_rect(slide, lx + 0.20, c1y, lw - 0.40, c1h, fill=WHITE, border=BORDER, border_pt=1.0, rounded=True, radius=0.09)
    add_textbox(slide, lx + 0.36, c1y + 0.10, 1.80, 0.30, text="Chat AI", font_name=FONT_HEAD, font_size=11.6, bold=True, color=SLATE, valign=MSO_ANCHOR.MIDDLE)
    add_label_shape(slide, lx + 3.16, c1y + 0.10, 1.62, 0.30, text="Manual log works", fill=LIGHT_TEAL, text_color=TEAL, font_size=9.6, rounded=True, radius=0.28)

    chat_cy = c1y + 0.90
    add_label_shape(slide, lx + 0.48, chat_cy - 0.27, 1.12, 0.54, text="Chat", fill=LIGHT_SLATE, text_color=SLATE, border=SLATE, border_pt=1.2, font_size=10.8, rounded=True, radius=0.20)
    add_connector_arrow(slide, lx + 1.68, chat_cy, lx + 3.24, chat_cy, color=SLATE, width_pt=2.2, arrow_w="med", arrow_len="med")
    add_textbox(slide, lx + 1.80, chat_cy - 0.30, 1.32, 0.26, text="copy-paste", font_size=9.8, color=MUTED, align=PP_ALIGN.CENTER)
    add_icon(slide, "doc_page_slate", lx + 3.38, chat_cy - 0.28, width=0.56, height=0.56)
    add_textbox(slide, lx + 4.00, chat_cy - 0.16, 0.84, 0.32, text="1 Doc", font_name=FONT_HEAD, font_size=10.8, bold=True, color=INK, valign=MSO_ANCHOR.MIDDLE)

    # Bottom card: Agentic AI (1 -> 4 clean files)
    c2y = c1y + c1h + 0.16
    c2h = panel_y + panel_h - c2y - 0.16
    add_rect(slide, lx + 0.20, c2y, lw - 0.40, c2h, fill=LIGHT_GARNET, border=GARNET, border_pt=1.3, rounded=True, radius=0.07)
    add_textbox(slide, lx + 0.36, c2y + 0.10, 4.40, 0.30, text="Agentic AI  (Claude Code, Codex)", font_name=FONT_HEAD, font_size=11.4, bold=True, color=GARNET, valign=MSO_ANCHOR.MIDDLE)

    hub_cx, hub_cy = lx + 1.10, c2y + 1.24
    add_circle(slide, hub_cx, hub_cy, 0.46, fill=GARNET, border=WHITE, border_pt=2.2)
    add_textbox(slide, hub_cx - 0.40, hub_cy - 0.30, 0.80, 0.60, text="AI\nAgent", font_name=FONT_HEAD, font_size=10.8, bold=True, color=WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

    files = ["clean.py", "model.R", "data.csv", "notes.md"]
    for fi, fn in enumerate(files):
        fy = c2y + 0.66 + fi * 0.44
        add_connector_arrow(slide, hub_cx + 0.48, hub_cy, lx + 3.00, fy, color=GARNET, width_pt=1.7, arrow_w="sm", arrow_len="sm")
        add_label_shape(
            slide, lx + 3.06, fy - 0.17, 1.70, 0.34,
            text=fn, fill=WHITE, text_color=INK, border=GARNET, border_pt=0.9,
            font_name=FONT_MONO, font_size=10.2, rounded=True, radius=0.22,
        )

    add_label_shape(
        slide, lx + 0.36, c2y + c2h - 0.44, 2.22, 0.32,
        text="Manual logs fall behind", fill=SOFT_RED, text_color=RED_INK, border=BORDER_RED, border_pt=0.9,
        font_size=9.6, rounded=True, radius=0.28,
    )

    # === CLICK 1 — RIGHT PANEL: Git Branch Rail + Clean Diff + Citation ===
    m_click1 = len(slide.shapes)
    rx, rw = 6.06, 6.62
    rtop = add_panel_with_header(
        slide, rx, panel_y, rw, panel_h,
        title='Git: "Track Changes" for an Entire Project Folder',
        header_fill=SLATE, body_fill=LIGHT_SLATE, border=BORDER, header_h=0.50, title_size=12.4,
    )

    # Top card: Snapshots & Sandboxes
    b1y, b1h = rtop + 0.16, 1.72
    add_rect(slide, rx + 0.20, b1y, rw - 0.40, b1h, fill=WHITE, border=BORDER, border_pt=1.0, rounded=True, radius=0.08)
    add_textbox(slide, rx + 0.36, b1y + 0.08, 5.80, 0.28, text="Snapshots & Sandboxes", font_name=FONT_HEAD, font_size=11.0, bold=True, color=SLATE, valign=MSO_ANCHOR.MIDDLE)

    ym = b1y + 0.84
    yb = b1y + 1.32
    # Main branch rail
    add_connector_arrow(slide, rx + 0.68, ym, rx + 5.92, ym, color=SLATE, width_pt=3.0, end_arrow=False)
    # Sandbox branch diverge -> flat -> merge
    add_connector_arrow(slide, rx + 1.56, ym + 0.06, rx + 2.60, yb, color=DARK_GOLD, width_pt=2.4, arrow_w="sm", arrow_len="sm")
    add_connector_arrow(slide, rx + 2.62, yb, rx + 4.46, yb, color=DARK_GOLD, width_pt=2.4, end_arrow=False)
    add_connector_arrow(slide, rx + 4.48, yb, rx + 5.32, ym + 0.12, color=TEAL, width_pt=2.4, arrow_w="sm", arrow_len="sm")

    # Nodes & Labels (generous vertical clearance below title; no green checkmark)
    add_circle(slide, rx + 1.40, ym, 0.16, fill=SLATE, border=WHITE, border_pt=2.0)
    add_textbox(slide, rx + 0.72, ym - 0.42, 1.36, 0.24, text="1. Pre-AI", font_name=FONT_HEAD, font_size=10.0, bold=True, color=SLATE, align=PP_ALIGN.CENTER)

    add_circle(slide, rx + 3.54, yb, 0.16, fill=DARK_GOLD, border=WHITE, border_pt=2.0)
    add_textbox(slide, rx + 2.34, yb + 0.14, 2.40, 0.24, text="2. Sandbox Edit", font_name=FONT_HEAD, font_size=10.0, bold=True, color=DARK_GOLD, align=PP_ALIGN.CENTER)

    add_circle(slide, rx + 5.44, ym, 0.16, fill=TEAL, border=WHITE, border_pt=2.0)
    add_textbox(slide, rx + 4.56, ym - 0.42, 1.76, 0.24, text="3. Review & Merge", font_name=FONT_HEAD, font_size=10.0, bold=True, color=TEAL, align=PP_ALIGN.CENTER)

    # Middle card: Red/Green Diff Window (matching clean.py from Left Panel)
    dy, dh = b1y + b1h + 0.14, 1.60
    dtop = add_panel_with_header(
        slide, rx + 0.20, dy, rw - 0.40, dh,
        title="Diff  —  clean.py",
        header_fill=DARK_CODE_HDR, body_fill=WHITE, border=BORDER, header_h=0.38, title_size=10.6,
    )
    add_label_shape(
        slide, rx + 0.30, dtop + 0.10, rw - 0.60, 0.38,
        text='-  df = df[df["score"] > 0]',
        fill=SOFT_RED, text_color=RED_INK, font_name=FONT_MONO, font_size=10.4, bold=False, align=PP_ALIGN.LEFT, pad_lr=0.14,
    )
    add_label_shape(
        slide, rx + 0.30, dtop + 0.54, rw - 0.60, 0.38,
        text='+  df = df[df["score"].between(1, 5)]',
        fill=SOFT_GREEN, text_color=GREEN_INK, font_name=FONT_MONO, font_size=10.4, bold=False, align=PP_ALIGN.LEFT, pad_lr=0.14,
    )
    add_textbox(
        slide, rx + 0.34, dtop + 0.96, rw - 0.68, 0.24,
        text="Review every changed line across every file before accepting",
        font_size=9.6, italic=True, color=MUTED, valign=MSO_ANCHOR.MIDDLE,
    )

    # Bottom reassuring privacy + accessibility bar
    add_label_shape(
        slide, rx + 0.20, dy + dh + 0.14, rw - 0.40, 0.44,
        text="Local & private  —  no command line needed (GitHub Desktop, VS Code)",
        fill=LIGHT_TEAL, text_color=TEAL, border=TEAL, border_pt=1.0,
        font_size=10.0, rounded=True, radius=0.28,
    )

    add_citation_bar(
        slide,
        "Bridgeford et al. (2026), PLOS Comp Biol — use Git commits as safety nets to review & revert AI edits.",
    )

    add_appear_animations(slide, [spids_between(slide, m_click1)])


# ---------------------------------------------------------------------------
# Slide Builders — Slides 6 to 10 (100% Native Editable PPTX + High-Res PNG Icons)
# ---------------------------------------------------------------------------

def build_slide_6(prs: Presentation, slide_num: int = 7) -> None:
    """Slide 7: Literature Spotlight — STEM (Gougherty & Clipp 2024, Slide 8-style visual layout)."""
    slide, top = setup_visual_slide(
        prs,
        title="STEM: Auditing Ecological Data Extraction",
        slide_num=slide_num,
    )

    py, ph = top + 0.18, 4.46

    # === LEFT PANEL: Visual Branching Workflow (100 Reports -> Human vs LLM -> Field Audit) ===
    lx, lw = 0.65, 5.86
    ltop = add_panel_with_header(
        slide, lx, py, lw, ph,
        title="Ecological Data Extraction Workflow",
        header_fill=SLATE, body_fill=LIGHT_BG, border=BORDER, header_h=0.52, title_size=12.0,
    )

    # Input: 100 Disease Reports
    add_rect(slide, lx + 0.22, ltop + 1.12, 1.42, 1.44, fill=WHITE, border=SLATE, border_pt=1.2, rounded=True, radius=0.10)
    add_icon(slide, "doc_page_slate", lx + 0.64, ltop + 1.28, width=0.58, height=0.58)
    add_textbox(
        slide, lx + 0.28, ltop + 1.94, 1.30, 0.50,
        text="100 Disease\nReports", font_name=FONT_HEAD, font_size=10.2, bold=True, color=SLATE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )

    # Split arrows
    add_connector_arrow(slide, lx + 1.68, ltop + 1.64, lx + 2.18, ltop + 0.96, color=GARNET, width_pt=2.2, arrow_w="sm", arrow_len="sm")
    add_connector_arrow(slide, lx + 1.68, ltop + 2.04, lx + 2.18, ltop + 2.74, color=SLATE, width_pt=2.2, arrow_w="sm", arrow_len="sm")

    # Top lane: Human Reviewer (4.5 hrs)
    add_rect(slide, lx + 2.22, ltop + 0.40, 2.12, 1.08, fill=LIGHT_GARNET, border=GARNET, border_pt=1.2, rounded=True, radius=0.12)
    add_textbox(
        slide, lx + 2.28, ltop + 0.50, 2.00, 0.28,
        text="Human Reviewer", font_name=FONT_HEAD, font_size=10.8, bold=True, color=GARNET, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )
    add_textbox(
        slide, lx + 2.28, ltop + 0.80, 2.00, 0.28,
        text="4.5 hours", font_name=FONT_HEAD, font_size=10.4, bold=True, color=INK, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )
    add_textbox(
        slide, lx + 2.28, ltop + 1.08, 2.00, 0.26,
        text="Ground-truth baseline", font_size=9.0, color=MUTED, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )

    # Bottom lane: Scripted LLM (5 min, >50x faster)
    add_rect(slide, lx + 2.22, ltop + 2.18, 2.12, 1.14, fill=LIGHT_SLATE, border=SLATE, border_pt=1.2, rounded=True, radius=0.12)
    add_textbox(
        slide, lx + 2.28, ltop + 2.28, 2.00, 0.28,
        text="Scripted R API", font_name=FONT_HEAD, font_size=10.8, bold=True, color=SLATE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )
    add_textbox(
        slide, lx + 2.28, ltop + 2.58, 2.00, 0.28,
        text="5 min  (>50× faster)", font_name=FONT_HEAD, font_size=10.0, bold=True, color=INK, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )
    add_textbox(
        slide, lx + 2.28, ltop + 2.88, 2.00, 0.30,
        text="Published prompt • temp = 0", font_size=8.8, color=MUTED, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )

    # Converge arrows to Field Audit
    add_connector_arrow(slide, lx + 4.38, ltop + 0.96, lx + 4.74, ltop + 1.62, color=GARNET, width_pt=2.2, arrow_w="sm", arrow_len="sm")
    add_connector_arrow(slide, lx + 4.38, ltop + 2.74, lx + 4.74, ltop + 2.08, color=SLATE, width_pt=2.2, arrow_w="sm", arrow_len="sm")

    # Right Field Audit badge
    add_rect(slide, lx + 4.78, ltop + 1.14, 0.94, 1.44, fill=GARNET, border=None, rounded=True, radius=0.16)
    add_textbox(
        slide, lx + 4.82, ltop + 1.32, 0.86, 1.08,
        text="Field\nAudit", font_name=FONT_HEAD, font_size=11.4, bold=True, color=WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )

    # Bottom caption inside Left Panel
    add_textbox(
        slide, lx + 0.24, py + ph - 0.36, lw - 0.48, 0.26,
        text="Independent human review tests accuracy on every extracted field",
        font_size=9.4, italic=True, color=MUTED, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )

    add_citation_bar(
        slide,
        "Gougherty & Clipp (2024), npj Biodiversity 3:13 (DOI: 10.1038/s44185-024-00043-9)",
    )

    # === CLICK 1 — RIGHT PANEL: 3 Headline Accuracy Bars + Open Figshare Archive ===
    m_click1 = len(slide.shapes)
    rx, rw = 6.80, 5.88
    add_rect(slide, rx, py, rw, ph, fill=WHITE, border=BORDER, border_pt=1.2, rounded=True, radius=0.05)
    add_textbox(
        slide, rx + 0.24, py + 0.16, rw - 0.48, 0.32,
        text="Accuracy vs. Human Reviewer (3 Key Fields)",
        font_name=FONT_HEAD, font_size=11.4, bold=True, color=INK, valign=MSO_ANCHOR.MIDDLE,
    )

    # Clean 3-bar vertical chart with 90% reference line
    base_y = py + 2.48
    max_h = 1.62
    thresh_y = base_y - 0.90 * max_h
    add_connector_arrow(slide, rx + 0.44, base_y, rx + rw - 0.30, base_y, color=BORDER, width_pt=1.2, end_arrow=False)
    add_connector_arrow(slide, rx + 0.44, thresh_y, rx + rw - 0.30, thresh_y, color=DARK_GOLD, width_pt=1.2, end_arrow=False, dash=MSO_LINE_DASH_STYLE.DASH)
    add_textbox(
        slide, rx + rw - 1.38, thresh_y - 0.24, 1.12, 0.22,
        text="90% target", font_name=FONT_HEAD, font_size=8.6, bold=True, color=DARK_GOLD, align=PP_ALIGN.RIGHT,
    )

    bars = [
        ("Pathogen\nName", 0.981, "98.1%", TEAL, None),
        ("Map\nCoordinates", 0.340, "34.0%", ORANGE_FLAG, "Math errors"),
        ("Infection\nRate (%)", 0.238, "23.8%", RED_INK, '53 false "100%"'),
    ]
    bar_xs = [rx + 1.18, rx + 2.94, rx + 4.70]
    bw = 0.88
    for (blbl, val, vtxt, bcol, flag_txt), bx in zip(bars, bar_xs):
        bh = val * max_h
        add_rect(slide, bx - bw / 2, base_y - bh, bw, bh, fill=bcol, border=None, rounded=True, radius=0.08)
        # Percentage directly above bar
        pct_y = base_y - bh - (0.52 if flag_txt else 0.34)
        add_textbox(
            slide, bx - 0.68, pct_y, 1.36, 0.30,
            text=vtxt, font_name=FONT_HEAD, font_size=13.4, bold=True, color=bcol, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.BOTTOM,
        )
        if flag_txt:
            add_textbox(
                slide, bx - 0.78, base_y - bh - 0.26, 1.56, 0.24,
                text=flag_txt, font_name=FONT_HEAD, font_size=8.6, bold=True, color=bcol, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.BOTTOM,
            )
        add_textbox(
            slide, bx - 0.76, base_y + 0.08, 1.52, 0.44,
            text=blbl, font_name=FONT_HEAD, font_size=10.0, bold=True, color=INK, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.TOP,
        )

    # Bottom Open Figshare Archive Box (mirrors Slide 8 OSF Replication Package)
    opy = py + ph - 1.16
    add_rect(slide, rx + 0.22, opy, rw - 0.44, 0.96, fill=LIGHT_TEAL, border=TEAL, border_pt=1.1, rounded=True, radius=0.14)
    add_textbox(
        slide, rx + 0.38, opy + 0.10, rw - 0.76, 0.26,
        text="Open Figshare Archive:  10.6084/m9.figshare.24646302",
        font_name=FONT_HEAD, font_size=10.0, bold=True, color=TEAL, valign=MSO_ANCHOR.MIDDLE,
    )
    pkg_pills = ["Published Prompt", "R API Script", "100 Reports"]
    pw = 1.62
    pgap = 0.14
    px0 = rx + 0.38
    for pi, ptxt in enumerate(pkg_pills):
        add_label_shape(
            slide, px0 + pi * (pw + pgap), opy + 0.46, pw, 0.36,
            text=ptxt, fill=WHITE, text_color=TEAL, border=TEAL, border_pt=0.9,
            font_size=9.4, rounded=True, radius=0.22,
        )

    add_appear_animations(slide, [spids_between(slide, m_click1)])


def build_slide_7(prs: Presentation, slide_num: int = 8) -> None:
    """Slide 8: Literature Spotlight — Humanities (Humphries et al. 2025, matching Slides 6 & 8)."""
    slide, top = setup_visual_slide(
        prs,
        title="Humanities: Transparent Archival Transcription",
        slide_num=slide_num,
    )

    py, ph = top + 0.18, 4.46

    # === LEFT PANEL: Visual Branching Workflow (50 Archival Pages -> Human vs LLM -> Scholar Audit) ===
    lx, lw = 0.65, 5.86
    ltop = add_panel_with_header(
        slide, lx, py, lw, ph,
        title="Archival Transcription Workflow",
        header_fill=GARNET, body_fill=LIGHT_BG, border=BORDER, header_h=0.52, title_size=12.0,
    )

    # Input: 50 Archival Pages
    add_rect(slide, lx + 0.22, ltop + 1.12, 1.42, 1.44, fill=WHITE, border=GOLD, border_pt=1.3, rounded=True, radius=0.10)
    add_icon(slide, "manuscript_waves_gold", lx + 0.44, ltop + 1.28, width=0.98, height=0.72)
    add_textbox(
        slide, lx + 0.26, ltop + 2.02, 1.34, 0.44,
        text="50 Archival\nPages", font_name=FONT_HEAD, font_size=10.2, bold=True, color=DARK_GOLD, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )

    # Split arrows
    add_connector_arrow(slide, lx + 1.68, ltop + 1.64, lx + 2.18, ltop + 0.96, color=GARNET, width_pt=2.2, arrow_w="sm", arrow_len="sm")
    add_connector_arrow(slide, lx + 1.68, ltop + 2.04, lx + 2.18, ltop + 2.74, color=SLATE, width_pt=2.2, arrow_w="sm", arrow_len="sm")

    # Top lane: Human Proofed Key (Private uncontaminated set)
    add_rect(slide, lx + 2.22, ltop + 0.40, 2.12, 1.08, fill=LIGHT_GARNET, border=GARNET, border_pt=1.2, rounded=True, radius=0.12)
    add_textbox(
        slide, lx + 2.28, ltop + 0.50, 2.00, 0.28,
        text="Human Proofed Key", font_name=FONT_HEAD, font_size=10.6, bold=True, color=GARNET, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )
    add_textbox(
        slide, lx + 2.28, ltop + 0.80, 2.00, 0.28,
        text="18th–19th c. corpus", font_name=FONT_HEAD, font_size=10.0, bold=True, color=INK, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )
    add_textbox(
        slide, lx + 2.28, ltop + 1.08, 2.00, 0.26,
        text="Private uncontaminated set", font_size=8.8, color=MUTED, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )

    # Bottom lane: Handwriting OCR + LLM APIs
    add_rect(slide, lx + 2.22, ltop + 2.18, 2.12, 1.14, fill=LIGHT_SLATE, border=SLATE, border_pt=1.2, rounded=True, radius=0.12)
    add_textbox(
        slide, lx + 2.28, ltop + 2.28, 2.00, 0.28,
        text="Handwriting OCR + LLMs", font_name=FONT_HEAD, font_size=10.2, bold=True, color=SLATE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )
    add_textbox(
        slide, lx + 2.28, ltop + 2.58, 2.00, 0.28,
        text="50× faster  •  10 runs", font_name=FONT_HEAD, font_size=10.0, bold=True, color=INK, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )
    add_textbox(
        slide, lx + 2.28, ltop + 2.88, 2.00, 0.30,
        text="Published prompt • temp = 0", font_size=8.8, color=MUTED, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )

    # Converge arrows to Scholar Audit
    add_connector_arrow(slide, lx + 4.38, ltop + 0.96, lx + 4.74, ltop + 1.62, color=GARNET, width_pt=2.2, arrow_w="sm", arrow_len="sm")
    add_connector_arrow(slide, lx + 4.38, ltop + 2.74, lx + 4.74, ltop + 2.08, color=SLATE, width_pt=2.2, arrow_w="sm", arrow_len="sm")

    # Right Scholar Audit badge
    add_rect(slide, lx + 4.78, ltop + 1.14, 0.94, 1.44, fill=DARK_GOLD, border=None, rounded=True, radius=0.16)
    add_textbox(
        slide, lx + 4.82, ltop + 1.32, 0.86, 1.08,
        text="Scholar\nAudit", font_name=FONT_HEAD, font_size=11.4, bold=True, color=WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )

    # Bottom caption inside Left Panel
    add_textbox(
        slide, lx + 0.24, py + ph - 0.36, lw - 0.48, 0.26,
        text="Private test pages prevent LLM training-data contamination",
        font_size=9.4, italic=True, color=MUTED, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )

    add_citation_bar(
        slide,
        "Humphries, Leddy, Downton et al. (2025), Historical Methods 58(3):175–193 (DOI: 10.1080/01615440.2025.2500309)",
    )

    # === CLICK 1 — RIGHT PANEL: 3-Bar Word Error Rate Chart + Open GitHub Package ===
    m_click1 = len(slide.shapes)
    rx, rw = 6.80, 5.88
    add_rect(slide, rx, py, rw, ph, fill=WHITE, border=BORDER, border_pt=1.2, rounded=True, radius=0.05)
    add_textbox(
        slide, rx + 0.24, py + 0.16, rw - 0.48, 0.32,
        text="Modified Word Error Rate (Lower Is Better)",
        font_name=FONT_HEAD, font_size=11.4, bold=True, color=INK, valign=MSO_ANCHOR.MIDDLE,
    )

    # Clean 3-bar descending staircase (verified Humphries et al. 2025 modified WER on 50-page corpus)
    base_y = py + 2.48
    max_h = 1.56
    max_val = 15.0  # 15% scale so 13.2% sits cleanly near top
    add_connector_arrow(slide, rx + 0.44, base_y, rx + rw - 0.30, base_y, color=BORDER, width_pt=1.2, end_arrow=False)

    bars = [
        ("Handwriting OCR\n(Transkribus)", 13.2, "13.2%", ORANGE_FLAG, None),
        ("Single LLM\n(Claude 3.5)", 8.9, "8.9%", DARK_GOLD, None),
        ("Cross-Model\n(OCR + Claude)", 3.5, "3.5%", TEAL, "1.8% char error"),
    ]
    bar_xs = [rx + 1.18, rx + 2.94, rx + 4.70]
    bw = 0.88
    for (blbl, val, vtxt, bcol, sub_txt), bx in zip(bars, bar_xs):
        bh = (val / max_val) * max_h
        add_rect(slide, bx - bw / 2, base_y - bh, bw, bh, fill=bcol, border=None, rounded=True, radius=0.08)
        pct_y = base_y - bh - (0.52 if sub_txt else 0.34)
        add_textbox(
            slide, bx - 0.68, pct_y, 1.36, 0.30,
            text=vtxt, font_name=FONT_HEAD, font_size=13.4, bold=True, color=bcol, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.BOTTOM,
        )
        if sub_txt:
            add_textbox(
                slide, bx - 0.72, base_y - bh - 0.26, 1.44, 0.24,
                text=sub_txt, font_name=FONT_HEAD, font_size=8.8, bold=True, color=bcol, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.BOTTOM,
            )
        add_textbox(
            slide, bx - 0.80, base_y + 0.08, 1.60, 0.44,
            text=blbl, font_name=FONT_HEAD, font_size=9.8, bold=True, color=INK, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.TOP,
        )

    # Bottom Open GitHub Package Box (mirrors Slide 6 Figshare & Slide 8 OSF)
    opy = py + ph - 1.16
    add_rect(slide, rx + 0.22, opy, rw - 0.44, 0.96, fill=LIGHT_TEAL, border=TEAL, border_pt=1.1, rounded=True, radius=0.14)
    add_textbox(
        slide, rx + 0.38, opy + 0.10, rw - 0.76, 0.26,
        text="Open GitHub Package:  Transcription_Pearl",
        font_name=FONT_HEAD, font_size=10.0, bold=True, color=TEAL, valign=MSO_ANCHOR.MIDDLE,
    )
    pkg_pills = ["Published Prompts", "Python GUI & Scripts", "AI Use Note"]
    pw = 1.62
    pgap = 0.14
    px0 = rx + 0.38
    for pi, ptxt in enumerate(pkg_pills):
        add_label_shape(
            slide, px0 + pi * (pw + pgap), opy + 0.46, pw, 0.36,
            text=ptxt, fill=WHITE, text_color=TEAL, border=TEAL, border_pt=0.9,
            font_size=9.2, rounded=True, radius=0.22,
        )

    add_appear_animations(slide, [spids_between(slide, m_click1)])


def build_slide_8(prs: Presentation, slide_num: int = 9) -> None:
    """Slide 9: Literature Spotlight — Social Sciences (Than et al. 2025, real data matching Slides 6 & 7)."""
    slide, top = setup_visual_slide(
        prs,
        title="Social Sciences: Human–LLM Qualitative Coding",
        slide_num=slide_num,
    )

    py, ph = top + 0.18, 4.46

    # === LEFT PANEL: Hybrid Qualitative Coding Workflow (matches Slides 6 & 7) ===
    lx, lw = 0.65, 5.86
    ltop = add_panel_with_header(
        slide, lx, py, lw, ph,
        title="Hybrid Qualitative Coding Workflow",
        header_fill=TEAL, body_fill=LIGHT_BG, border=BORDER, header_h=0.52, title_size=12.0,
    )

    # Input: 1,253 News Articles
    add_rect(slide, lx + 0.22, ltop + 1.12, 1.42, 1.44, fill=WHITE, border=SLATE, border_pt=1.2, rounded=True, radius=0.10)
    add_icon(slide, "doc_page_slate", lx + 0.64, ltop + 1.28, width=0.58, height=0.58)
    add_textbox(
        slide, lx + 0.26, ltop + 1.94, 1.34, 0.50,
        text="1,253 News\nArticles", font_name=FONT_HEAD, font_size=10.2, bold=True, color=SLATE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )

    # Split arrows
    add_connector_arrow(slide, lx + 1.68, ltop + 1.64, lx + 2.18, ltop + 0.96, color=GARNET, width_pt=2.2, arrow_w="sm", arrow_len="sm")
    add_connector_arrow(slide, lx + 1.68, ltop + 2.04, lx + 2.18, ltop + 2.74, color=SLATE, width_pt=2.2, arrow_w="sm", arrow_len="sm")

    # Top lane: Human Coders
    add_rect(slide, lx + 2.22, ltop + 0.40, 2.12, 1.08, fill=LIGHT_GARNET, border=GARNET, border_pt=1.2, rounded=True, radius=0.12)
    add_textbox(
        slide, lx + 2.28, ltop + 0.50, 2.00, 0.28,
        text="Human Coders", font_name=FONT_HEAD, font_size=10.8, bold=True, color=GARNET, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )
    add_textbox(
        slide, lx + 2.28, ltop + 0.80, 2.00, 0.28,
        text="14-page codebook", font_name=FONT_HEAD, font_size=10.0, bold=True, color=INK, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )
    add_textbox(
        slide, lx + 2.28, ltop + 1.08, 2.00, 0.26,
        text="Gold-standard labels", font_size=8.8, color=MUTED, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )

    # Bottom lane: Local LLMs + GPT-4
    add_rect(slide, lx + 2.22, ltop + 2.18, 2.12, 1.14, fill=LIGHT_SLATE, border=SLATE, border_pt=1.2, rounded=True, radius=0.12)
    add_textbox(
        slide, lx + 2.28, ltop + 2.28, 2.00, 0.28,
        text="Local LLMs + GPT-4", font_name=FONT_HEAD, font_size=10.6, bold=True, color=SLATE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )
    add_textbox(
        slide, lx + 2.28, ltop + 2.58, 2.00, 0.28,
        text="Llama 3 • Gemma 2 (Ollama)", font_name=FONT_HEAD, font_size=9.2, bold=True, color=INK, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )
    add_textbox(
        slide, lx + 2.28, ltop + 2.88, 2.00, 0.30,
        text="Published prompt • temp = 0", font_size=8.8, color=MUTED, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )

    # Converge arrows to Reliability Audit
    add_connector_arrow(slide, lx + 4.38, ltop + 0.96, lx + 4.74, ltop + 1.62, color=GARNET, width_pt=2.2, arrow_w="sm", arrow_len="sm")
    add_connector_arrow(slide, lx + 4.38, ltop + 2.74, lx + 4.74, ltop + 2.08, color=SLATE, width_pt=2.2, arrow_w="sm", arrow_len="sm")

    # Right Reliability Audit badge (plain-English, no green checkmark)
    add_rect(slide, lx + 4.78, ltop + 1.14, 0.94, 1.44, fill=TEAL, border=None, rounded=True, radius=0.16)
    add_textbox(
        slide, lx + 4.80, ltop + 1.32, 0.90, 1.08,
        text="Reliability\nAudit", font_name=FONT_HEAD, font_size=10.2, bold=True, color=WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )

    # Bottom caption
    add_textbox(
        slide, lx + 0.24, py + ph - 0.36, lw - 0.48, 0.26,
        text="1-sentence LLM justifications let scholars audit model reasoning",
        font_size=9.4, italic=True, color=MUTED, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )

    add_citation_bar(
        slide,
        "Than, Fan, Law, Nelson & McCall (2025), Sociological Methods & Research 54(3):849–888 (DOI: 10.1177/00491241251339188)",
    )

    # === CLICK 1 — RIGHT PANEL: Real 2-Bar Percentage Split + Open OSF Package ===
    m_click1 = len(slide.shapes)
    rx, rw = 6.80, 5.88
    add_rect(slide, rx, py, rw, ph, fill=WHITE, border=BORDER, border_pt=1.2, rounded=True, radius=0.05)
    add_textbox(
        slide, rx + 0.24, py + 0.16, rw - 0.48, 0.32,
        text="Multi-Model Agreement Across 1,253 Articles",
        font_name=FONT_HEAD, font_size=11.4, bold=True, color=INK, valign=MSO_ANCHOR.MIDDLE,
    )

    # Clean 2-bar single-scale percentage chart (74-91% unanimous vs. 9-26% disagreements)
    base_y = py + 2.22
    max_h = 1.44
    add_connector_arrow(slide, rx + 0.56, base_y, rx + rw - 0.56, base_y, color=BORDER, width_pt=1.2, end_arrow=False)

    triage_bars = [
        ("Unanimous Agreement", "Models agree — audit sample", 0.83, "74–91%", TEAL, None),
        ("Model Disagreements", "Ambiguous cases hand-coded", 0.22, "9–26%", ORANGE_FLAG, "Human review!"),
    ]
    bar_xs = [rx + 1.66, rx + 4.22]
    bw = 1.18
    for (blbl, bsub, val, vtxt, bcol, flag_txt), bx in zip(triage_bars, bar_xs):
        bh = val * max_h
        add_rect(slide, bx - bw / 2, base_y - bh, bw, bh, fill=bcol, border=None, rounded=True, radius=0.08)
        pct_y = base_y - bh - (0.56 if flag_txt else 0.36)
        add_textbox(
            slide, bx - 0.90, pct_y, 1.80, 0.32,
            text=vtxt, font_name=FONT_HEAD, font_size=14.2, bold=True, color=bcol, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.BOTTOM,
        )
        if flag_txt:
            add_textbox(
                slide, bx - 0.90, base_y - bh - 0.28, 1.80, 0.24,
                text=flag_txt, font_name=FONT_HEAD, font_size=9.4, bold=True, color=RED_INK, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.BOTTOM,
            )
        add_textbox(
            slide, bx - 1.18, base_y + 0.08, 2.36, 0.26,
            text=blbl, font_name=FONT_HEAD, font_size=10.4, bold=True, color=INK, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
        )
        add_textbox(
            slide, bx - 1.18, base_y + 0.34, 2.36, 0.24,
            text=bsub, font_size=9.0, color=MUTED, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
        )

    # Quiet 1-line open-source equivalence note
    add_textbox(
        slide, rx + 0.26, py + 2.94, rw - 0.52, 0.26,
        text="Local open-source models (Llama 3, Gemma 2) matched GPT-4 accuracy",
        font_name=FONT_HEAD, font_size=9.4, bold=True, color=SLATE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )

    # Bottom Open Replication Package Box (3 roomy pills matching Slides 6 & 7)
    opy = py + ph - 1.16
    add_rect(slide, rx + 0.22, opy, rw - 0.44, 0.96, fill=LIGHT_TEAL, border=TEAL, border_pt=1.1, rounded=True, radius=0.14)
    add_textbox(
        slide, rx + 0.38, opy + 0.10, rw - 0.76, 0.26,
        text="SocArXiv Preprint + Appendices:  osf.io/wg82k",
        font_name=FONT_HEAD, font_size=10.0, bold=True, color=TEAL, valign=MSO_ANCHOR.MIDDLE,
    )
    pkg_pills = ["Codebook", "Published Prompts", "Agreement & Code"]
    pw = 1.62
    pgap = 0.14
    px0 = rx + 0.38
    for pi, ptxt in enumerate(pkg_pills):
        add_label_shape(
            slide, px0 + pi * (pw + pgap), opy + 0.46, pw, 0.36,
            text=ptxt, fill=WHITE, text_color=TEAL, border=TEAL, border_pt=0.9,
            font_size=9.2, rounded=True, radius=0.22,
        )

    add_appear_animations(slide, [spids_between(slide, m_click1)])


def build_slide_9(prs: Presentation, slide_num: int = 10) -> None:
    """Slide 10: Four Visual Habits + Repo Trail & Quick Q&A (100% Native Editable)."""
    slide, top = setup_visual_slide(
        prs,
        title="Four Habits to Start Tomorrow",
        slide_num=slide_num,
    )

    habits = [
        (GARNET, LIGHT_GARNET, "1. Decide Day 1", "Set AI role\n& limits", "flag_white"),
        (SLATE, LIGHT_SLATE, "2. Match the Tool", "Logs, named drafts,\nor Git", "branch_nodes_white"),
        (TEAL, LIGHT_TEAL, "3. Log Verification", "Log how you\nverified outputs", "shield_check_white"),
        (DARK_GOLD, LIGHT_GOLD, "4. Keep Trail Ready", "Archive milestones\nfor disclosure", "share_nodes_white"),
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
            slide, cx + cw / 2, cy_card + 0.96, 0.48, hicon,
            fill=col, border=WHITE, border_pt=2.2, icon_scale=1.08, halo_fill=halo,
        )
        add_textbox(
            slide, cx + 0.12, cy_card + 1.64, cw - 0.24, 0.34,
            text=htitle, font_name=FONT_HEAD, font_size=13.4, bold=True, color=col, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
        )
        add_textbox(
            slide, cx + 0.14, cy_card + 2.04, cw - 0.28, 0.62,
            text=hsub, font_size=11.6, color=INK, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.TOP, line_spacing=1.18,
        )

    # CLICK 1: Bottom Garnet Takeaway Banner + Public GitHub Repo + QR Code + Quick Q&A
    m_click1 = len(slide.shapes)
    repo_url = "https://github.com/FSUAIforResearch/2026-12-ResponsibleResearchAI"
    repo_display = "github.com/FSUAIforResearch/2026-12-ResponsibleResearchAI"
    by = 4.44
    bh = 2.18
    add_rect(slide, 0.65, by, 12.03, bh, fill=GARNET, border=None, rounded=False)
    add_rect(slide, 0.65, by, 12.03, 0.09, fill=GOLD, border=None)

    # Zone 1 (Left): Takeaway headline + public GitHub repository link box
    add_textbox(
        slide, 0.96, by + 0.18, 6.96, 0.96,
        text="You can’t responsibly disclose or defend\nyour outputs if you didn’t track your process.",
        font_name=FONT_HEAD, font_size=19.2, bold=True, color=WHITE, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.15,
    )
    repo_box = add_rect(
        slide, 0.96, by + 1.24, 6.96, 0.74,
        fill=DARK_GARNET, border=GOLD, border_pt=1.0, rounded=True, radius=0.16,
    )
    repo_box.click_action.hyperlink.address = repo_url
    tb_repo = add_textbox(slide, 1.14, by + 1.27, 6.62, 0.68, valign=MSO_ANCHOR.MIDDLE)
    tf_repo = tb_repo.text_frame
    p_rlbl = tf_repo.paragraphs[0]
    p_rlbl.line_spacing = 1.08
    r_rlbl = p_rlbl.add_run()
    r_rlbl.text = "See this deck’s public AI trail (GitHub):"
    r_rlbl.font.name = FONT_HEAD
    r_rlbl.font.size = Pt(10.2)
    r_rlbl.font.bold = True
    apply_color(r_rlbl.font.color, GOLD)

    p_rurl = tf_repo.add_paragraph()
    p_rurl.space_before = Pt(2)
    p_rurl.line_spacing = 1.08
    r_rurl = p_rurl.add_run()
    r_rurl.text = repo_display
    r_rurl.font.name = FONT_MONO
    r_rurl.font.size = Pt(11.0)
    r_rurl.font.bold = True
    apply_color(r_rurl.font.color, WHITE)

    # Zone 2 (Center-Right): Crisp scannable QR code card for the public Git repo
    add_rect(
        slide, 8.16, by + 0.24, 1.48, 1.48,
        fill=WHITE, border=GOLD, border_pt=1.2, rounded=True, radius=0.08,
    )
    qr_pic = add_icon(slide, "qr_repo", 8.23, by + 0.31, 1.34, 1.34)
    qr_pic.click_action.hyperlink.address = repo_url
    add_textbox(
        slide, 8.06, by + 1.76, 1.68, 0.26,
        text="Scan for Git repo",
        font_name=FONT_HEAD, font_size=9.4, bold=True, color=GOLD, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )

    # Vertical gold divider
    add_rect(slide, 9.90, by + 0.30, 0.03, bh - 0.54, fill=GOLD, border=None)

    # Zone 3 (Right): Q&A Callout
    add_textbox(
        slide, 10.14, by + 0.44, 2.26, 0.38,
        text="QUICK Q&A",
        font_name=FONT_HEAD, font_size=12.0, bold=True, color=GOLD, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )
    add_label_shape(
        slide, 10.17, by + 0.94, 2.20, 0.68,
        text="Questions?",
        fill=GOLD, text_color=DARK_GARNET, font_size=16.5, rounded=True, radius=0.22,
    )

    add_appear_animations(slide, [spids_between(slide, m_click1)])


def build_case_study_slide(
    prs: Presentation,
    slide_num: int,
    title: str,
    accent: ColorSpec,
    scenario: str,
    facts: Sequence[tuple[str, str]],
    prompts: Sequence[tuple[str, ColorSpec, ColorSpec, str]],
) -> None:
    """Reusable full-page afternoon Case Study discussion slide (Think-Pair-Share)."""
    slide, top = setup_visual_slide(
        prs,
        title=title,
        slide_num=slide_num,
    )

    py = top + 0.16
    ph = 4.46

    # === LEFT PANEL: Plain-English Scenario + 2x2 At-a-Glance Fact Tiles ===
    lx, lw = 0.65, 5.66
    ltop = add_panel_with_header(
        slide, lx, py, lw, ph,
        title="The Scenario",
        header_fill=accent, body_fill=WHITE, border=BORDER, header_h=0.50, title_size=13.4,
    )

    add_textbox(
        slide, lx + 0.24, ltop + 0.18, lw - 0.48, 1.58,
        text=scenario,
        font_name=FONT_BODY, font_size=12.4, color=INK, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.28,
    )
    add_rect(slide, lx + 0.24, ltop + 1.84, lw - 0.48, 0.02, fill=SUBTLE_LINE, border=None)

    # 2x2 key fact tiles (mirrors JP's 4 variation axes: Data, AI Tool, Sponsor, Venues)
    fw = 2.50
    fh = 0.86
    fgap_x = 0.18
    fgap_y = 0.14
    for idx, (flbl, fval) in enumerate(facts):
        r_i, c_i = divmod(idx, 2)
        fx = lx + 0.24 + c_i * (fw + fgap_x)
        fy = ltop + 2.00 + r_i * (fh + fgap_y)
        add_rect(slide, fx, fy, fw, fh, fill=LIGHT_BG, border=BORDER, border_pt=0.8, rounded=True, radius=0.10)
        add_textbox(
            slide, fx + 0.12, fy + 0.08, fw - 0.24, 0.24,
            text=flbl, font_name=FONT_HEAD, font_size=8.6, bold=True, color=accent, valign=MSO_ANCHOR.MIDDLE,
        )
        add_textbox(
            slide, fx + 0.12, fy + 0.32, fw - 0.24, 0.48,
            text=fval, font_name=FONT_HEAD, font_size=10.2, bold=True, color=INK, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.14,
        )

    # === RIGHT PANEL: Table Discussion Questions Across All 3 Workshop Lenses ===
    rx, rw = 6.56, 6.12
    rtop = add_panel_with_header(
        slide, rx, py, rw, ph,
        title="Table Discussion Questions",
        header_fill=DARK_GOLD, body_fill=LIGHT_BG, border=BORDER, header_h=0.50, title_size=13.4,
    )

    qh = 1.12
    qgap = 0.16
    for qi, (lens_lbl, lcol, lbg, qtxt) in enumerate(prompts):
        qy = rtop + 0.16 + qi * (qh + qgap)
        add_rect(slide, rx + 0.20, qy, rw - 0.40, qh, fill=WHITE, border=BORDER, border_pt=0.9, rounded=True, radius=0.10)
        add_rect(slide, rx + 0.20, qy + 0.10, 0.08, qh - 0.20, fill=lcol, border=None)
        add_label_shape(
            slide, rx + 0.40, qy + 0.10, 1.96, 0.26,
            text=lens_lbl, fill=lbg, text_color=lcol, border=lcol, border_pt=0.7,
            font_size=8.4, rounded=True, radius=0.28, pad_lr=0.04,
        )
        add_textbox(
            slide, rx + 0.40, qy + 0.40, rw - 0.74, 0.64,
            text=qtxt, font_name=FONT_HEAD, font_size=11.4, bold=True, color=INK, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.18,
        )

    # === BOTTOM STRIP: Think-Pair-Share Flow Cue ===
    by = 6.02
    bh = 0.58
    add_rect(slide, 0.65, by, 12.03, bh, fill=LIGHT_GOLD, border=GOLD, border_pt=1.1, rounded=True, radius=0.20)
    add_label_shape(
        slide, 0.80, by + 0.10, 2.16, 0.38,
        text="Think – Pair – Share:", fill=GARNET, text_color=WHITE, font_size=10.6, rounded=True, radius=0.26,
    )
    add_textbox(
        slide, 3.12, by + 0.04, 9.38, bh - 0.08,
        text="Read & reflect (2 min)   →   Discuss at your table (8 min)   →   Full-room share",
        font_name=FONT_HEAD, font_size=11.6, bold=True, color=INK, valign=MSO_ANCHOR.MIDDLE,
    )


def build_slide_10(prs: Presentation, slide_num: int = 12) -> None:
    """Slide 12: Case Study 1 — Job Outcomes Dashboard & Simulator."""
    build_case_study_slide(
        prs,
        slide_num=slide_num,
        title="Case Study 1: Job Outcomes Dashboard & Simulator",
        accent=SLATE,
        scenario=(
            "A research team studies post-graduation job outcomes by academic major using "
            "public labor statistics. To share results widely, the team uses Replit to "
            "“vibe code” a public-facing interactive dashboard and simulator alongside "
            "manuscripts planned for Elsevier and Oxford University Press."
        ),
        facts=[
            ("DATA SOURCE", "Public labor statistics"),
            ("AI TOOL & ROLE", "Replit — “vibe-coded”\ndashboard & simulator"),
            ("SPONSOR", "Spencer Foundation\n(private foundation)"),
            ("TARGET VENUES", "Elsevier & Oxford\nUniversity Press"),
        ],
        prompts=[
            (
                "INPUTS & DATA",
                SLATE,
                LIGHT_SLATE,
                "What data-risk, provenance, or licensing checks should happen before uploading labor datasets into Replit?",
            ),
            (
                "PROCESS & METHODS",
                GARNET,
                LIGHT_GARNET,
                "How do you verify “vibe-coded” simulation math—and how would you track changes to keep a live dashboard tied to your paper?",
            ),
            (
                "OUTPUTS & DISCLOSURE",
                TEAL,
                LIGHT_TEAL,
                "How should Replit’s role be disclosed to Spencer Foundation, Elsevier/OUP, and public users of the simulator?",
            ),
        ],
    )


def build_slide_11(prs: Presentation, slide_num: int = 13) -> None:
    """Slide 13: Case Study 2 — Youth Mental Health Triage Chatbot."""
    build_case_study_slide(
        prs,
        slide_num=slide_num,
        title="Case Study 2: Youth Mental Health Triage Chatbot",
        accent=GARNET,
        scenario=(
            "Faculty researchers partner with the Florida Department of Health (FDOH) to "
            "build a custom Gemini-powered referral and triage chatbot for young adults "
            "seeking mental health support. Funded by faculty discretionary funds, the "
            "team plans to evaluate and publish outcomes with Springer and Sage."
        ),
        facts=[
            ("DATA SOURCE", "Youth mental health\nqueries & referrals"),
            ("AI TOOL & ROLE", "Google Gemini — custom\nreferral & triage bot"),
            ("SPONSOR & PARTNER", "Discretionary funds\n+ Florida Dept. of Health"),
            ("TARGET VENUES", "Springer & Sage"),
        ],
        prompts=[
            (
                "INPUTS & DATA",
                SLATE,
                LIGHT_SLATE,
                "How would you classify the data risk here—and what IRB, privacy, and retention guardrails are needed before using Gemini?",
            ),
            (
                "PROCESS & METHODS",
                GARNET,
                LIGHT_GARNET,
                "When the prompt and Gemini model ARE the intervention, how do FSU and FDOH track prompt edits, model drift, and safety tests?",
            ),
            (
                "OUTPUTS & DISCLOSURE",
                TEAL,
                LIGHT_TEAL,
                "What error rates, safety limits, and AI disclosures must be communicated to users, FDOH, and Springer/Sage reviewers?",
            ),
        ],
    )


def build_slide_12(prs: Presentation, slide_num: int = 14) -> None:
    """Slide 14: Case Study 3 — Elderly Quality-of-Life & Mobility Study."""
    build_case_study_slide(
        prs,
        slide_num=slide_num,
        title="Case Study 3: Elderly Quality-of-Life & Mobility Study",
        accent=TEAL,
        scenario=(
            "An NIH/NIA-funded study examines social network effects on elderly quality "
            "of life using cell phone mobility data alongside qualitative surveys and "
            "interviews. The team uses Claude Code directly in its project folder for "
            "analytics support and to generate composite qualitative cases."
        ),
        facts=[
            ("DATA SOURCE", "Cell phone mobility logs\n+ surveys & interviews"),
            ("AI TOOL & ROLE", "Claude Code — analytics\n& composite cases"),
            ("SPONSOR", "NIH / National Institute\non Aging (federal)"),
            ("TARGET VENUES", "TBD (NIH Data Mgmt &\nSharing expectations)"),
        ],
        prompts=[
            (
                "INPUTS & DATA",
                SLATE,
                LIGHT_SLATE,
                "What data-risk and privacy rules apply to mobility traces and interviews before using Claude Code—and what does NIH expect?",
            ),
            (
                "PROCESS & METHODS",
                GARNET,
                LIGHT_GARNET,
                "How should the PI audit multi-file edits made by an AI agent—and how do you keep real transcripts separate from AI composites?",
            ),
            (
                "OUTPUTS & DISCLOSURE",
                TEAL,
                LIGHT_TEAL,
                "When are AI-generated “composite cases” acceptable in qualitative research—and how must they be labeled for readers?",
            ),
        ],
    )


def main() -> None:
    prs = Presentation(str(TEMPLATE_PPTX))
    clear_existing_slides(prs)

    # Part 1 Cover: ITS
    build_cover_its(prs, slide_num=1)

    # Part 2 Cover + Slides: AI for Research
    build_cover_ai_for_research(prs, slide_num=2)
    build_slide_2(prs, slide_num=3)
    build_slide_3(prs, slide_num=4)
    build_slide_4(prs, slide_num=5)
    build_slide_5(prs, slide_num=6)
    build_slide_6(prs, slide_num=7)
    build_slide_7(prs, slide_num=8)
    build_slide_8(prs, slide_num=9)
    build_slide_9(prs, slide_num=10)

    # Part 3 Cover: RISE
    build_cover_rise(prs, slide_num=11)

    # Afternoon Think-Pair-Share Cover + Case Studies (Slides 12-15)
    build_cover_case_studies(prs, slide_num=12)
    build_slide_10(prs, slide_num=13)
    build_slide_11(prs, slide_num=14)
    build_slide_12(prs, slide_num=15)

    prs.save(str(OUTPUT_PPTX))
    print(f"Successfully built fully editable {OUTPUT_PPTX} with {len(prs.slides)} slides (pure PNG icons, Google Slides compatible).")


if __name__ == "__main__":
    main()
