"""Generate crisp 300-DPI flat-vector graphics and UI mockups for Slidedeck_Mike.pptx.

All graphics match the FSU Creative Theme palette (Garnet, Gold, Slate, Teal)
and render with transparent backgrounds so they sit seamlessly on FSU slides.

Run via:
    uv run --with matplotlib --with pillow python3 render_graphics.py
"""

from __future__ import annotations

from pathlib import Path
import numpy as np
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import (
    Circle,
    FancyArrowPatch,
    FancyBboxPatch,
    Polygon,
    Rectangle,
    Wedge,
)

ASSETS_DIR = Path(__file__).resolve().parent / "assets"
ASSETS_DIR.mkdir(exist_ok=True)

# FSU Creative Theme Colors
GARNET = "#782F40"
DARK_GARNET = "#521B28"
GOLD = "#CEB888"
DARK_GOLD = "#8C6D2E"
SLATE = "#415563"
TEAL = "#2B7A75"
SOFT_TEAL = "#5BB8B2"

INK = "#222222"
MUTED = "#5A5F66"
BORDER = "#D6D1CA"
WHITE = "#FFFFFF"

LIGHT_BG = "#F6F5F2"
LIGHT_GARNET = "#F8EEF0"
LIGHT_GOLD = "#FAF5EA"
LIGHT_SLATE = "#EDF2F6"
LIGHT_TEAL = "#E9F5F4"
SOFT_RED = "#FDECEC"
RED_INK = "#B42318"
SOFT_GREEN = "#E8F7EE"
GREEN_INK = "#166534"

plt.rcParams["font.family"] = "sans-serif"
plt.rcParams["font.sans-serif"] = ["DejaVu Sans", "Arial", "Helvetica"]


def make_canvas(w_in: float, h_in: float):
    fig, ax = plt.subplots(figsize=(w_in, h_in), dpi=300)
    fig.patch.set_alpha(0.0)
    ax.set_facecolor("none")
    ax.set_xlim(0, w_in)
    ax.set_ylim(0, h_in)
    ax.axis("off")
    plt.subplots_adjust(left=0, right=1, top=1, bottom=0)
    return fig, ax


def save_canvas(fig, name: str) -> None:
    out = ASSETS_DIR / name
    fig.savefig(out, dpi=300, transparent=True)
    plt.close(fig)
    print(f"  Generated {out.name}")


def rbox(ax, x, y, w, h, fc=WHITE, ec=BORDER, lw=1.2, r=0.10, z=2, alpha=1.0, ls="-"):
    p = FancyBboxPatch(
        (x, y),
        w,
        h,
        boxstyle=f"round,pad=0,rounding_size={r}",
        facecolor=fc,
        edgecolor=ec if ec else "none",
        linewidth=lw if ec else 0,
        linestyle=ls,
        alpha=alpha,
        zorder=z,
    )
    ax.add_patch(p)
    return p


def arrow(ax, x1, y1, x2, y2, color=GOLD, lw=2.2, style="-|>", ms=14, rad=0.0, ls="-", z=4):
    a = FancyArrowPatch(
        (x1, y1),
        (x2, y2),
        arrowstyle=style,
        mutation_scale=ms,
        color=color,
        linewidth=lw,
        linestyle=ls,
        connectionstyle=f"arc3,rad={rad}",
        zorder=z,
    )
    ax.add_patch(a)
    return a


def draw_window_chrome(ax, x, y, w, h, title, header_color=SLATE, r=0.10):
    """Draw a clean flat app window with macOS-style dots."""
    rbox(ax, x, y, w, h, fc=WHITE, ec=BORDER, lw=1.2, r=r, z=2)
    hdr_h = 0.36
    # Header bar
    rbox(ax, x, y + h - hdr_h, w, hdr_h, fc=header_color, ec="none", r=r, z=3)
    # Square off bottom of header bar
    ax.add_patch(Rectangle((x, y + h - hdr_h), w, hdr_h * 0.45, fc=header_color, ec="none", zorder=3))
    # Window dots
    for i, dc in enumerate(["#E5989B", GOLD, "#84D2C5"]):
        ax.add_patch(Circle((x + 0.20 + i * 0.16, y + h - hdr_h / 2), 0.048, fc=dc, ec="none", zorder=4))
    ax.text(
        x + 0.72,
        y + h - hdr_h / 2,
        title,
        color=WHITE,
        fontsize=9.5,
        fontweight="bold",
        va="center",
        ha="left",
        zorder=4,
    )
    return y + h - hdr_h


def draw_check(ax, cx, cy, r, bg=TEAL, fg=WHITE, z=6):
    ax.add_patch(Circle((cx, cy), r, fc=bg, ec="none", zorder=z))
    ax.plot(
        [cx - r * 0.42, cx - r * 0.08, cx + r * 0.46],
        [cy - r * 0.02, cy - r * 0.36, cy + r * 0.36],
        color=fg,
        lw=max(1.8, r * 12),
        solid_capstyle="round",
        solid_joinstyle="round",
        zorder=z + 1,
    )


def draw_doc_icon(ax, cx, cy, w=0.46, h=0.58, fc=WHITE, ec=SLATE, fold=0.14, lines_color=BORDER, z=4):
    x = cx - w / 2
    y = cy - h / 2
    pts = [
        (x, y),
        (x + w, y),
        (x + w, y + h - fold),
        (x + w - fold, y + h),
        (x, y + h),
    ]
    ax.add_patch(Polygon(pts, closed=True, fc=fc, ec=ec, lw=1.4, zorder=z))
    fold_pts = [(x + w - fold, y + h), (x + w - fold, y + h - fold), (x + w, y + h - fold)]
    ax.add_patch(Polygon(fold_pts, closed=True, fc=LIGHT_SLATE, ec=ec, lw=1.0, zorder=z + 1))
    for i in range(3):
        ly = y + h * (0.60 - i * 0.17)
        lw_frac = 0.65 if i < 2 else 0.42
        ax.plot([x + w * 0.18, x + w * (0.18 + lw_frac)], [ly, ly], color=lines_color, lw=1.8, solid_capstyle="round", zorder=z + 1)


# ---------------------------------------------------------------------------
# Graphic 2: Slide 2 — Memory Fades vs. Real-Time Trail + 4 Icon Stamps
# ---------------------------------------------------------------------------

def render_g2_memory_vs_trail():
    fig, ax = make_canvas(12.03, 5.15)

    # Top container: Dual-track visual timeline
    rbox(ax, 0.04, 1.55, 11.95, 3.52, fc=LIGHT_BG, ec=BORDER, lw=1.1, r=0.12, z=1)

    # Timeline column headers
    milestones = [
        (2.45, "DAY 1"),
        (4.75, "MONTH 2"),
        (7.05, "MONTH 5"),
        (9.85, "SUBMISSION DAY"),
    ]
    for mx, mlabel in milestones:
        ax.text(mx, 4.78, mlabel, fontsize=9, fontweight="bold", color=MUTED, ha="center", va="center", zorder=3)
        ax.plot([mx, mx], [1.75, 4.58], color="#E4E0DA", lw=1.0, ls=":", zorder=2)

    # --- TOP TRACK: UNTRACKED ---
    y_top = 3.88
    rbox(ax, 0.25, y_top - 0.34, 1.72, 0.68, fc=SOFT_RED, ec="#E8B4B4", lw=1.1, r=0.09, z=3)
    ax.text(1.11, y_top, "Untracked", fontsize=10.5, fontweight="bold", color=RED_INK, ha="center", va="center", zorder=4)

    # Fading segments
    ax.plot([2.45, 4.75], [y_top, y_top], color="#C47A7A", lw=2.8, ls="-", alpha=0.85, zorder=3)
    ax.plot([4.75, 7.05], [y_top, y_top], color="#C47A7A", lw=2.4, ls="--", alpha=0.55, zorder=3)
    ax.plot([7.05, 9.15], [y_top, y_top], color="#C47A7A", lw=2.0, ls=":", alpha=0.38, zorder=3)

    # Nodes dissolving into "?"
    ax.add_patch(Circle((2.45, y_top), 0.16, fc="#B85D5D", ec=WHITE, lw=2, zorder=4))
    ax.text(2.45, y_top - 0.36, "AI session", fontsize=8.5, color=MUTED, ha="center", zorder=4)

    for qx, qtxt, alp in [(4.75, "Which model?", 0.85), (7.05, "Which prompt?", 0.65)]:
        ax.add_patch(Circle((qx, y_top), 0.20, fc=SOFT_RED, ec="#D48A8A", lw=1.4, ls="--", alpha=alp, zorder=4))
        ax.text(qx, y_top, "?", fontsize=12, fontweight="bold", color=RED_INK, alpha=alp, ha="center", va="center", zorder=5)
        ax.text(qx, y_top - 0.38, qtxt, fontsize=8.5, color=RED_INK, alpha=0.85, ha="center", zorder=4)

    # Submission outcome (top)
    rbox(ax, 9.20, y_top - 0.42, 2.52, 0.84, fc=WHITE, ec="#DFAAAA", lw=1.4, r=0.10, z=4)
    ax.add_patch(Circle((9.56, y_top), 0.20, fc=RED_INK, ec="none", zorder=5))
    ax.text(9.56, y_top, "!", fontsize=13, fontweight="bold", color=WHITE, ha="center", va="center", zorder=6)
    ax.text(9.88, y_top + 0.12, "Guesswork", fontsize=10, fontweight="bold", color=RED_INK, ha="left", va="center", zorder=5)
    ax.text(9.88, y_top - 0.15, "Silent drift & gaps", fontsize=8.5, color=MUTED, ha="left", va="center", zorder=5)

    # --- BOTTOM TRACK: TRACKED ---
    y_bot = 2.40
    rbox(ax, 0.25, y_bot - 0.34, 1.72, 0.68, fc=LIGHT_TEAL, ec=TEAL, lw=1.2, r=0.09, z=3)
    ax.text(1.11, y_bot, "Tracked", fontsize=10.5, fontweight="bold", color=TEAL, ha="center", va="center", zorder=4)

    arrow(ax, 2.45, y_bot, 9.15, y_bot, color=TEAL, lw=3.2, ms=16, z=3)

    tracked_pts = [
        (2.45, "Log Tool", GARNET),
        (4.75, "Save Diff", SLATE),
        (7.05, "Verify ✓", TEAL),
    ]
    for tx, tlbl, tcol in tracked_pts:
        draw_check(ax, tx, y_bot, 0.20, bg=tcol, fg=WHITE, z=5)
        ax.text(tx, y_bot - 0.38, tlbl, fontsize=9, fontweight="bold", color=tcol, ha="center", zorder=4)

    # Submission outcome (bottom)
    rbox(ax, 9.20, y_bot - 0.42, 2.52, 0.84, fc=TEAL, ec=TEAL, lw=1.4, r=0.10, z=4)
    draw_check(ax, 9.56, y_bot, 0.20, bg=WHITE, fg=TEAL, z=5)
    ax.text(9.88, y_bot + 0.12, "Methods Ready", fontsize=10, fontweight="bold", color=WHITE, ha="left", va="center", zorder=5)
    ax.text(9.88, y_bot - 0.15, "Auditable & fast", fontsize=8.5, color=LIGHT_TEAL, ha="left", va="center", zorder=5)

    # --- BOTTOM STRIP: 4 MINIMAL ICON STAMPS ---
    stamps = [
        (GARNET, "Tool & Version", "Model + date"),
        (DARK_GOLD, "Role & Prompts", "Task boundaries"),
        (TEAL, "Human Check", "Verified edits"),
        (SLATE, "Saved Trail", "Log / Cloud / Git"),
    ]
    sw = 2.80
    gap = 0.24
    for i, (col, title, sub) in enumerate(stamps):
        sx = 0.05 + i * (sw + gap)
        rbox(ax, sx, 0.06, sw, 1.24, fc=WHITE, ec=BORDER, lw=1.1, r=0.10, z=2)
        rbox(ax, sx, 0.06, 0.10, 1.24, fc=col, ec="none", r=0.02, z=3)
        # Icon circle
        icx, icy = sx + 0.54, 0.68
        ax.add_patch(Circle((icx, icy), 0.32, fc=col, ec="none", zorder=4))
        if i == 0:  # Tag/chip icon
            rbox(ax, icx - 0.15, icy - 0.15, 0.30, 0.30, fc="none", ec=WHITE, lw=2.0, r=0.05, z=5)
            ax.add_patch(Circle((icx, icy), 0.05, fc=GOLD, ec="none", zorder=6))
        elif i == 1:  # Prompt bubble
            rbox(ax, icx - 0.17, icy - 0.11, 0.34, 0.24, fc="none", ec=WHITE, lw=2.0, r=0.06, z=5)
            ax.plot([icx - 0.09, icx + 0.09], [icy + 0.03, icy + 0.03], color=WHITE, lw=1.8, zorder=6)
            ax.plot([icx - 0.09, icx + 0.03], [icy - 0.04, icy - 0.04], color=WHITE, lw=1.8, zorder=6)
        elif i == 2:  # Checkmark
            draw_check(ax, icx, icy, 0.22, bg=col, fg=WHITE, z=5)
        else:  # Folder/trail
            rbox(ax, icx - 0.17, icy - 0.13, 0.34, 0.24, fc="none", ec=WHITE, lw=2.0, r=0.04, z=5)
            ax.plot([icx - 0.17, icx - 0.03, icx + 0.02], [icy + 0.11, icy + 0.16, icy + 0.11], color=WHITE, lw=1.8, zorder=6)

        ax.text(sx + 1.00, 0.84, title, fontsize=11.5, fontweight="bold", color=INK, va="center", ha="left", zorder=4)
        ax.text(sx + 1.00, 0.48, sub, fontsize=9.5, color=MUTED, va="center", ha="left", zorder=4)

    save_canvas(fig, "g2_memory_vs_trail.png")


# ---------------------------------------------------------------------------
# Graphic 3: Slide 3 — 5-Station Lifecycle Arc + Human Verification Loop
# ---------------------------------------------------------------------------

def render_g3_lifecycle_arc():
    fig, ax = make_canvas(12.03, 5.10)

    stations = [
        (GARNET, "1. Design & Lit", "Preregister AI use", "search"),
        (SLATE, "2. Data Prep", "Clean & spot-check", "funnel"),
        (TEAL, "3. Analysis", "Scripts & memos", "chart"),
        (DARK_GOLD, "4. Drafting", "Named snapshots", "pen"),
        (GARNET, "5. Archival", "Deposit & share", "box"),
    ]

    xs = np.linspace(1.18, 10.85, 5)
    cy = 3.35
    rad = 0.68

    # Connecting line & arrows
    for i in range(4):
        arrow(ax, xs[i] + rad + 0.08, cy, xs[i + 1] - rad - 0.08, cy, color=GOLD, lw=3.2, ms=18, z=2)

    for (col, title, sub, icon), cx in zip(stations, xs):
        # Soft outer halo
        ax.add_patch(Circle((cx, cy), rad + 0.10, fc=col, ec="none", alpha=0.12, zorder=2))
        ax.add_patch(Circle((cx, cy), rad, fc=col, ec=WHITE, lw=2.5, zorder=3))

        # Draw crisp vector icon inside circle
        if icon == "search":
            ax.add_patch(Circle((cx - 0.06, cy + 0.07), 0.22, fc="none", ec=WHITE, lw=2.6, zorder=4))
            ax.plot([cx + 0.10, cx + 0.28], [cy - 0.09, cy - 0.27], color=WHITE, lw=3.2, solid_capstyle="round", zorder=4)
        elif icon == "funnel":
            pts = [(cx - 0.28, cy + 0.24), (cx + 0.28, cy + 0.24), (cx + 0.07, cy - 0.04),
                   (cx + 0.07, cy - 0.28), (cx - 0.07, cy - 0.22), (cx - 0.07, cy - 0.04)]
            ax.add_patch(Polygon(pts, closed=True, fc="none", ec=WHITE, lw=2.4, zorder=4))
        elif icon == "chart":
            for bx, bh in [(-0.22, 0.24), (-0.04, 0.42), (0.14, 0.32)]:
                ax.add_patch(Rectangle((cx + bx, cy - 0.22), 0.11, bh, fc=WHITE, ec="none", zorder=4))
            ax.plot([cx - 0.28, cx + 0.30], [cy - 0.24, cy - 0.24], color=GOLD, lw=2.0, zorder=5)
        elif icon == "pen":
            rbox(ax, cx - 0.22, cy - 0.26, 0.36, 0.50, fc="none", ec=WHITE, lw=2.2, r=0.05, z=4)
            ax.plot([cx - 0.12, cx + 0.05], [cy + 0.10, cy + 0.10], color=WHITE, lw=1.8, zorder=5)
            ax.plot([cx - 0.12, cx + 0.05], [cy - 0.02, cy - 0.02], color=WHITE, lw=1.8, zorder=5)
            ax.plot([cx + 0.06, cx + 0.28], [cy - 0.16, cy + 0.12], color=GOLD, lw=3.2, solid_capstyle="round", zorder=6)
        elif icon == "box":
            rbox(ax, cx - 0.26, cy - 0.22, 0.52, 0.34, fc="none", ec=WHITE, lw=2.3, r=0.04, z=4)
            rbox(ax, cx - 0.30, cy + 0.12, 0.60, 0.13, fc=WHITE, ec="none", r=0.03, z=5)
            ax.plot([cx - 0.08, cx + 0.08], [cy - 0.04, cy - 0.04], color=GOLD, lw=2.4, solid_capstyle="round", zorder=5)

        # Station labels underneath
        ax.text(cx, 2.34, title, fontsize=11.5, fontweight="bold", color=col, ha="center", va="center", zorder=4)
        ax.text(cx, 2.02, sub, fontsize=9.8, color=MUTED, ha="center", va="center", zorder=4)

        # Upward verification connector tick
        arrow(ax, cx, 1.38, cx, 1.78, color=TEAL, lw=2.0, ms=11, z=3)

    # Sweeping Human Verification Banner Bar
    rbox(ax, 0.50, 0.72, 11.03, 0.66, fc=LIGHT_TEAL, ec=TEAL, lw=1.6, r=0.14, z=3)
    draw_check(ax, 3.25, 1.05, 0.21, bg=TEAL, fg=WHITE, z=5)
    ax.text(
        3.62,
        1.05,
        "HUMAN VERIFICATION AT EVERY MILESTONE",
        fontsize=12,
        fontweight="bold",
        color=TEAL,
        ha="left",
        va="center",
        zorder=5,
    )

    # Bottom crisp rule-of-thumb pill
    rbox(ax, 2.35, 0.08, 7.33, 0.44, fc=LIGHT_GOLD, ec=GOLD, lw=1.1, r=0.14, z=3)
    ax.text(
        6.015,
        0.30,
        "Rule of thumb:  Log at meaningful milestones — not every keystroke.",
        fontsize=10.2,
        fontweight="bold",
        color=DARK_GOLD,
        ha="center",
        va="center",
        zorder=4,
    )

    save_canvas(fig, "g3_lifecycle_arc.png")


# ---------------------------------------------------------------------------
# Graphic 4: Slide 4 — 4 Realistic Flat-UI Mockups (No Coding Required)
# ---------------------------------------------------------------------------

def render_g4_ui_mockups():
    fig, ax = make_canvas(12.03, 5.15)

    w, h = 5.78, 2.40
    positions = [
        (0.05, 2.68),  # Top-left: AI Use Log
        (6.20, 2.68),  # Top-right: Word/Docs Track Changes
        (0.05, 0.06),  # Bottom-left: OSF Versioned Tree
        (6.20, 0.06),  # Bottom-right: Lab Notebook & Qual Memo
    ]

    # --- 1. AI USE LOG SPREADSHEET UI ---
    x, y = positions[0]
    body_top = draw_window_chrome(ax, x, y, w, h, "1. Lightweight AI Use Log  (Excel / Sheets)", GARNET)
    cols = [("Date", 0.90), ("Tool", 1.25), ("Role", 2.05), ("Verified", 1.22)]
    cx = x + 0.18
    hy = body_top - 0.34
    for cname, cw in cols:
        rbox(ax, cx, hy, cw - 0.06, 0.28, fc=LIGHT_GARNET, ec=BORDER, lw=0.8, r=0.04, z=3)
        ax.text(cx + (cw - 0.06) / 2, hy + 0.14, cname, fontsize=8.2, fontweight="bold", color=GARNET, ha="center", va="center", zorder=4)
        cx += cw

    rows = [
        ("Oct 12", "Claude", "Drafted R plot", True),
        ("Oct 18", "Gemini", "OCR Spanish letter", True),
        ("Oct 24", "GPT-5", "Initial theme codes", True),
    ]
    for r_i, (dt, tool, role, ok) in enumerate(rows):
        ry = hy - 0.36 * (r_i + 1) - 0.04
        bg = WHITE if r_i % 2 == 0 else LIGHT_BG
        rbox(ax, x + 0.18, ry, w - 0.36, 0.32, fc=bg, ec="#E8E4DE", lw=0.7, r=0.03, z=3)
        ax.text(x + 0.60, ry + 0.16, dt, fontsize=8, color=MUTED, ha="center", va="center", zorder=4)
        # Tool pill
        tcol = [SLATE, GARNET, TEAL][r_i]
        rbox(ax, x + 1.15, ry + 0.05, 1.00, 0.22, fc=tcol, ec="none", r=0.08, z=4)
        ax.text(x + 1.65, ry + 0.16, tool, fontsize=7.8, fontweight="bold", color=WHITE, ha="center", va="center", zorder=5)
        ax.text(x + 2.34, ry + 0.16, role, fontsize=8.2, color=INK, ha="left", va="center", zorder=4)
        draw_check(ax, x + 4.96, ry + 0.16, 0.10, bg=TEAL, fg=WHITE, z=5)

    # Bottom mini tag
    ax.text(x + 0.20, y + 0.15, "Tip: Save PDF exports of key chats right beside the log", fontsize=8.2, style="italic", color=MUTED, va="center", zorder=4)

    # --- 2. WORD / GOOGLE DOCS TRACK CHANGES UI ---
    x, y = positions[1]
    body_top = draw_window_chrome(ax, x, y, w, h, "2. Word & Google Docs  (Track Changes + Versions)", DARK_GOLD)
    # Mini document page
    rbox(ax, x + 0.18, y + 0.18, 3.38, 1.72, fc=LIGHT_BG, ec=BORDER, lw=0.9, r=0.06, z=3)
    ax.text(x + 0.32, body_top - 0.32, "Manuscript_Draft.docx", fontsize=8.5, fontweight="bold", color=INK, zorder=4)
    # Regular line
    ax.text(x + 0.32, body_top - 0.64, "Participants reported that", fontsize=8.4, color=INK, zorder=4)
    # Strikethrough red deletion
    ax.text(x + 0.32, body_top - 0.94, "AI-suggested phrasing", fontsize=8.4, color=RED_INK, zorder=4)
    ax.plot([x + 0.32, x + 1.62], [body_top - 0.91, body_top - 0.91], color=RED_INK, lw=1.4, zorder=5)
    # Teal underline insertion
    ax.text(x + 1.98, body_top - 0.94, "verified wording", fontsize=8.4, fontweight="bold", color=TEAL, zorder=4)
    ax.plot([x + 1.98, x + 3.24], [body_top - 1.02, body_top - 1.02], color=TEAL, lw=1.4, zorder=5)
    ax.text(x + 0.32, body_top - 1.28, "reflected community needs.", fontsize=8.4, color=INK, zorder=4)
    # Version history pills at bottom of doc
    for vi, (vlbl, vbg, vfg) in enumerate([("v1_raw", WHITE, MUTED), ("v2_pre-AI", LIGHT_GOLD, DARK_GOLD), ("v3_reviewed ✓", LIGHT_TEAL, TEAL)]):
        rbox(ax, x + 0.30 + vi * 1.06, y + 0.28, 0.98, 0.26, fc=vbg, ec=BORDER, lw=0.8, r=0.06, z=4)
        ax.text(x + 0.30 + vi * 1.06 + 0.49, y + 0.41, vlbl, fontsize=7.2, fontweight="bold", color=vfg, ha="center", va="center", zorder=5)

    # Margin comment bubble
    rbox(ax, x + 3.74, y + 0.56, 1.86, 1.12, fc=LIGHT_GOLD, ec=GOLD, lw=1.1, r=0.08, z=4)
    arrow(ax, x + 3.28, body_top - 0.90, x + 3.72, y + 1.18, color=GOLD, lw=1.5, ms=10, z=4)
    ax.text(x + 3.86, y + 1.44, "Author Comment", fontsize=8, fontweight="bold", color=DARK_GOLD, zorder=5)
    ax.text(x + 3.86, y + 1.08, "Edited AI copyedit\nback to original\nparticipant term.", fontsize=7.8, color=INK, va="center", zorder=5)

    # --- 3. PREREGISTRATION & ARCHIVAL REPOSITORIES UI ---
    x, y = positions[2]
    body_top = draw_window_chrome(ax, x, y, w, h, "3. Preregistration & Archival Repos", TEAL)
    items = [
        ("OSF Registries", "Timestamped AI preregistration", "LOCKED", GARNET, LIGHT_GARNET),
        ("FSU OneDrive / SharePoint", "Active files + version history", "ACTIVE", SLATE, LIGHT_SLATE),
        ("Zenodo / FSU DigiNole", "Frozen archive & citable DOI", "v1 → v2 • DOI", TEAL, LIGHT_TEAL),
    ]
    for idx, (fname, fdesc, badge, bcol, bbg) in enumerate(items):
        iy = body_top - 0.48 - idx * 0.54
        rbox(ax, x + 0.18, iy - 0.14, w - 0.36, 0.44, fc=LIGHT_BG if idx % 2 else WHITE, ec=BORDER, lw=0.8, r=0.06, z=3)
        ax.add_patch(Circle((x + 0.42, iy + 0.08), 0.11, fc=bcol, ec="none", zorder=4))
        ax.text(x + 0.64, iy + 0.14, fname, fontsize=8.5, fontweight="bold", color=INK, va="center", zorder=4)
        ax.text(x + 0.64, iy - 0.04, fdesc, fontsize=7.6, color=MUTED, va="center", zorder=4)
        rbox(ax, x + 4.10, iy - 0.05, 1.36, 0.26, fc=bbg, ec=bcol, lw=0.9, r=0.08, z=4)
        ax.text(x + 4.78, iy + 0.08, badge, fontsize=7.3, fontweight="bold", color=bcol, ha="center", va="center", zorder=5)

    ax.text(x + 0.22, y + 0.14, "Note: OSF Projects sunset Nov 2026 — use Registries + Zenodo / DigiNole", fontsize=7.7, fontweight="bold", color=TEAL, va="center", zorder=4)

    # --- 4. LAB NOTEBOOKS & QUALITATIVE MEMOS UI ---
    x, y = positions[3]
    body_top = draw_window_chrome(ax, x, y, w, h, "4. Lab Notebooks & Qualitative Audit Trails", SLATE)
    # Left page: highlighted passage
    rbox(ax, x + 0.18, y + 0.18, 2.75, 1.72, fc=LIGHT_BG, ec=BORDER, lw=0.9, r=0.06, z=3)
    ax.text(x + 0.30, body_top - 0.30, "Transcript / Bench Note", fontsize=8.2, fontweight="bold", color=SLATE, zorder=4)
    for li, lw_val in enumerate([2.35, 2.10, 2.40, 1.85, 2.20]):
        ly = body_top - 0.58 - li * 0.24
        if li in (1, 2):
            ax.add_patch(Rectangle((x + 0.28, ly - 0.07), lw_val, 0.16, fc="#FDE68A", ec="none", alpha=0.75, zorder=3))
        ax.plot([x + 0.32, x + 0.32 + lw_val - 0.1], [ly, ly], color=MUTED if li not in (1, 2) else INK, lw=2.2, solid_capstyle="round", zorder=4)

    # Right sticky card: Analytic Memo
    rbox(ax, x + 3.12, y + 0.28, 2.48, 1.54, fc=LIGHT_SLATE, ec=SLATE, lw=1.1, r=0.08, z=4)
    ax.text(x + 3.26, y + 1.56, "Analytic Memo", fontsize=8.8, fontweight="bold", color=SLATE, zorder=5)
    ax.text(x + 3.26, y + 1.24, "AI code:  'Social isolation'", fontsize=8.0, color=MUTED, zorder=5)
    ax.text(x + 3.26, y + 0.96, "Human:  'Transport barrier'", fontsize=8.0, fontweight="bold", color=GARNET, zorder=5)
    rbox(ax, x + 3.26, y + 0.42, 2.20, 0.34, fc=WHITE, ec=TEAL, lw=0.9, r=0.06, z=5)
    ax.text(x + 4.36, y + 0.59, "Decision rationale saved ✓", fontsize=7.8, fontweight="bold", color=TEAL, ha="center", va="center", zorder=6)

    save_canvas(fig, "g4_ui_mockups.png")


# ---------------------------------------------------------------------------
# Graphic 5: Slide 5 — Agentic AI Fan-Out + Git Branch Rail & Red/Green Diff
# ---------------------------------------------------------------------------

def render_g5_git_agentic():
    fig, ax = make_canvas(12.03, 4.88)

    # === LEFT PANEL: Chat (1->1) vs Agentic (1->Many) ===
    rbox(ax, 0.04, 0.06, 5.10, 4.76, fc=LIGHT_BG, ec=BORDER, lw=1.1, r=0.10, z=1)
    rbox(ax, 0.04, 4.34, 5.10, 0.48, fc=GARNET, ec="none", r=0.08, z=2)
    ax.add_patch(Rectangle((0.04, 4.34), 5.10, 0.20, fc=GARNET, ec="none", zorder=2))
    ax.text(0.24, 4.58, "Why Manual Logs Break with Agentic AI", fontsize=11, fontweight="bold", color=WHITE, va="center", zorder=3)

    # Top box: Chat AI (1 -> 1)
    rbox(ax, 0.24, 2.74, 4.70, 1.40, fc=WHITE, ec=BORDER, lw=1.0, r=0.08, z=2)
    ax.text(0.40, 3.92, "Chat AI", fontsize=9.8, fontweight="bold", color=SLATE, va="center", zorder=3)
    rbox(ax, 3.16, 3.76, 1.62, 0.30, fc=LIGHT_TEAL, ec="none", r=0.08, z=3)
    ax.text(3.97, 3.91, "Manual log works ✓", fontsize=7.8, fontweight="bold", color=TEAL, ha="center", va="center", zorder=4)

    # 1 Chat -> 1 Doc visual
    rbox(ax, 0.52, 3.00, 1.12, 0.56, fc=LIGHT_SLATE, ec=SLATE, lw=1.2, r=0.10, z=3)
    ax.text(1.08, 3.28, "Chat", fontsize=9, fontweight="bold", color=SLATE, ha="center", va="center", zorder=4)
    arrow(ax, 1.72, 3.28, 3.30, 3.28, color=SLATE, lw=2.2, ms=14, z=3)
    ax.text(2.51, 3.44, "copy-paste", fontsize=8, color=MUTED, ha="center", zorder=4)
    draw_doc_icon(ax, 3.78, 3.28, w=0.44, h=0.54, fc=WHITE, ec=SLATE, z=4)
    ax.text(4.12, 3.28, "1 Doc", fontsize=8.8, fontweight="bold", color=INK, va="center", ha="left", zorder=4)

    # Bottom box: Agentic AI (1 -> 5 files)
    rbox(ax, 0.24, 0.26, 4.70, 2.28, fc=LIGHT_GARNET, ec=GARNET, lw=1.3, r=0.08, z=2)
    ax.text(0.40, 2.30, "Agentic AI  (Claude Code, Replit, Cursor)", fontsize=9.5, fontweight="bold", color=GARNET, va="center", zorder=3)

    # Agent hub circle
    ax.add_patch(Circle((1.08, 1.24), 0.44, fc=GARNET, ec=WHITE, lw=2.2, zorder=4))
    ax.text(1.08, 1.24, "AI\nAgent", fontsize=9, fontweight="bold", color=WHITE, ha="center", va="center", zorder=5)

    files = ["clean.py", "model.R", "fig1.png", "data.csv", "notes.md"]
    fys = np.linspace(1.94, 0.54, 5)
    for fn, fy in zip(files, fys):
        arrow(ax, 1.54, 1.24, 3.00, fy, color=GARNET, lw=1.6, ms=10, z=3)
        rbox(ax, 3.06, fy - 0.14, 1.66, 0.28, fc=WHITE, ec=GARNET, lw=0.9, r=0.05, z=4)
        ax.text(3.89, fy, fn, fontsize=8.2, fontweight="bold", color=INK, ha="center", va="center", zorder=5)

    rbox(ax, 0.40, 0.40, 2.10, 0.30, fc=SOFT_RED, ec="#DFAAAA", lw=0.9, r=0.08, z=4)
    ax.text(1.45, 0.55, "Manual logs fall behind !", fontsize=7.8, fontweight="bold", color=RED_INK, ha="center", va="center", zorder=5)

    # === RIGHT PANEL: Git Branch Rail + Red/Green Diff Mockup ===
    rx = 5.40
    rw = 6.59
    rbox(ax, rx, 0.06, rw, 4.76, fc=LIGHT_SLATE, ec=BORDER, lw=1.1, r=0.10, z=1)
    rbox(ax, rx, 4.34, rw, 0.48, fc=SLATE, ec="none", r=0.08, z=2)
    ax.add_patch(Rectangle((rx, 4.34), rw, 0.20, fc=SLATE, ec="none", zorder=2))
    ax.text(rx + 0.20, 4.58, 'Git: "Track Changes" for an Entire Project Folder', fontsize=11, fontweight="bold", color=WHITE, va="center", zorder=3)

    # Top sub-card: Branch & Commit Rail
    rbox(ax, rx + 0.20, 2.42, rw - 0.40, 1.74, fc=WHITE, ec=BORDER, lw=1.0, r=0.08, z=2)
    ax.text(rx + 0.36, 3.96, "Snapshots (Commits)  &  Sandboxes (Branches)", fontsize=9.2, fontweight="bold", color=SLATE, va="center", zorder=3)

    # Main branch rail
    ym = 3.44
    yb = 2.74
    ax.plot([rx + 0.72, rx + 5.78], [ym, ym], color=SLATE, lw=3.0, zorder=3)
    # Sandbox branch curved path
    arrow(ax, rx + 1.55, ym - 0.04, rx + 2.85, yb, color=DARK_GOLD, lw=2.4, ms=12, rad=0.25, z=3)
    arrow(ax, rx + 4.35, yb, rx + 5.25, ym - 0.06, color=TEAL, lw=2.4, ms=12, rad=0.25, z=3)
    ax.plot([rx + 2.85, rx + 4.35], [yb, yb], color=DARK_GOLD, lw=2.4, zorder=3)

    # Commit nodes
    ax.add_patch(Circle((rx + 1.35, ym), 0.16, fc=SLATE, ec=WHITE, lw=2, zorder=5))
    ax.text(rx + 1.35, ym + 0.26, "1. Pre-AI", fontsize=8.2, fontweight="bold", color=SLATE, ha="center", zorder=5)

    ax.add_patch(Circle((rx + 3.60, yb), 0.16, fc=DARK_GOLD, ec=WHITE, lw=2, zorder=5))
    ax.text(rx + 3.60, yb - 0.24, "2. Agent Sandbox Edit", fontsize=8.2, fontweight="bold", color=DARK_GOLD, ha="center", zorder=5)

    draw_check(ax, rx + 5.45, ym, 0.18, bg=TEAL, fg=WHITE, z=5)
    ax.text(rx + 5.45, ym + 0.27, "3. Verified", fontsize=8.2, fontweight="bold", color=TEAL, ha="center", zorder=5)

    # Bottom sub-card: Red/Green Diff Window
    dy = 0.78
    dh = 1.48
    dtop = draw_window_chrome(ax, rx + 0.20, dy, rw - 0.40, dh, "Redlines (Diff)  —  clean_data.py", "#2F3E46", r=0.07)
    # Red removed line
    ax.add_patch(Rectangle((rx + 0.28, dtop - 0.44), rw - 0.56, 0.34, fc=SOFT_RED, ec="none", zorder=3))
    ax.text(rx + 0.40, dtop - 0.27, '-  df = df[df["score"] > 0]               # original', fontsize=8.3, family="monospace", color=RED_INK, va="center", zorder=4)
    # Green added line
    ax.add_patch(Rectangle((rx + 0.28, dtop - 0.84), rw - 0.56, 0.34, fc=SOFT_GREEN, ec="none", zorder=3))
    ax.text(rx + 0.40, dtop - 0.67, '+  df = df[df["score"].between(1, 5)]     # AI edit ✓', fontsize=8.3, family="monospace", color=GREEN_INK, va="center", zorder=4)
    ax.text(rx + 0.40, dtop - 1.02, "Every line changed across every file — reviewed before accepting", fontsize=7.8, style="italic", color=MUTED, va="center", zorder=4)

    # Point-and-click accessibility pill strip
    rbox(ax, rx + 0.20, 0.22, rw - 0.40, 0.42, fc=LIGHT_TEAL, ec=TEAL, lw=1.0, r=0.10, z=3)
    ax.text(
        rx + rw / 2,
        0.43,
        "No command line needed:   GitHub Desktop   •   VS Code   •   GitHub → Zenodo (DOI)",
        fontsize=8.6,
        fontweight="bold",
        color=TEAL,
        ha="center",
        va="center",
        zorder=4,
    )

    save_canvas(fig, "g5_git_agentic.png")


# ---------------------------------------------------------------------------
# Graphic 6: Slide 6 — STEM Literature Spotlight (Sharpton 2026 & Bridgeford 2026)
# ---------------------------------------------------------------------------

def render_g6_stem_lit():
    fig, ax = make_canvas(12.03, 4.55)

    # LEFT: GitHub Repo Tree UI Mockup
    body_top = draw_window_chrome(ax, 0.05, 0.12, 5.75, 4.32, "SharptonLab / PromptLab  (GitHub)", SLATE, r=0.10)
    # Branch pill
    rbox(ax, 0.28, body_top - 0.44, 1.35, 0.28, fc=LIGHT_SLATE, ec=BORDER, lw=0.8, r=0.06, z=3)
    ax.text(0.95, body_top - 0.30, "branch: main", fontsize=8, fontweight="bold", color=SLATE, ha="center", va="center", zorder=4)
    rbox(ax, 3.85, body_top - 0.44, 1.72, 0.28, fc=LIGHT_TEAL, ec=TEAL, lw=0.8, r=0.06, z=3)
    ax.text(4.71, body_top - 0.30, "42 verified commits", fontsize=8, fontweight="bold", color=TEAL, ha="center", va="center", zorder=4)

    tree = [
        ("scripts/pipeline.py", "AI-assisted analysis code", SLATE),
        ("prompts/prompt_log.md", "Exact model, date & prompts", GARNET),
        ("tests/benchmark_test.py", "Synthetic ground-truth checks", TEAL),
        (".git / commit diffs", "Incremental safety-net snapshots", DARK_GOLD),
    ]
    for i, (path_txt, desc, col) in enumerate(tree):
        ty = body_top - 0.98 - i * 0.78
        rbox(ax, 0.28, ty - 0.16, 5.30, 0.62, fc=LIGHT_BG if i % 2 else WHITE, ec=BORDER, lw=0.9, r=0.07, z=3)
        rbox(ax, 0.28, ty - 0.16, 0.10, 0.62, fc=col, ec="none", r=0.02, z=4)
        ax.text(0.54, ty + 0.22, path_txt, fontsize=9.5, fontweight="bold", family="monospace", color=col, va="center", zorder=4)
        ax.text(0.54, ty - 0.02, desc, fontsize=8.4, color=MUTED, va="center", zorder=4)

    # CENTER ARROW
    arrow(ax, 5.92, 2.28, 6.62, 2.28, color=GOLD, lw=3.6, ms=20, z=4)
    ax.text(6.27, 2.58, "Audit &\nVerify", fontsize=8.8, fontweight="bold", color=DARK_GOLD, ha="center", va="bottom", zorder=4)

    # RIGHT: Scientific Validation Panel
    rx = 6.74
    rw = 5.24
    rbox(ax, rx, 0.12, rw, 4.32, fc=WHITE, ec=BORDER, lw=1.2, r=0.10, z=2)
    rbox(ax, rx, 3.92, rw, 0.52, fc=TEAL, ec="none", r=0.08, z=3)
    ax.add_patch(Rectangle((rx, 3.92), rw, 0.20, fc=TEAL, ec="none", zorder=3))
    ax.text(rx + 0.22, 4.18, "What Makes STEM AI Auditable", fontsize=11, fontweight="bold", color=WHITE, va="center", zorder=4)

    checks = [
        ("Versioned Prompt Archive", "Sharpton et al. (2026) — PromptLab", GARNET),
        ("Git Commits as Safety Nets", "Bridgeford et al. (2026) — Revert bad AI edits", SLATE),
        ("Independent Test Verification", "Benchmark scripts confirm scientific accuracy", TEAL),
    ]
    for i, (ct, cs, cc) in enumerate(checks):
        cy = 3.22 - i * 0.94
        rbox(ax, rx + 0.22, cy - 0.28, rw - 0.44, 0.78, fc=LIGHT_BG, ec=BORDER, lw=0.8, r=0.08, z=3)
        draw_check(ax, rx + 0.56, cy + 0.11, 0.19, bg=cc, fg=WHITE, z=5)
        ax.text(rx + 0.88, cy + 0.22, ct, fontsize=10, fontweight="bold", color=INK, va="center", zorder=4)
        ax.text(rx + 0.88, cy - 0.06, cs, fontsize=8.5, color=MUTED, va="center", zorder=4)

    # Mini synthetic pass bar at bottom
    rbox(ax, rx + 0.22, 0.28, rw - 0.44, 0.52, fc=LIGHT_TEAL, ec=TEAL, lw=1.0, r=0.08, z=3)
    ax.text(rx + 0.38, 0.54, "Validation Suite:", fontsize=8.5, fontweight="bold", color=TEAL, va="center", zorder=4)
    rbox(ax, rx + 1.88, 0.42, 2.20, 0.24, fc=TEAL, ec="none", r=0.06, z=4)
    ax.text(rx + 4.22, 0.54, "PASS ✓", fontsize=8.8, fontweight="bold", color=TEAL, va="center", zorder=4)

    save_canvas(fig, "g6_stem_lit.png")


# ---------------------------------------------------------------------------
# Graphic 7: Slide 7 — Humanities Literature Spotlight (Humphries 2025 & Ma 2025)
# ---------------------------------------------------------------------------

def render_g7_humanities_lit():
    fig, ax = make_canvas(12.03, 4.55)

    # TOP SECTION: 4-Stage Visual Archival Transcription Workflow
    rbox(ax, 0.04, 1.52, 11.95, 2.96, fc=LIGHT_BG, ec=BORDER, lw=1.1, r=0.10, z=1)
    ax.text(0.28, 4.20, "Archival Transcription Workflow  —  Humphries et al. (2025), Historical Methods", fontsize=10.5, fontweight="bold", color=GARNET, va="center", zorder=3)

    box_w = 2.48
    gap = 0.50
    bx_list = [0.28 + i * (box_w + gap) for i in range(4)]
    by, bh = 1.74, 2.18

    # Arrows between stages
    for i in range(3):
        arrow(ax, bx_list[i] + box_w + 0.06, by + bh / 2, bx_list[i + 1] - 0.06, by + bh / 2, color=GOLD, lw=3.0, ms=16, z=4)

    # Stage 1: Handwritten archival scan graphic
    x0 = bx_list[0]
    rbox(ax, x0, by, box_w, bh, fc=WHITE, ec=BORDER, lw=1.1, r=0.09, z=2)
    rbox(ax, x0 + 0.50, by + 0.72, 1.48, 1.24, fc=LIGHT_GOLD, ec=GOLD, lw=1.2, r=0.05, z=3)
    # Wavy cursive-like strokes
    tx = np.linspace(x0 + 0.65, x0 + 1.82, 40)
    for row_i in range(4):
        ty = by + 1.72 - row_i * 0.26 + 0.03 * np.sin(tx * 18 + row_i)
        ax.plot(tx, ty, color=DARK_GOLD, lw=1.5, alpha=0.85, zorder=4)
    ax.text(x0 + box_w / 2, by + 0.44, "1. Primary Scan", fontsize=10, fontweight="bold", color=INK, ha="center", zorder=4)
    ax.text(x0 + box_w / 2, by + 0.18, "18th–19th c. manuscript", fontsize=8.3, color=MUTED, ha="center", zorder=4)

    # Stage 2: Logged LLM Pass
    x1 = bx_list[1]
    rbox(ax, x1, by, box_w, bh, fc=WHITE, ec=GARNET, lw=1.2, r=0.09, z=2)
    rbox(ax, x1 + 0.24, by + 0.80, box_w - 0.48, 1.12, fc=LIGHT_GARNET, ec=GARNET, lw=0.9, r=0.07, z=3)
    ax.text(x1 + box_w / 2, by + 1.66, "Logged Prompt", fontsize=8.8, fontweight="bold", color=GARNET, ha="center", zorder=4)
    ax.text(x1 + box_w / 2, by + 1.32, '"Keep original spelling;\nmark [illegible]"', fontsize=8.0, style="italic", color=INK, ha="center", va="center", zorder=4)
    ax.text(x1 + box_w / 2, by + 0.94, "Model + Date Saved", fontsize=7.6, fontweight="bold", color=MUTED, ha="center", zorder=4)
    ax.text(x1 + box_w / 2, by + 0.44, "2. LLM Pass", fontsize=10, fontweight="bold", color=GARNET, ha="center", zorder=4)
    ax.text(x1 + box_w / 2, by + 0.18, "Transcribe + self-check", fontsize=8.3, color=MUTED, ha="center", zorder=4)

    # Stage 3: Human Ground-Truth Audit
    x2 = bx_list[2]
    rbox(ax, x2, by, box_w, bh, fc=WHITE, ec=TEAL, lw=1.2, r=0.09, z=2)
    rbox(ax, x2 + 0.24, by + 0.80, box_w - 0.48, 1.12, fc=LIGHT_TEAL, ec=TEAL, lw=0.9, r=0.07, z=3)
    draw_check(ax, x2 + 0.58, by + 1.56, 0.16, bg=TEAL, fg=WHITE, z=4)
    ax.text(x2 + 0.84, by + 1.56, "vs. Human Key", fontsize=8.5, fontweight="bold", color=TEAL, va="center", zorder=4)
    ax.text(x2 + 0.40, by + 1.16, "• Flag modernization\n• Catch hallucinations", fontsize=8.0, color=INK, va="center", zorder=4)
    ax.text(x2 + box_w / 2, by + 0.44, "3. Scholar Audit", fontsize=10, fontweight="bold", color=TEAL, ha="center", zorder=4)
    ax.text(x2 + box_w / 2, by + 0.18, "Primary-source check", fontsize=8.3, color=MUTED, ha="center", zorder=4)

    # Stage 4: Verified Metrics & Record
    x3 = bx_list[3]
    rbox(ax, x3, by, box_w, bh, fc=GARNET, ec=GARNET, lw=1.2, r=0.09, z=2)
    ax.text(x3 + box_w / 2, by + 1.66, "1.8% CER", fontsize=15.5, fontweight="bold", color=GOLD, ha="center", va="center", zorder=4)
    ax.text(x3 + box_w / 2, by + 1.24, "3.5% WER", fontsize=12.5, fontweight="bold", color=WHITE, ha="center", va="center", zorder=4)
    rbox(ax, x3 + 0.30, by + 0.78, box_w - 0.60, 0.28, fc=DARK_GARNET, ec=GOLD, lw=0.8, r=0.08, z=3)
    ax.text(x3 + box_w / 2, by + 0.92, "Error Rate Reported ✓", fontsize=7.6, fontweight="bold", color=GOLD, ha="center", va="center", zorder=4)
    ax.text(x3 + box_w / 2, by + 0.44, "4. Transparent Record", fontsize=9.8, fontweight="bold", color=WHITE, ha="center", zorder=4)
    ax.text(x3 + box_w / 2, by + 0.18, "Open prompts + accuracy", fontsize=8.2, color=LIGHT_GARNET, ha="center", zorder=4)

    # BOTTOM SECTION: Ma, Zhang & Wisnicki (2025) Disclosure Gap Visual
    rbox(ax, 0.04, 0.08, 11.95, 1.24, fc=WHITE, ec=BORDER, lw=1.1, r=0.10, z=2)
    rbox(ax, 0.04, 0.08, 0.12, 1.24, fc=DARK_GOLD, ec="none", r=0.02, z=3)
    ax.text(0.34, 1.02, "The Humanities Disclosure Gap  —  Ma, Zhang & Wisnicki (2025)", fontsize=10, fontweight="bold", color=DARK_GOLD, va="center", zorder=4)

    # Two visual conceptual progress bars
    ax.text(0.34, 0.66, "Actual DH AI Use", fontsize=8.6, fontweight="bold", color=INK, va="center", zorder=4)
    rbox(ax, 2.05, 0.56, 5.40, 0.22, fc=LIGHT_GARNET, ec="none", r=0.06, z=3)
    rbox(ax, 2.05, 0.56, 4.35, 0.22, fc=GARNET, ec="none", r=0.06, z=4)
    ax.text(6.55, 0.67, "Growing rapidly", fontsize=8, fontweight="bold", color=GARNET, va="center", zorder=4)

    ax.text(0.34, 0.30, "Formal Disclosure", fontsize=8.6, fontweight="bold", color=INK, va="center", zorder=4)
    rbox(ax, 2.05, 0.20, 5.40, 0.22, fc=LIGHT_SLATE, ec="none", r=0.06, z=3)
    rbox(ax, 2.05, 0.20, 1.45, 0.22, fc=SLATE, ec="none", r=0.06, z=4)
    ax.text(3.65, 0.31, "Trails behind", fontsize=8, fontweight="bold", color=SLATE, va="center", zorder=4)

    # Fix badge on right
    rbox(ax, 8.15, 0.24, 3.60, 0.90, fc=LIGHT_TEAL, ec=TEAL, lw=1.1, r=0.09, z=3)
    ax.text(9.95, 0.84, "Simple Humanities Fix", fontsize=9.2, fontweight="bold", color=TEAL, ha="center", va="center", zorder=4)
    ax.text(9.95, 0.48, "Named Docs snapshots +\npreface / footnote note", fontsize=8.4, color=INK, ha="center", va="center", zorder=4)

    save_canvas(fig, "g7_humanities_lit.png")


# ---------------------------------------------------------------------------
# Graphic 8: Slide 8 — Social Sciences Literature Spotlight (Than et al. 2025)
# ---------------------------------------------------------------------------

def render_g8_socsci_lit():
    fig, ax = make_canvas(12.03, 4.55)

    # LEFT PANEL: Hybrid Human + LLM Qualitative Coding Diagram
    rbox(ax, 0.04, 0.12, 5.85, 4.32, fc=LIGHT_BG, ec=BORDER, lw=1.1, r=0.10, z=1)
    rbox(ax, 0.04, 3.92, 5.85, 0.52, fc=TEAL, ec="none", r=0.08, z=2)
    ax.add_patch(Rectangle((0.04, 3.92), 5.85, 0.20, fc=TEAL, ec="none", zorder=2))
    ax.text(0.24, 4.18, "Hybrid Qualitative Coding Workflow", fontsize=11, fontweight="bold", color=WHITE, va="center", zorder=3)

    # Input: Text Corpus
    rbox(ax, 0.26, 1.56, 1.38, 1.28, fc=WHITE, ec=SLATE, lw=1.2, r=0.08, z=3)
    draw_doc_icon(ax, 0.95, 2.34, w=0.40, h=0.50, fc=LIGHT_SLATE, ec=SLATE, z=4)
    ax.text(0.95, 1.80, "Text\nCorpus", fontsize=8.8, fontweight="bold", color=SLATE, ha="center", va="center", zorder=4)

    # Split arrows
    arrow(ax, 1.66, 2.40, 2.18, 3.05, color=GARNET, lw=2.2, ms=13, z=3)
    arrow(ax, 1.66, 2.00, 2.18, 1.35, color=SLATE, lw=2.2, ms=13, z=3)

    # Top lane: Human Hand-Coding
    rbox(ax, 2.22, 2.66, 2.10, 0.96, fc=LIGHT_GARNET, ec=GARNET, lw=1.2, r=0.08, z=3)
    ax.text(3.27, 3.30, "Human Coders", fontsize=9.5, fontweight="bold", color=GARNET, ha="center", va="center", zorder=4)
    ax.text(3.27, 2.94, "Gold-standard\ncodebook", fontsize=8.2, color=INK, ha="center", va="center", zorder=4)

    # Bottom lane: LLM Coding
    rbox(ax, 2.22, 0.78, 2.10, 1.02, fc=LIGHT_SLATE, ec=SLATE, lw=1.2, r=0.08, z=3)
    ax.text(3.27, 1.48, "LLMs Benchmarked", fontsize=9.3, fontweight="bold", color=SLATE, ha="center", va="center", zorder=4)
    ax.text(3.27, 1.08, "GPT-4 • Llama 3 • Gemma\n(archived prompts)", fontsize=7.9, color=INK, ha="center", va="center", zorder=4)

    # Converge to Agreement Audit
    arrow(ax, 4.34, 3.05, 4.74, 2.44, color=GARNET, lw=2.2, ms=13, z=3)
    arrow(ax, 4.34, 1.35, 4.74, 1.96, color=SLATE, lw=2.2, ms=13, z=3)

    rbox(ax, 4.76, 1.50, 0.96, 1.40, fc=TEAL, ec="none", r=0.10, z=4)
    draw_check(ax, 5.24, 2.48, 0.19, bg=WHITE, fg=TEAL, z=5)
    ax.text(5.24, 1.92, "ICR\nAudit", fontsize=9.5, fontweight="bold", color=WHITE, ha="center", va="center", zorder=5)

    # Bottom caption inside left panel
    ax.text(2.96, 0.36, "Human coders define categories & validate every model pass", fontsize=8.4, style="italic", color=MUTED, ha="center", va="center", zorder=4)

    # RIGHT PANEL: Conceptual Reliability Bar Chart + OSF Replication Package
    rx = 6.14
    rw = 5.85
    rbox(ax, rx, 0.12, rw, 4.32, fc=WHITE, ec=BORDER, lw=1.2, r=0.10, z=2)
    ax.text(rx + 0.24, 4.14, "Code-by-Code Agreement Check (Illustrative)", fontsize=10, fontweight="bold", color=INK, va="center", zorder=4)

    # Mini grouped bar chart drawn cleanly in data coordinates
    base_y = 1.88
    chart_h = 1.75
    ax.plot([rx + 0.55, rx + rw - 0.30], [base_y, base_y], color=BORDER, lw=1.2, zorder=3)
    # Dashed target threshold line (0.80)
    thresh_y = base_y + 0.80 * chart_h
    ax.plot([rx + 0.55, rx + rw - 0.30], [thresh_y, thresh_y], color=DARK_GOLD, lw=1.3, ls="--", zorder=4)
    ax.text(rx + rw - 0.32, thresh_y + 0.08, "Target threshold", fontsize=7.6, fontweight="bold", color=DARK_GOLD, ha="right", zorder=5)

    themes = [
        ("Theme A", 0.88, 0.85),
        ("Theme B", 0.84, 0.81),
        ("Theme C\n(nuanced)", 0.82, 0.54),
    ]
    bar_w = 0.44
    for ti, (tname, h_val, l_val) in enumerate(themes):
        gx = rx + 1.05 + ti * 1.58
        ax.add_patch(Rectangle((gx - bar_w - 0.04, base_y), bar_w, h_val * chart_h, fc=GARNET, ec="none", zorder=4))
        ax.add_patch(Rectangle((gx + 0.04, base_y), bar_w, l_val * chart_h, fc=TEAL if l_val >= 0.80 else "#D98A4E", ec="none", zorder=4))
        ax.text(gx, base_y - 0.14, tname, fontsize=8.2, fontweight="bold", color=INK, ha="center", va="top", zorder=4)
        if l_val < 0.80:
            ax.text(gx + 0.26, base_y + l_val * chart_h + 0.06, "Human\nreview!", fontsize=7.4, fontweight="bold", color=RED_INK, ha="center", va="bottom", zorder=5)

    # Legend
    ax.add_patch(Rectangle((rx + 0.60, 3.74), 0.20, 0.14, fc=GARNET, ec="none", zorder=4))
    ax.text(rx + 0.88, 3.81, "Human–Human", fontsize=8, color=INK, va="center", zorder=4)
    ax.add_patch(Rectangle((rx + 2.30, 3.74), 0.20, 0.14, fc=TEAL, ec="none", zorder=4))
    ax.text(rx + 2.58, 3.81, "Human–LLM (pass)", fontsize=8, color=INK, va="center", zorder=4)
    ax.add_patch(Rectangle((rx + 4.18, 3.74), 0.20, 0.14, fc="#D98A4E", ec="none", zorder=4))
    ax.text(rx + 4.46, 3.81, "Flagged", fontsize=8, color=INK, va="center", zorder=4)

    # OSF Replication Package Strip at Bottom Right
    rbox(ax, rx + 0.22, 0.28, rw - 0.44, 1.02, fc=LIGHT_TEAL, ec=TEAL, lw=1.2, r=0.09, z=3)
    ax.text(rx + 0.40, 1.04, "Open Replication Package:  osf.io/wg82k", fontsize=9.6, fontweight="bold", color=TEAL, va="center", zorder=4)
    chips = ["Codebook", "Prompts", "Scripts", "Agreement"]
    for ci, ch in enumerate(chips):
        rbox(ax, rx + 0.40 + ci * 1.28, 0.44, 1.16, 0.38, fc=WHITE, ec=TEAL, lw=0.9, r=0.08, z=4)
        ax.text(rx + 0.40 + ci * 1.28 + 0.58, 0.63, ch, fontsize=8.3, fontweight="bold", color=TEAL, ha="center", va="center", zorder=5)

    save_canvas(fig, "g8_socsci_lit.png")


# ---------------------------------------------------------------------------
# Graphic 9: Slide 9 — Four Visual Habit Medallions
# ---------------------------------------------------------------------------

def render_g9_habits_strip():
    fig, ax = make_canvas(12.03, 2.75)

    habits = [
        (GARNET, "1. Decide Day 1", "Set boundaries early", "flag"),
        (SLATE, "2. Match the Tool", "Docs / Cloud  or  Git", "branch"),
        (TEAL, "3. Log Verification", "Human check > prompt", "shield"),
        (DARK_GOLD, "4. Keep Trail Ready", "Easy disclosure later", "share"),
    ]
    cw = 2.80
    gap = 0.24
    for i, (col, title, sub, icon) in enumerate(habits):
        cx = 0.05 + i * (cw + gap)
        rbox(ax, cx, 0.08, cw, 2.58, fc=WHITE, ec=BORDER, lw=1.1, r=0.10, z=2)
        rbox(ax, cx, 2.54, cw, 0.12, fc=col, ec="none", r=0.02, z=3)

        # Medallion
        mx, my = cx + cw / 2, 1.72
        ax.add_patch(Circle((mx, my), 0.56, fc=col, ec="none", alpha=0.12, zorder=2))
        ax.add_patch(Circle((mx, my), 0.46, fc=col, ec=WHITE, lw=2.0, zorder=3))

        if icon == "flag":
            ax.plot([mx - 0.14, mx - 0.14], [my - 0.22, my + 0.22], color=WHITE, lw=2.6, solid_capstyle="round", zorder=4)
            pts = [(mx - 0.14, my + 0.22), (mx + 0.22, my + 0.11), (mx - 0.14, my - 0.02)]
            ax.add_patch(Polygon(pts, closed=True, fc=GOLD, ec=WHITE, lw=1.2, zorder=4))
        elif icon == "branch":
            ax.plot([mx - 0.16, mx - 0.16], [my - 0.20, my + 0.20], color=WHITE, lw=2.4, zorder=4)
            ax.plot([mx - 0.16, mx + 0.16], [my - 0.04, my + 0.12], color=GOLD, lw=2.4, zorder=4)
            for bx, by_ in [(-0.16, 0.20), (-0.16, -0.20), (0.16, 0.12)]:
                ax.add_patch(Circle((mx + bx, my + by_), 0.075, fc=WHITE, ec="none", zorder=5))
        elif icon == "shield":
            pts = [(mx, my + 0.25), (mx + 0.22, my + 0.16), (mx + 0.18, my - 0.08),
                   (mx, my - 0.25), (mx - 0.18, my - 0.08), (mx - 0.22, my + 0.16)]
            ax.add_patch(Polygon(pts, closed=True, fc="none", ec=WHITE, lw=2.4, zorder=4))
            draw_check(ax, mx, my, 0.14, bg=col, fg=GOLD, z=5)
        elif icon == "share":
            ax.plot([mx - 0.16, mx + 0.16], [my, my + 0.16], color=WHITE, lw=2.2, zorder=4)
            ax.plot([mx - 0.16, mx + 0.16], [my, my - 0.16], color=WHITE, lw=2.2, zorder=4)
            for sx_, sy_ in [(-0.16, 0.0), (0.16, 0.16), (0.16, -0.16)]:
                ax.add_patch(Circle((mx + sx_, my + sy_), 0.08, fc=WHITE, ec="none", zorder=5))

        ax.text(mx, 0.80, title, fontsize=11.5, fontweight="bold", color=col, ha="center", va="center", zorder=4)
        ax.text(mx, 0.42, sub, fontsize=9.3, color=MUTED, ha="center", va="center", zorder=4)

    save_canvas(fig, "g9_habits_strip.png")


# ---------------------------------------------------------------------------
# Graphic 10: Slide 10 — 3 Visual Header Illustrations for Case Studies
# ---------------------------------------------------------------------------

def render_g10_case_icons():
    # Case 1: Vibe-coded Dashboard & Simulator
    fig, ax = make_canvas(3.60, 1.38)
    rbox(ax, 0.04, 0.04, 3.52, 1.30, fc=LIGHT_SLATE, ec="none", r=0.10, z=1)
    # Mini browser dashboard
    body_top = draw_window_chrome(ax, 0.22, 0.14, 1.88, 1.10, "simulator.app", SLATE, r=0.06)
    for bi, bh in enumerate([0.32, 0.52, 0.42, 0.60]):
        ax.add_patch(Rectangle((0.40 + bi * 0.39, 0.24), 0.24, bh, fc=TEAL if bi % 2 else GARNET, ec="none", zorder=4))
    # Code/Git diff tag on right
    rbox(ax, 2.24, 0.24, 1.14, 0.90, fc=WHITE, ec=SLATE, lw=1.0, r=0.08, z=3)
    ax.text(2.81, 0.88, "</> Replit", fontsize=8.8, fontweight="bold", color=SLATE, ha="center", zorder=4)
    ax.text(2.81, 0.54, "Vibe-coded\nlogic?", fontsize=8.0, color=GARNET, ha="center", va="center", zorder=4)
    save_canvas(fig, "g10_case1.png")

    # Case 2: Mental Health Referral Chatbot (Gemini + FDOH)
    fig, ax = make_canvas(3.60, 1.38)
    rbox(ax, 0.04, 0.04, 3.52, 1.30, fc=LIGHT_GARNET, ec="none", r=0.10, z=1)
    # Chat bubbles
    rbox(ax, 0.24, 0.72, 1.56, 0.44, fc=WHITE, ec=GARNET, lw=1.1, r=0.10, z=3)
    ax.text(1.02, 0.94, "User triage query", fontsize=8, color=INK, ha="center", va="center", zorder=4)
    rbox(ax, 0.62, 0.18, 1.56, 0.44, fc=GARNET, ec="none", r=0.10, z=3)
    ax.text(1.40, 0.40, "Gemini referral", fontsize=8, fontweight="bold", color=WHITE, ha="center", va="center", zorder=4)
    # Version drift badge
    rbox(ax, 2.34, 0.22, 1.06, 0.94, fc=WHITE, ec=DARK_GOLD, lw=1.1, r=0.08, z=3)
    ax.text(2.87, 0.90, "v1 → v2?", fontsize=9, fontweight="bold", color=DARK_GOLD, ha="center", zorder=4)
    ax.text(2.87, 0.52, "FSU +\nFDOH", fontsize=8.2, fontweight="bold", color=GARNET, ha="center", va="center", zorder=4)
    save_canvas(fig, "g10_case2.png")

    # Case 3: Elderly QoL (Mobility + Interviews + Claude Code)
    fig, ax = make_canvas(3.60, 1.38)
    rbox(ax, 0.04, 0.04, 3.52, 1.30, fc=LIGHT_TEAL, ec="none", r=0.10, z=1)
    # Agent node to scripts + composite cases
    ax.add_patch(Circle((0.76, 0.69), 0.36, fc=TEAL, ec=WHITE, lw=1.8, zorder=4))
    ax.text(0.76, 0.69, "Claude\nCode", fontsize=8, fontweight="bold", color=WHITE, ha="center", va="center", zorder=5)
    arrow(ax, 1.14, 0.80, 1.72, 0.96, color=TEAL, lw=2.0, ms=11, z=3)
    arrow(ax, 1.14, 0.58, 1.72, 0.42, color=GARNET, lw=2.0, ms=11, z=3)
    rbox(ax, 1.78, 0.76, 1.58, 0.42, fc=WHITE, ec=TEAL, lw=1.0, r=0.07, z=3)
    ax.text(2.57, 0.97, "Analytics Scripts", fontsize=8.2, fontweight="bold", color=TEAL, ha="center", va="center", zorder=4)
    rbox(ax, 1.78, 0.20, 1.58, 0.42, fc=WHITE, ec=GARNET, lw=1.0, r=0.07, z=3)
    ax.text(2.57, 0.41, "Composite Cases", fontsize=8.2, fontweight="bold", color=GARNET, ha="center", va="center", zorder=4)
    save_canvas(fig, "g10_case3.png")


def main() -> None:
    print("Rendering 300-DPI flat-vector graphics into", ASSETS_DIR)
    render_g2_memory_vs_trail()
    render_g3_lifecycle_arc()
    render_g4_ui_mockups()
    render_g5_git_agentic()
    render_g6_stem_lit()
    render_g7_humanities_lit()
    render_g8_socsci_lit()
    render_g9_habits_strip()
    render_g10_case_icons()
    print("All graphics rendered successfully.")


if __name__ == "__main__":
    main()
