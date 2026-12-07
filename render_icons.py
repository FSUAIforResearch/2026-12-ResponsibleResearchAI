"""Generate standalone crisp 64x64 SVG icon sources + high-res 512x512 transparent PNGs.

Every icon is authored with clean, minimal SVG primitives and rasterized at 8x
scale (512x512 transparent PNGs; 768x576 for 96x72) so they embed via standard
OOXML <a:blip r:embed="..."/> and import cleanly into Google Slides, Microsoft
PowerPoint (including open/edit/save round-trips), Keynote, and Quick Look.

Run via:
    uv run --with resvg-py --with segno python3 render_icons.py
"""

from __future__ import annotations

import shutil
import subprocess
from pathlib import Path

ICONS_DIR = Path(__file__).resolve().parent / "assets" / "icons"
ICONS_DIR.mkdir(parents=True, exist_ok=True)

# Public GitHub repository for this presentation's AI trail (encoded into qr_repo)
REPO_URL = "https://github.com/FSUAIforResearch/2026-12-ResponsibleResearchAI"

# FSU Creative Theme Colors
GARNET = "#782F40"
GOLD = "#CEB888"
DARK_GOLD = "#8C6D2E"
SLATE = "#415563"
TEAL = "#2B7A75"
MUTED = "#7B848C"
LIGHT_SLATE = "#EDF2F6"
BORDER = "#C8C3BC"
WHITE = "#FFFFFF"


def svg_wrap(body: str, vb_w: int = 64, vb_h: int = 64) -> str:
    return (
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {vb_w} {vb_h}" '
        f'width="{vb_w}" height="{vb_h}">\n'
        f"{body.strip()}\n"
        f"</svg>\n"
    )


ICONS: dict[str, tuple[str, int, int]] = {
    # --- Slide 2: Left Panel (Standard Research Methods, Slate) ---
    "sliders_slate": (
        f"""
        <g fill="none" stroke="{SLATE}" stroke-width="4.2" stroke-linecap="round" stroke-linejoin="round">
          <line x1="12" y1="18" x2="52" y2="18"/>
          <line x1="12" y1="32" x2="52" y2="32"/>
          <line x1="12" y1="46" x2="52" y2="46"/>
          <circle cx="25" cy="18" r="5.2" fill="{WHITE}"/>
          <circle cx="41" cy="32" r="5.2" fill="{WHITE}"/>
          <circle cx="29" cy="46" r="5.2" fill="{WHITE}"/>
        </g>
        """,
        64,
        64,
    ),
    "clipboard_slate": (
        f"""
        <g fill="none" stroke="{SLATE}" stroke-width="4.0" stroke-linecap="round" stroke-linejoin="round">
          <rect x="15" y="13" width="34" height="42" rx="5"/>
          <rect x="24" y="8" width="16" height="9" rx="3" fill="{LIGHT_SLATE}"/>
          <line x1="23" y1="28" x2="41" y2="28"/>
          <line x1="23" y1="37" x2="41" y2="37"/>
          <line x1="23" y1="46" x2="36" y2="46"/>
        </g>
        """,
        64,
        64,
    ),
    "shield_check_slate": (
        f"""
        <g fill="none" stroke="{SLATE}" stroke-width="4.0" stroke-linecap="round" stroke-linejoin="round">
          <path d="M32 9 L50 17 L48 35 C47 45 39 52 32 55 C25 52 17 45 16 35 L14 17 Z"/>
          <polyline points="23,32 29.5,38.5 42,25"/>
        </g>
        """,
        64,
        64,
    ),
    "notebook_slate": (
        f"""
        <g fill="none" stroke="{SLATE}" stroke-width="4.0" stroke-linecap="round" stroke-linejoin="round">
          <rect x="14" y="11" width="36" height="42" rx="4.5"/>
          <line x1="23" y1="11" x2="23" y2="53"/>
          <line x1="30" y1="23" x2="43" y2="23"/>
          <line x1="30" y1="32" x2="43" y2="32"/>
          <line x1="30" y1="41" x2="40" y2="41"/>
        </g>
        """,
        64,
        64,
    ),
    # --- Slide 2: Right Panel (AI-Integrated Methods, White + Gold micro-accent) ---
    "calendar_tag_white": (
        f"""
        <g fill="none" stroke="{WHITE}" stroke-width="4.2" stroke-linecap="round" stroke-linejoin="round">
          <rect x="12" y="16" width="40" height="36" rx="5.5"/>
          <line x1="12" y1="28" x2="52" y2="28"/>
          <line x1="22" y1="10" x2="22" y2="21"/>
          <line x1="42" y1="10" x2="42" y2="21"/>
          <circle cx="24" cy="40" r="3.8" fill="{GOLD}" stroke="none"/>
          <line x1="33" y1="40" x2="44" y2="40"/>
        </g>
        """,
        64,
        64,
    ),
    "prompt_bubble_white": (
        f"""
        <g fill="none" stroke="{WHITE}" stroke-width="4.2" stroke-linecap="round" stroke-linejoin="round">
          <path d="M12 16 C12 12.7 14.7 10 18 10 L46 10 C49.3 10 52 12.7 52 16 L52 38 C52 41.3 49.3 44 46 44 L27 44 L17 53 L19 44 L18 44 C14.7 44 12 41.3 12 38 Z"/>
          <line x1="21" y1="23" x2="43" y2="23"/>
          <line x1="21" y1="32" x2="36" y2="32"/>
        </g>
        """,
        64,
        64,
    ),
    "check_white": (
        f"""
        <g fill="none" stroke="{WHITE}" stroke-width="6.0" stroke-linecap="round" stroke-linejoin="round">
          <polyline points="15,33 27,45 49,20"/>
        </g>
        """,
        64,
        64,
    ),
    "check_teal": (
        f"""
        <g fill="none" stroke="{TEAL}" stroke-width="6.0" stroke-linecap="round" stroke-linejoin="round">
          <polyline points="15,33 27,45 49,20"/>
        </g>
        """,
        64,
        64,
    ),
    "folder_trail_white": (
        f"""
        <g fill="none" stroke="{WHITE}" stroke-width="4.2" stroke-linecap="round" stroke-linejoin="round">
          <path d="M10 21 C10 17.8 12.6 15 16 15 L26 15 L31 21 L48 21 C51.4 21 54 23.8 54 27 L54 45 C54 48.2 51.4 51 48 51 L16 51 C12.6 51 10 48.2 10 45 Z"/>
          <line x1="21" y1="36" x2="43" y2="36" stroke="{GOLD}" stroke-width="4.2"/>
        </g>
        """,
        64,
        64,
    ),
    # --- Slide 2: Bottom Trigger Strip (Garnet) ---
    "doc_form_garnet": (
        f"""
        <g fill="none" stroke="{GARNET}" stroke-width="4.2" stroke-linecap="round" stroke-linejoin="round">
          <rect x="16" y="10" width="32" height="44" rx="4.5"/>
          <line x1="23" y1="23" x2="41" y2="23"/>
          <line x1="23" y1="32" x2="41" y2="32"/>
          <line x1="23" y1="41" x2="36" y2="41"/>
        </g>
        """,
        64,
        64,
    ),
    "model_drift_garnet": (
        f"""
        <g fill="none" stroke-linecap="round" stroke-linejoin="round">
          <line x1="11" y1="42" x2="51" y2="42" stroke="{MUTED}" stroke-width="3.6" stroke-dasharray="6 6"/>
          <path d="M11 42 C25 42 34 37 49 18" stroke="{GARNET}" stroke-width="4.5"/>
          <circle cx="49" cy="18" r="4.8" fill="{GARNET}" stroke="none"/>
        </g>
        """,
        64,
        64,
    ),
    "team_people_garnet": (
        f"""
        <g fill="none" stroke="{GARNET}" stroke-width="4.0" stroke-linecap="round" stroke-linejoin="round">
          <circle cx="24" cy="23" r="7.2"/>
          <path d="M11 49 C11 40 16.8 36 24 36 C31.2 36 37 40 37 49"/>
          <circle cx="43" cy="26" r="5.8"/>
          <path d="M37.5 38 C40 37 42 36.8 43.5 36.8 C49.2 36.8 53 40.5 53 48"/>
        </g>
        """,
        64,
        64,
    ),
    "magnifier_garnet": (
        f"""
        <g fill="none" stroke="{GARNET}" stroke-width="4.5" stroke-linecap="round" stroke-linejoin="round">
          <circle cx="28" cy="28" r="14"/>
          <line x1="38.5" y1="38.5" x2="52" y2="52" stroke-width="5.2"/>
        </g>
        """,
        64,
        64,
    ),
    # --- Slide 3: 5-Station Lifecycle Icons (White + Gold accents) ---
    "search_white": (
        f"""
        <g fill="none" stroke="{WHITE}" stroke-width="4.6" stroke-linecap="round" stroke-linejoin="round">
          <circle cx="28" cy="28" r="14"/>
          <line x1="38.5" y1="38.5" x2="52" y2="52" stroke-width="5.4"/>
        </g>
        """,
        64,
        64,
    ),
    "funnel_white": (
        f"""
        <g fill="none" stroke="{WHITE}" stroke-width="4.2" stroke-linecap="round" stroke-linejoin="round">
          <polygon points="11,14 53,14 37,33 37,51 27,46 27,33"/>
        </g>
        """,
        64,
        64,
    ),
    "barchart_white": (
        f"""
        <g stroke-linecap="round" stroke-linejoin="round">
          <rect x="14" y="30" width="9" height="19" rx="2" fill="{WHITE}"/>
          <rect x="27.5" y="16" width="9" height="33" rx="2" fill="{WHITE}"/>
          <rect x="41" y="23" width="9" height="26" rx="2" fill="{WHITE}"/>
          <line x1="10" y1="51" x2="54" y2="51" stroke="{GOLD}" stroke-width="4.2"/>
        </g>
        """,
        64,
        64,
    ),
    "pen_doc_white": (
        f"""
        <g fill="none" stroke="{WHITE}" stroke-width="4.0" stroke-linecap="round" stroke-linejoin="round">
          <rect x="13" y="11" width="28" height="42" rx="4.5"/>
          <line x1="20" y1="23" x2="34" y2="23"/>
          <line x1="20" y1="32" x2="34" y2="32"/>
          <line x1="20" y1="41" x2="29" y2="41"/>
          <line x1="37" y1="44" x2="53" y2="22" stroke="{GOLD}" stroke-width="5.6"/>
        </g>
        """,
        64,
        64,
    ),
    "archive_box_white": (
        f"""
        <g fill="none" stroke="{WHITE}" stroke-width="4.2" stroke-linecap="round" stroke-linejoin="round">
          <rect x="10" y="14" width="44" height="11" rx="3" fill="{WHITE}"/>
          <rect x="14" y="25" width="36" height="26" rx="3.5"/>
          <line x1="25" y1="36" x2="39" y2="36" stroke="{GOLD}" stroke-width="4.6"/>
        </g>
        """,
        64,
        64,
    ),
    # --- Slides 5 & 8: Document Page Icon (Slate) ---
    "doc_page_slate": (
        f"""
        <g fill="none" stroke="{SLATE}" stroke-width="3.4" stroke-linecap="round" stroke-linejoin="round">
          <polygon points="14,8 39,8 50,19 50,56 14,56" fill="{WHITE}"/>
          <polygon points="39,8 39,19 50,19" fill="{LIGHT_SLATE}"/>
          <line x1="21" y1="28" x2="43" y2="28" stroke="{BORDER}" stroke-width="3.4"/>
          <line x1="21" y1="37" x2="43" y2="37" stroke="{BORDER}" stroke-width="3.4"/>
          <line x1="21" y1="46" x2="35" y2="46" stroke="{BORDER}" stroke-width="3.4"/>
        </g>
        """,
        64,
        64,
    ),
    # --- Slide 7: Humanities Primary Scan Manuscript Waves ---
    "manuscript_waves_gold": (
        f"""
        <g fill="none" stroke="{DARK_GOLD}" stroke-width="3.0" stroke-linecap="round">
          <path d="M8 14 Q18 8 28 14 T48 14 T68 14 T88 14"/>
          <path d="M8 29 Q18 23 28 29 T48 29 T68 29 T88 29"/>
          <path d="M8 44 Q18 38 28 44 T48 44 T68 44 T88 44"/>
          <path d="M8 59 Q18 53 28 59 T48 59 T68 59 T88 59"/>
        </g>
        """,
        96,
        72,
    ),
    # --- Slide 9: 4 Habits Icons (White + Gold accents) ---
    "flag_white": (
        f"""
        <g fill="none" stroke="{WHITE}" stroke-width="4.4" stroke-linecap="round" stroke-linejoin="round">
          <line x1="18" y1="12" x2="18" y2="52"/>
          <polygon points="18,14 48,22 18,32" fill="{WHITE}" fill-opacity="0.22"/>
        </g>
        """,
        64,
        64,
    ),
    "branch_nodes_white": (
        f"""
        <g fill="none" stroke="{WHITE}" stroke-width="4.2" stroke-linecap="round" stroke-linejoin="round">
          <line x1="21" y1="19" x2="21" y2="45"/>
          <path d="M21 43 C21 32 43 32 43 22" stroke="{GOLD}" stroke-width="4.2"/>
          <circle cx="21" cy="17" r="5.5" fill="{WHITE}"/>
          <circle cx="21" cy="47" r="5.5" fill="{WHITE}"/>
          <circle cx="43" cy="21" r="5.5" fill="{WHITE}"/>
        </g>
        """,
        64,
        64,
    ),
    "shield_check_white": (
        f"""
        <g fill="none" stroke="{WHITE}" stroke-width="4.2" stroke-linecap="round" stroke-linejoin="round">
          <path d="M32 9 L50 17 L48 35 C47 45 39 52 32 55 C25 52 17 45 16 35 L14 17 Z"/>
          <polyline points="23,32 29.5,38.5 42,25" stroke="{GOLD}" stroke-width="4.6"/>
        </g>
        """,
        64,
        64,
    ),
    "share_nodes_white": (
        f"""
        <g fill="none" stroke="{WHITE}" stroke-width="4.2" stroke-linecap="round" stroke-linejoin="round">
          <line x1="22" y1="30" x2="41" y2="18"/>
          <line x1="22" y1="34" x2="41" y2="46"/>
          <circle cx="19" cy="32" r="6" fill="{WHITE}"/>
          <circle cx="44" cy="16" r="6" fill="{WHITE}"/>
          <circle cx="44" cy="48" r="6" fill="{WHITE}"/>
        </g>
        """,
        64,
        64,
    ),
}


def render_png_icon(svg_path: Path, png_path: Path, vb_w: int, vb_h: int) -> None:
    scale = 8  # 512x512 (or 768x576 for 96x72) — 700-2500+ DPI at slide icon sizes
    out_w, out_h = vb_w * scale, vb_h * scale
    try:
        import resvg_py  # type: ignore

        png_bytes = resvg_py.svg_to_bytes(
            svg_string=svg_path.read_text(encoding="utf-8"),
            width=out_w,
            height=out_h,
        )
        png_path.write_bytes(png_bytes)
        return
    except ImportError:
        pass

    inkscape = shutil.which("inkscape") or ("/opt/homebrew/bin/inkscape" if Path("/opt/homebrew/bin/inkscape").exists() else None)
    if inkscape:
        subprocess.run(
            [inkscape, str(svg_path), "--export-type=png", f"--export-filename={png_path}", f"-w={out_w}", f"-h={out_h}"],
            check=True,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
        return

    raise RuntimeError("Need either `resvg-py` (`uv run --with resvg-py`) or `inkscape` to generate PNG icons.")


def render_qr_code(url: str, name: str = "qr_repo") -> None:
    """Generate crisp pixel-exact SVG + high-res PNG QR code for the public Git repo."""
    try:
        import segno  # type: ignore
    except ImportError as exc:
        raise RuntimeError(
            "Need `segno` (`uv run --with resvg-py --with segno python3 render_icons.py`) to generate the QR code."
        ) from exc

    qr = segno.make(url, error="m")
    svg_path = ICONS_DIR / f"{name}.svg"
    png_path = ICONS_DIR / f"{name}.png"
    # High-contrast dark ink on crisp white with border=2 quiet zone for room-distance scanning
    qr.save(str(svg_path), scale=12, border=2, dark="#1A1D20", light="#FFFFFF")
    qr.save(str(png_path), scale=16, border=2, dark="#1A1D20", light="#FFFFFF")


def main() -> None:
    print(f"Rendering {len(ICONS)} standalone SVG sources + 512x512 transparent PNG icons into {ICONS_DIR}")
    for name, (body, vb_w, vb_h) in ICONS.items():
        svg_path = ICONS_DIR / f"{name}.svg"
        png_path = ICONS_DIR / f"{name}.png"
        svg_path.write_text(svg_wrap(body, vb_w, vb_h), encoding="utf-8")
        render_png_icon(svg_path, png_path, vb_w, vb_h)
    render_qr_code(REPO_URL, "qr_repo")
    print(f"Generated {len(ICONS)} icon pairs + qr_repo QR code ({REPO_URL}) successfully.")


if __name__ == "__main__":
    main()
