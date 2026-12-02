# Responsible Use of AI in Research — Process & AI-Integrated Methods

Materials for Mike's 10-minute segment (**Process of Research & AI-Integrated Methods**) and afternoon think-pair-share case study facilitation for the **Responsible Use of AI in Research** workshop (Dec 7, 2026).

In keeping with the presentation's own core message, this repository tracks the source scripts, facilitator notes, and chronological AI planning artifacts in Git while excluding large generated binaries (`Slidedeck_Mike.pptx`, `assets/`, `planning/slides_preview/`).

## Repository Contents

| Path | Purpose |
| :--- | :--- |
| [initial_instructions.md](./initial_instructions.md) | Workshop run-of-show and facilitator topic assignments |
| [Slidedeck.pptx](./Slidedeck.pptx) | Base FSU Creative Theme PowerPoint template (kept intact; used as input by `build_mike_deck.py`) |
| [render_icons.py](./render_icons.py) | Generates 24 standalone 64×64 vector SVG icons (plus transparent PNG fallbacks) into `assets/icons/` for OOXML `<asvg:svgBlip>` embedding |
| [build_mike_deck.py](./build_mike_deck.py) | Assembles the 10-slide fully editable PowerPoint deck (`Slidedeck_Mike.pptx`) using native PowerPoint shapes, connectors, FSU theme color bindings, embedded SVG icons, and paced speaker notes |
| [mike_facilitator_guide.md](./mike_facilitator_guide.md) | 10-minute pacing cue sheet, verified English-language literature sheet (DOIs & open repos), afternoon case study probes, and a copy-paste AI Use Log template |
| [planning/](./planning/) | Chronological AI planning and walkthrough artifacts documenting how the presentation evolved |
| [sessions/](./sessions/) | Session history summaries logging prompts, human course corrections, verified citations, and verification checks |

## Reproducing the Presentation

Requires [`uv`](https://docs.astral.sh/uv/) (Python dependencies are resolved automatically on run):

```bash
# 1. Generate standalone SVG icons (+ transparent PNG fallbacks) into assets/icons/
uv run --with resvg-py python3 render_icons.py

# 2. Build fully editable Slidedeck_Mike.pptx from Slidedeck.pptx + assets/icons/
uv run --with python-pptx python3 build_mike_deck.py
```

This creates `Slidedeck_Mike.pptx` locally (ignored by `.gitignore` to keep the repository lightweight).

## What Is Intentionally Ignored

- `*.pptx` (except `Slidedeck.pptx`): generated decks (`Slidedeck_Mike.pptx`) and Office lock files (`~$*`)
- `assets/`: standalone SVG/PNG icons reproducible via `render_icons.py`
- `planning/slides_preview/`: rendered slide thumbnails used for visual verification
