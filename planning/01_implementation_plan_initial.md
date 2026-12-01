# Implementation Plan: Mike's Portion — Responsible Use of AI in Research

## Goal Description

Create Mike's portion of the **Responsible Use of AI in Research** workshop presentation (Dec 7, 2026) following [initial_instructions.md](../initial_instructions.md) and building directly on the FSU-branded PowerPoint template in [Slidedeck.pptx](../Slidedeck.pptx) (without modifying the original file).

Mike's segment covers **the process of research and AI-integrated methods** (10 minutes maximum, including clarificatory Q&A), bridging Bobby's talk (*inputs & data security*) and Mary's talk (*outputs & research misconduct*). Specifically, the deliverables will:
1. Show **how to track AI use throughout the entire research lifecycle** (rather than reconstructing it from memory at submission).
2. Present **accessible tracking tools for a mostly non-technical audience** (Word/Google Docs version history, OSF, electronic lab notebooks, qualitative audit trails, lightweight AI logs) alongside a **high-level, jargon-free introduction to Git** focused on tracking **agentic AI** changes across multi-file projects.
3. Provide **concrete documentation examples across STEM, Humanities, and Social Sciences**.
4. Supply **Mike's facilitator discussion questions** (process, tracking, and AI-integrated methods lens) for all three draft case studies on Slide 3 of [Slidedeck.pptx](../Slidedeck.pptx).

---

## User Review Required

> [!IMPORTANT]
> **Slide Count & Pacing (10-Minute Hard Cap):**
> The plan targets **8 presentation slides (~8 minutes speaking + ~2 minutes Q&A)** plus **1 Case Study Facilitator Questions slide** (Slide 9) for the afternoon think-pair-share session. Let me know if you prefer fewer slides (e.g., 6–7) or want each of the 3 case studies on its own slide.

> [!NOTE]
> **Speaker Notes & Companion Facilitator Guide:**
> Although you didn't select extra handouts, I plan to include **concise speaker notes with timing cues** inside `Slidedeck_Mike.pptx` (to help stay strictly under 10 minutes) and a lightweight [mike_facilitator_guide.md](../mike_facilitator_guide.md) holding your expanded case study prompts and follow-up probes for Jared and the afternoon session. Let me know if you'd rather omit either one.

---

## Proposed Changes

### Visual Design & Template Alignment

All slides will be generated programmatically using `python-pptx` (via `uv run --with python-pptx`) starting from a copy of [Slidedeck.pptx](../Slidedeck.pptx) so that the **FSU Creative Theme** master, layouts, embedded `Open Sans` / `Open Sans SemiBold` fonts, top-right FSU logo (`x=12.07", y=0.12"`), and bottom Garnet footer bar (`y=6.95"–7.50"`) are preserved intact.

- **Palette (from `ppt/theme/theme1.xml`)**:
  - Primary Garnet: `#782F40` (headers, accent bars, section slide gradient)
  - FSU Gold: `#CEB888` (highlights, badges, dividers)
  - Slate: `#415563` (secondary cards, Git/technical callouts)
  - Teal: `#5BB8B2` (subtle secondary accents / verification badges)
  - Soft Neutral Surface: `#F5F4F2` / `#E7E6E6` (card backgrounds)
  - Body Text: `#222222` (primary), `#555555` (captions/subtitles)
- **Safe Layout Geometry (13.33" × 7.50" widescreen)**:
  - Title zone: `x=0.75"`, `y=0.38"`, `w=11.0"` (stays clear of top-right FSU logo at `x=12.07"`).
  - Content zone: `x=0.75"` to `12.58"`, `y=1.55"` to `6.70"` (maintains breathing room above the `y=6.95"` Garnet footer).
  - Minimum body font size: `13–15pt` for cards/tables, `16–18pt` for primary bullets, `28–32pt` for slide titles.

---

### Presentation Deck & Build Script

#### [NEW] [build_mike_deck.py](../build_mike_deck.py)
A reproducible Python build script (executed via `uv run --with python-pptx`) that loads [Slidedeck.pptx](../Slidedeck.pptx), removes the blank starter slides while keeping the FSU slide master/layouts, builds Slides 1–9 with structured visual components (cards, flow arrows, comparison columns, mini log table, conceptual Git visual), attaches paced speaker notes, and saves the result to `Slidedeck_Mike.pptx`.

#### [NEW] [Slidedeck_Mike.pptx](../Slidedeck_Mike.pptx)
FSU-themed 9-slide presentation deck structured as follows:

| Slide | Layout | Title & Visual Design | Core Content & Key Message | Target Time |
| :--- | :--- | :--- | :--- | :---: |
| **1** | `SECTION_HEADER` (Garnet gradient) | **The Process of Research & AI-Integrated Methods** | Subtitle: *Tracking, Documenting, and Verifying AI Use Across the Research Lifecycle* • Mike • Responsible Use of AI Workshop. Positions Mike between Bobby (*Inputs*) and Mary (*Outputs*). | 0:25 |
| **2** | `TITLE_ONLY` + custom visual | **Why Track AI *During* Research?** | Top 3-stage pipeline strip highlighting **Process** between Inputs and Outputs. Key premise: *"Memory is not a methods section."* Four-pillar **"Minimum Viable AI Record"** cards: **(1) Tool & Version**, **(2) Role & Prompts**, **(3) Human Oversight**, **(4) Provenance**. | 1:00 |
| **3** | `TITLE_ONLY` + chevron workflow | **Tracking AI Across the Research Lifecycle** | 5-step horizontal lifecycle flow showing *what to capture when*: **Design & Lit Review** → **Data Prep & Coding** → **Analysis & Modeling** → **Drafting & Revision** → **Archival & Sharing**. Takeaway bar: *"Log at milestones, not every keystroke."* | 0:50 |
| **4** | `TITLE_ONLY` + 2×2 card grid | **Everyday Tracking Tools (No Coding Required)** | Equal-weight overview of familiar tools for non-technical researchers: **(1) Lightweight AI Use Log** (spreadsheet/Word table + chat exports), **(2) Word Track Changes & Google Docs Version History** (named pre/post-AI snapshots), **(3) Open Science Framework (OSF)** (preregistration, versioned files, supplementary logs), **(4) Lab Notebooks & Qualitative Audit Trails** (ELNs, NVivo/MAXQDA memos). | 1:15 |
| **5** | `TITLE_ONLY` + 2-column visual diagram | **Why Git Matters for Agentic AI** | **Left column (*The Shift*)**: Chatbots output text you copy-paste; *agentic AI* (Claude Code, Replit, Cursor) edits multiple files, rewrites code, and iterates rapidly across folders—manual logs break down. **Right column (*Git = "Track Changes for a Whole Folder"*)**: Conceptual visual (zero CLI jargon) of **Snapshots (Commits)**, **Redlines (Diffs)**, and **Sandboxes (Branches)**, highlighting point-and-click tools (**GitHub Desktop**, **VS Code**, **OSF ↔ GitHub**). | 1:30 |
| **6** | `TITLE_ONLY` + 3 discipline cards | **Documenting AI Across Disciplines** | Side-by-side 3-column matrix covering **STEM** (*analysis scripts, lab protocols → Git commits + ELN + validation checks*), **Humanities** (*OCR/transcription, translation, prose revision → named Docs snapshots + research journal + transparent preface/footnotes*), and **Social Sciences** (*survey piloting, qualitative coding, R/Stata scripts → OSF versioned codebook + analytic memos + inter-coder agreement*). | 1:30 |
| **7** | `TITLE_ONLY` + structured table & callout | **What Good Documentation Looks Like** | A concrete, scannable **3-row Sample AI Use Log** (one real-looking entry each for STEM, Humanities, and Social Sciences showing *Date/Stage, Tool & Version, Role, Tracking Artifact, Human Verification*) plus a small callout illustrating a clean **"Pre-AI → Agentic Edit → Human Review"** checkpoint habit. | 0:50 |
| **8** | `TITLE_ONLY` + numbered checklist | **Start Simple: Four Habits for Your Next Project** | Actionable closing checklist: **(1)** Decide boundaries & log format on Day 1, **(2)** Match tool to workflow (Docs/OSF for prose & qualitative; Git for code & agentic tools), **(3)** Record *human verification*, not just prompts, **(4)** Keep provenance ready for Mary's stage (disclosure & peer review). Opens floor for **~2:00 Q&A**. | 0:40 (+ 2:00 Q&A) |
| **9** | `TITLE_ONLY` + 3 case cards | **Case Study Discussion: Process & Methods Questions** | Appendix slide for the 1:15–2:00pm think-pair-share, mapping Mike's facilitator questions directly to JP's three cases from [Slidedeck.pptx](../Slidedeck.pptx) Slide 3:<br>• **Case 1 (Job Outcomes / Replit Vibe-Coded Dashboard & Simulator)**: Auditing & versioning AI-generated interactive logic for Elsevier / Oxford UP & public trust.<br>• **Case 2 (Youth Mental Health Chatbot / Gemini / FDOH)**: Versioning system prompts, silent model updates, & test protocols across FSU + FDOH collaborators.<br>• **Case 3 (Elderly QoL Mobility + Qualitative / Claude Code / NIH-NIA)**: Tracking multi-file agentic edits (Git) + separating human analytic judgment from AI-generated composite cases. | Afternoon session |

```mermaid
flowchart LR
    B["Bobby: Inputs & Data Security"] --> M1["Mike (Slides 1–3): Why & When to Track"]
    M1 --> M2["Mike (Slides 4–5): Non-Git Tools & Git for Agentic AI"]
    M2 --> M3["Mike (Slides 6–8): STEM / Humanities / Social Sci + Habits"]
    M3 --> Mary["Mary: Outputs & Misconduct"]
    M3 -.-> CS["Afternoon (Slide 9): 3 Case Study Process Prompts"]
```

---

### Companion Facilitator Guide

#### [NEW] [mike_facilitator_guide.md](../mike_facilitator_guide.md)
A concise Markdown reference for Mike (and to share with Jared/Bobby/Mary if useful) containing:
- Exact timing cue sheet for Slides 1–8 (totalling 8:00 speaking + 2:00 Q&A).
- Expanded facilitator questions, follow-up probes, and "key process takeaways to surface" for all three case studies from Slide 3 of [Slidedeck.pptx](../Slidedeck.pptx), tying explicitly into each case's variations (data risk, sponsor, vendor, model/tool).
- A copy-pasteable Markdown template for the **Lightweight AI Use Log** referenced on Slides 4 & 7.

---

## Verification Plan

### Automated Validation & Visual Inspection
1. **Build & Integrity Check**:
   - Run `uv run --with python-pptx build_mike_deck.py` and verify exit code `0` and creation of `Slidedeck_Mike.pptx`.
   - Confirm original [Slidedeck.pptx](../Slidedeck.pptx) is completely unmodified (checksum/mtime check).
2. **Programmatic Layout & Overlap Audit**:
   - Run a validation script via `uv run --with python-pptx` that inspects every slide in `Slidedeck_Mike.pptx` to verify:
     - All shapes lie within safe margins (`0.4" <= x`, `x + w <= 12.9"`, `y + h <= 6.85"` above the Garnet footer bar).
     - No custom text or shape overlaps the top-right FSU logo region (`x >= 12.0"`, `y <= 0.90"`).
     - Speaker notes are populated on all slides.
     - Font sizes meet legibility thresholds (`>= 12pt`).
3. **Visual Slide Rendering Check**:
   - Export `Slidedeck_Mike.pptx` to PDF/images using macOS PowerPoint automation (`osascript`) or `qlmanage`, convert pages to PNG, and visually inspect **every single slide** with `read_file` to confirm crisp typography, balanced whitespace, zero text clipping/overflow, and clean alignment with the FSU template.

### Manual Verification
- Open `Slidedeck_Mike.pptx` in Microsoft PowerPoint on Mac to verify slide transitions, presenter view (with speaker notes), and embedded Open Sans font rendering.
- Do a quick 8-minute dry run against the timing cues in the speaker notes and review [mike_facilitator_guide.md](../mike_facilitator_guide.md) to ensure the case study questions align with Bobby's and Mary's framing.
