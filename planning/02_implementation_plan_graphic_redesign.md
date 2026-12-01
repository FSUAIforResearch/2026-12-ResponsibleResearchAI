# Implementation Plan: Graphic-Heavy & Literature-Backed Redesign

## Goal Description

Redesign [Slidedeck_Mike.pptx](../Slidedeck_Mike.pptx) (and update [build_mike_deck.py](../build_mike_deck.py) and [mike_facilitator_guide.md](../mike_facilitator_guide.md)) to deliver:
1. **A dramatic shift from text-heavy to graphic-heavy slides**: Cut on-slide text by **~70%** (targeting **~20–40 words per slide**, zero paragraph bullets), moving detailed explanations into paced speaker notes and replacing text cards with **pure crisp flat-vector infographics, custom icons, charts, and realistic UI mockups** rendered at 300 DPI in the exact FSU palette (`#782F40` Garnet, `#CEB888` Gold, `#415563` Slate, `#2B7A75` Teal).
2. **Verified, concrete published literature examples** across all three divisions—each given its own spacious visual spotlight slide:
   - **STEM**: Sharpton, Davis II & Alexiev (2026), *PLOS Computational Biology* (`10.1371/journal.pcbi.1014776`, `github.com/SharptonLab/PromptLab`) + Bridgeford et al. (2026), *PLOS Computational Biology* (`10.1371/journal.pcbi.1014428`, Git safety nets for AI-assisted scientific coding).
   - **Humanities**: Humphries, Leddy, Downton et al. (2025), *Historical Methods: A Journal of Quantitative and Interdisciplinary History* 58(3):175–193 (`10.1080/01615440.2025.2500309`, also `arXiv:2411.03340` — 18th–19th c. English archival manuscript transcription tracking exact prompts, model versions, and human ground-truth error rates) + Ma, Zhang & Wisnicki (2025), *arXiv:2507.03216* (empirical DH AI disclosure gap).
   - **Social Sciences**: Than, Fan, Law, Nelson & McCall (2025), *Sociological Methods & Research* 54(3):849–888 (`10.1177/00491241251339188`, `osf.io/wg82k`, LLM vs. human qualitative coding with open codebook, prompts, and inter-coder agreement).

---

## User Review Required

> [!IMPORTANT]
> **10-Slide Visual Pacing (Strictly Under 10 Minutes):**
> Splitting STEM, Humanities, and Social Sciences into **3 dedicated visual spotlight slides** moves the deck to **9 presentation slides + 1 Case Study slide (10 total)**. Because each slide now carries ~25–40 words and a single visual focal point, speaking time stays tightly at **~7:45 + ~2:15 Q&A = 10:00 max**. Let me know if the selected literature papers look right for your audience or if you'd like to swap any citation.

> [!NOTE]
> **Pure Crisp Vector / High-DPI Graphic Pipeline:**
> A new helper module [render_graphics.py](../render_graphics.py) will generate transparent **300-DPI crisp vector graphics and UI mockups** using `matplotlib` + `Pillow` (via `uv`), embedded cleanly into the FSU PowerPoint template by [build_mike_deck.py](../build_mike_deck.py). No raster/AI-generated photos are used—every diagram, icon, and UI mockup is pixel-sharp on a lecture projector.

---

## Proposed Changes

### Visual Graphics Pipeline

#### [NEW] [render_graphics.py](../render_graphics.py)
Generates bespoke 300-DPI transparent PNG vector graphics (stored in a clean `assets/` subfolder so the deck stays reproducible) tailored to each slide:
- `g2_memory_vs_trail.png`: Dual-track visual timeline showing an untracked project dissolving into a submission-day `?` fog vs. a tracked checkpoint trail leading cleanly to a verified Methods document.
- `g3_lifecycle_arc.png`: 5-station horizontal visual workflow with custom flat-vector icons (*Magnifying Glass, Funnel, Chart, Pen, Archive Box*) linked by a sweeping bottom *"Human Verification Loop ✓"*.
- `g4_ui_mockups.png`: 4 miniature realistic flat-UI mockups — **(1)** color-coded AI Log spreadsheet, **(2)** Word/Google Docs page with red strikethrough & teal Track Changes + margin comment, **(3)** OSF folder tree with `v1 / v2 / v3` tags, **(4)** Lab Notebook / Qualitative Memo split card.
- `g5_git_agentic.png`: Split visual diagram — **Left:** `1 Chat → 1 Doc` vs. `1 AI Agent → 5 Project Files` fan-out; **Right:** visual Git commit/branch rail (`Pre-AI` → Gold `Agent Sandbox` branch → `Verified ✓`) stacked above a realistic **Red/Green Side-by-Side Code Diff** UI mockup.
- `g6_stem_lit.png`: Visual `PromptLab` GitHub repo tree mockup (`scripts/`, `prompts/`, `tests/`, `Git Diff`) flowing into a 3-check scientific validation panel (Sharpton et al. 2026; Bridgeford et al. 2026).
- `g7_humanities_lit.png`: 4-stage visual archival pipeline (*18th–19th c. Handwritten Scan → Logged LLM Prompt & Pass → Human Ground-Truth Check (CER/WER & Modernization Audit ✓) → Traceable Transcript + Disclosure*) plus DH adoption-vs-disclosure visual bar (Humphries et al. 2025; Ma et al. 2025).
- `g8_socsci_lit.png`: Left hybrid qualitative coding funnel (*Corpus → Human Gold Standard + LLM Prompts → Agreement Audit*) paired on the right with a clean **Human vs. LLM Agreement visual chart** + `osf.io/wg82k` replication badge (Than et al. 2025).
- `g9_habits_icons.png`: Four large crisp editorial flat-vector icon medallions for the closing habits.
- `g10_case_icons.png`: Three clean flat-vector header illustrations (Interactive Dashboard, Triage Chatbot, Multi-File Agent Graph) for the Case Study cards.

---

### Presentation Deck Blueprint (10 Slides)

#### [MODIFY] [build_mike_deck.py](../build_mike_deck.py)
#### [MODIFY] [Slidedeck_Mike.pptx](../Slidedeck_Mike.pptx)

| Slide | Title | Primary Visual Graphic | Target Words | Speaking Time |
| :---: | :--- | :--- | :---: | :---: |
| **1** | **Process & AI-Integrated Methods** *(Garnet Section Hero)* | Clean 3-node workshop arc (`Inputs → PROCESS → Outputs`) | ~22 | 0:20 |
| **2** | **Memory Fades. Processes Don't.** | Dual-track timeline graphic (Untracked fog vs. Tracked trail) + 4 minimal icon stamps (`Tool • Role • Check • Trail`) | ~28 | 0:45 |
| **3** | **Log at Milestones, Not Keystrokes** | Full-width 5-icon lifecycle pathway + sweeping Teal `Human Verification ✓` loop | ~25 | 0:45 |
| **4** | **Everyday Tools (No Code Required)** | 2×2 grid of 4 realistic flat-UI mockups (Spreadsheet Log, Word Track Changes, OSF Versions, Lab Notebook / Memo) | ~32 | 1:00 |
| **5** | **Agentic AI Changes Everything — Enter Git** | Chat (`1→1`) vs. Agent (`1→Many`) fan-out + Git Branch/Commit Rail + Red/Green Diff UI mockup + *Bridgeford et al. (2026)* badge | ~38 | 1:15 |
| **6** | **STEM in the Literature: Auditable Pipelines** | `PromptLab` repo tree UI + Git diff & synthetic validation visual (*Sharpton et al. 2026; Bridgeford et al. 2026, PLOS Comp Biol*) | ~35 | 0:55 |
| **7** | **Humanities in the Literature: Archival Transcription** | 4-stage handwritten-scan → LLM prompt → human ground-truth check (CER/WER audit) visual + disclosure gap bar (*Humphries et al. 2025, Historical Methods; Ma et al. 2025*) | ~35 | 0:55 |
| **8** | **Social Sciences in the Literature: Qualitative Coding** | Hybrid human/LLM coding funnel + conceptual agreement chart + `osf.io/wg82k` badge (*Than et al. 2025, Soc. Methods & Research*) | ~35 | 0:55 |
| **9** | **Four Habits → Handoff to Mary** | 4 large icon medallions (`Decide Day 1 • Match Tool • Log Checks • Keep Trail`) + bold quote banner + Q&A prompt | ~30 | 0:45 (+ 2:15 Q&A) |
| **10** | **Case Study Discussion: Process Lens** *(Afternoon)* | 3 clean icon-headed visual cards for JP's Cases 1–3 with **2 punchy questions each** (cut by >60% text) | ~55 | Afternoon session |

```mermaid
flowchart LR
    G["render_graphics.py\n(300 DPI flat-vector PNGs)"] --> B["build_mike_deck.py\n(FSU template + minimal text + notes)"]
    T["Slidedeck.pptx\n(Untouched FSU Template)"] --> B
    B --> O["Slidedeck_Mike.pptx\n(10 visual slides + paced notes)"]
```

---

### Companion Facilitator Guide

#### [MODIFY] [mike_facilitator_guide.md](../mike_facilitator_guide.md)
Update the pacing cue sheet to match Slides 1–10 and add a dedicated **Verified Literature Reference Sheet** (full citations, DOIs, URLs, and 2-sentence verbal talking points for Sharpton et al. 2026, Bridgeford et al. 2026, Humphries et al. 2025, Ma et al. 2025, and Than et al. 2025) so Mike has every detail at his fingertips while keeping the slides ultra-visual.

---

## Verification Plan

### Automated Validation & Visual Inspection
1. **Graphic Generation & Build**:
   - Run `uv run --with matplotlib --with pillow python3 render_graphics.py` and verify all 300-DPI transparent assets generate cleanly.
   - Run `uv run --with python-pptx python3 build_mike_deck.py` and verify 10 slides build with `exit 0`.
2. **Word-Count & Layout Audit**:
   - Run an automated audit script verifying:
     - **On-slide word count** stays strictly lean (target `< 45` words for Slides 1–9, `< 65` words for Slide 10, excluding tiny citation footers).
     - **Zero bounds violations** and **zero FSU top-right logo collisions** across all 10 slides.
     - **Speaker notes populated** on every slide with full literature talking points and pacing cues.
     - Original [Slidedeck.pptx](../Slidedeck.pptx) remains unmodified.
3. **Full Visual Inspection**:
   - Render all 10 slides via `qlmanage` and inspect **every single slide PNG** via `read_file` to verify crisp graphics, balanced whitespace, readable typography, zero visual clutter, and alignment with the FSU branding.

### Manual Verification
- Reopen [Slidedeck_Mike.pptx](../Slidedeck_Mike.pptx) in Microsoft PowerPoint to check Presenter View (speaker notes + visual slides) and confirm embedded `Open Sans` rendering.
