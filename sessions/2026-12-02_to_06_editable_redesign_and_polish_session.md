# Session History Summary — Editable Deck Migration, Literature Audit & Slide-by-Slide Polish

- **Date:** December 2–6, 2026 (Part A: 2026-12-02 13:19–16:26 EST; Part B: 2026-12-05 20:57–2026-12-06 00:02 EST)
- **Human Author / Reviewer:** Mike
- **AI Assistant / Environment:** Antigravity CLI (Gemini)
- **Goal:** Migrate `Slidedeck_Mike.pptx` from whole-slide rasterized PNGs to a 100% native editable FSU-themed deck compatible with PowerPoint and Google Slides, audit full-text literature accuracy into `paper_summaries/`, and iteratively simplify Slides 2–6 and 9 through an audience-first lens.
- **Git Commits (`main`):** `bb28df0` (editable graphics migration), `c515b2c` (per-paper summaries & accuracy tightening), `b1195c7` (Gougherty & Clipp summary & guide update), plus uncommitted Slide 6 visual rework (`build_mike_deck.py`, `mike_facilitator_guide.md`).

---

## 1. Chronological Milestone & Decision Log

| Time (EST) | Phase | Prompt / Action | Key Decision or Outcome |
| :--- | :--- | :--- | :--- |
| **Dec 2, 13:19–13:28** | Slide 2 Redesign (`/plan`) | Flagged Slide 2 as vague and visually unclear; asked for clarifying questions to refine it. | Redesigned Slide 2 around a 1-to-1 *Standard Research Methods ↔ AI-Integrated Methods* 4-row parallel plus a bottom 4-trigger *Don't wait for:* strip (*Journal Disclosure, Model Drift, Team Handoff, Peer Review*). |
| **Dec 2, 13:35–14:58** | Full Editable Deck Migration (`/plan`) | **Human pivot:** Decided slides should be natively editable while preserving the FSU base theme (`Slidedeck.pptx`), reversing an earlier decision to vectorize whole slides. | Deleted `render_graphics.py` and whole-slide PNGs (`assets/g*.png`); created [render_icons.py](../render_icons.py) for 24 standalone icons; refactored all 10 slides in [build_mike_deck.py](../build_mike_deck.py) into native editable PowerPoint shapes, connectors, rich text, and FSU theme-color bindings (`ACCENT_1`–`ACCENT_4`). |
| **Dec 2, 15:09–15:18** | Slide 3 Initial Redesign | Flagged Slide 3 as vague and asked for questions to tighten it in context of the full deck. | Rebuilt Slide 3 natively around messy day-to-day chats vs. 4 tool-agnostic research milestones plus a bottom *Simple Litmus Test*. |
| **Dec 2, 15:28–15:55** | Full-Text Literature Audit & Summaries | Requested reading all 5 cited papers and writing one Markdown summary per paper under `paper_summaries/`, focusing heavily on AI use, methodology, and disclosure. | Retrieved open-access full texts via Europe PMC, arXiv, and SocArXiv/OSF; wrote [paper_summaries/01–05*.md](../paper_summaries/). **Human review:** Approved tightening 4 factual details on Slides 6–8 and **removing all speaker notes** from `Slidedeck_Mike.pptx`. |
| **Dec 2, 16:00–16:08** | Visual Cleanup & PowerPoint Font Fix | Requested removing subtitles from all slides and the 3 macOS window-dot circles from panel headers; reported a PowerPoint *Save with Fonts* AAT error on `Menlo` / `Menlo Bold`. | Removed all subtitles (adjusting Gold divider clearance below the top-right FSU logo) and removed `window_dots`; switched `FONT_MONO` from `"Menlo"` (macOS AAT) to `"Consolas"` (embeddable TrueType `.ttf`). |
| **Dec 2, 16:19–16:26** | Google Slides Import Fix | Reported missing embedded images when uploading `Slidedeck_Mike.pptx` to Google Slides. | Diagnosed via OOXML inspection: PowerPoint stripped PNG fallbacks on save, leaving `<asvg:svgBlip>`-only references that Google Slides ignores. Upgraded [render_icons.py](../render_icons.py) to **512×512 transparent PNGs** (`8×` scale) and switched [build_mike_deck.py](../build_mike_deck.py) to standard `<a:blip r:embed>` PNGs (`0` SVGs). |
| **Dec 5, 20:57** | Slide 9 Quote Audit | Asked why the closing takeaway on Slide 9 (Slide 12 in merged deck) appeared in quotation marks. | Confirmed it was an original takeaway rather than a cited quote; agreed to strip quotation marks on next rebuild. |
| **Dec 5, 21:03–22:55** | Slide 3 Audience Critique & Simplification | Asked for an audience-member critique of Slide 3, disliked the green verification pills, tested adding an AI chat-compression tip, rejected `"spot-check"`, and pushed to cut visual clutter. | Resolved contradiction between "Skip" chips and Litmus Test; cut Slide 3 from **27 text shapes down to 13** (quiet 1-line *Skip the messy chats* strip → open horizontal `1 → 2 → 3 → 4` milestone timeline with `Raw vs. AI-processed + accuracy check` on Milestone 2 → 1-line *Rule of Thumb*); removed Slide 9 quotation marks. |
| **Dec 5, 23:00–23:28** | Slide 4 Critique, OneDrive Check & Simplification | Requested an audience critique of Slide 4; preferred **3 roomy columns**; asked how OneDrive automatic versioning works; requested an authentic spreadsheet in Col 1, named versions in Col 2, and preregister/active/archive lifecycle in Col 3; asked to remove the AI compression tips and trim density on Slides 3–4; caught missing 3rd spreadsheet row. | Verified Microsoft 365 *Automatic (Intelligent) Versioning* behavior (auto-thinning older versions, reinforcing named snapshots + archival DOIs). Rebuilt Slide 4 into 3 clean columns (**Log It**: `A–D` spreadsheet with 3 cross-disciplinary rows; **Save Named Versions**: `Draft_v1_pre-AI` → `v2_AI-edit` → `v3_reviewed` + Track Changes; **Plan, Store & Archive**: `OSF Registries` → `FSU OneDrive` → `Zenodo / DigiNole`). |
| **Dec 5, 23:31–23:37** | Slide 5 Audience Critique & Polish | Requested an audience critique of Slide 5 and replacing Replit/Cursor with **Codex**; asked to remove `"Literature tie-in:"` from the bottom citation. | Updated to `Agentic AI (Claude Code, Codex)`, trimmed 5 file pills to 4 larger pills (`clean.py`, `model.R`, `data.csv`, `notes.md`), aligned right-panel diff to `clean.py` (removing `# AI edit ✓`), clarified **`Local & private — no command line needed (GitHub Desktop, VS Code)`**, and cleaned the Bridgeford et al. (2026) citation. |
| **Dec 5, 23:38–23:59** | Slide 6 Empirical STEM Replacement & Visual Rework | Asked to replace the meta-framework STEM spotlight with a concrete empirical study parallel to Humanities and Social Sciences; after first build, noted Slide 6 still took longer to parse than Slides 7–8. | Searched Europe PMC open-access STEM studies; selected **Gougherty & Clipp (2024)** (*npj Biodiversity*, `PMC11332232`), verified full text, and wrote [06_gougherty_2024_ecological_llm_extraction.md](../paper_summaries/06_gougherty_2024_ecological_llm_extraction.md). Reworked Slide 6 into a Slide 8-style visual split: branching workflow (`100 Disease Reports` → `Human 4.5 hrs` vs. `Scripted R API 5 min, >50× faster` → `Field Audit`) + 3 vertical bars (`98.1%` Pathogen Name vs. `34.0%` Map Coordinates & `23.8%` Infection Rate) + Open Figshare Archive pills. |
| **Dec 6, 00:02** | Session Archival | Requested compressing this chat into a session log under `sessions/`. | Extracted exact timestamps from session transcript and wrote this summary. |

---

## 2. Human Oversight & Key Course Corrections

1. **Editability & platform interoperability:** Overturned the earlier whole-slide rasterization choice in favor of 100% native editable shapes, caught the PowerPoint `Menlo` AAT font-embedding error, and caught Google Slides dropping `<asvg:svgBlip>` icons after PowerPoint round-trips.
2. **Evidence-backed accuracy & quote discipline:** Required reading full source papers rather than relying on abstracts, caught unattributed pull-quote marks on Slide 9, and verified Microsoft 365 OneDrive versioning limits before phrasing Slide 4.
3. **Relentless density reduction:** Rejected confusing green verification badges, redundant file-status pills, wireframe placeholders, and the AI-compression sidebar tip when they crowded Slides 3 and 4; pushed Slide 6 from a 4-box text list + 6 bars down to an instant-read visual diagram + 3 headline bars matching Slides 7 and 8.
4. **Domain & tool accuracy:** Replaced `"spot-check"` with `"Raw vs. AI-processed + accuracy check"`, swapped Replit/Cursor for **Codex** on Slide 5, caught an accidental blank 3rd spreadsheet row on Slide 4, and replaced a meta-framework STEM slide with a concrete empirical ecology audit (*Gougherty & Clipp, 2024*).

---

## 3. Verified Literature Catalog (`paper_summaries/`)

| File | Citation & Primary Source Verified | Role in Deck |
| :--- | :--- | :--- |
| [01_sharpton_2026_llm_risk_framework.md](../paper_summaries/01_sharpton_2026_llm_risk_framework.md) | Sharpton, Davis II & Alexiev (2026), *PLOS Comp Biol* 22(9):e1014776 (`PMC13581008`) | Supplemental STEM risk & prompt-audit reference in [mike_facilitator_guide.md](../mike_facilitator_guide.md) |
| [02_bridgeford_2026_twelve_quick_tips_ai_coding.md](../paper_summaries/02_bridgeford_2026_twelve_quick_tips_ai_coding.md) | Bridgeford et al. (2026), *PLOS Comp Biol* 22(7):e1014428 (`PMC13405308`) | Slide 5 — Git commits as safety nets for agentic AI edits |
| [03_humphries_2025_archival_transcription_llms.md](../paper_summaries/03_humphries_2025_archival_transcription_llms.md) | Humphries, Leddy, Downton et al. (2025), *Historical Methods* 58(3):175–193 (`arXiv:2411.03340`) | Slide 7 — Archival transcription audit (`1.8%` mod. CER / `3.5%` mod. WER; `3.0%` / `9.0%` strict) |
| [04_ma_2025_disclosing_genai_digital_humanities.md](../paper_summaries/04_ma_2025_disclosing_genai_digital_humanities.md) | Ma, Zhang & Wisnicki (2025), `arXiv:2507.03216` | Slide 7 — Humanities disclosure gap (`63%` endorse vs. `28%` disclosed; `90%` want substantive notes) |
| [05_than_2025_qualitative_coding_llms.md](../paper_summaries/05_than_2025_qualitative_coding_llms.md) | Than, Fan, Law, Nelson & McCall (2025), *Sociological Methods & Research* 54(3):849–888 (`osf.io/wg82k`) | Slide 8 — Human–LLM qualitative coding & code-by-code ICR audit |
| [06_gougherty_2024_ecological_llm_extraction.md](../paper_summaries/06_gougherty_2024_ecological_llm_extraction.md) | Gougherty & Clipp (2024), *npj Biodiversity* 3:13 (`PMC11332232`, Figshare: `10.6084/m9.figshare.24646302`) | Slide 6 — STEM ecological extraction audit (`>50×` faster; `98.1%` Pathogen vs. `34.0%` Coords & `23.8%` Incidence) |

---

## 4. Verification Performed

- **Automated OOXML & Cross-Platform Audit:** Confirmed `0` `.svg` media parts / `0` `<asvg:svgBlip>` elements, `25` valid PNG parts (`3` FSU template logos + `22` shared 512×512 icons), `26/26` standard `<a:blip r:embed>` icon references, embeddable TrueType fonts only (`Consolas`, `Open Sans`, `Open Sans SemiBold`), `0` slide notes across Slides 1–10, `0` bounds/logo collisions, and untouched [Slidedeck.pptx](../Slidedeck.pptx) (`637,179` bytes).
- **Visual Inspection:** Re-rendered modified slides to 1600px PNG thumbnails via `qlmanage` after every single revision (Slides 2, 3, 4, 5, 6, 7, 8, 9) and visually checked typography, spacing, chart legibility, and alignment.
