# Session History Summary — December 2, 2026: OSF Sunset Catch, Editable Deck Migration & Full-Text Literature Audit

- **Date:** December 2, 2026 (Morning: 10:45–13:15 EST; Afternoon: 13:19–16:26 EST)
- **Human Author / Reviewer:** Mike
- **AI Assistant / Environment:** Antigravity CLI (Gemini)
- **Goal:** Archive session history, address the OSF Projects sunset, migrate `Slidedeck_Mike.pptx` from whole-slide rasterized PNGs to a 100% native editable FSU-themed deck compatible with PowerPoint and Google Slides, and verify all 5 cited papers from full texts into `paper_summaries/`.
- **Git Commits (`main`):** `3682e85` (Dec 1 session log & README), `6ce821d` (OSF Projects sunset updates), `5e55a72` (OSF sunset log entry), `bb28df0` (editable graphics migration), `c515b2c` (per-paper summaries & accuracy tightening)

---

## 1. Chronological Milestone & Decision Log

| Time (EST) | Phase | Prompt / Action | Key Decision or Outcome |
| :--- | :--- | :--- | :--- |
| **10:45–10:49** | Session Archival | Requested saving a session history summary under `sessions/` and documenting it in [README.md](../README.md). | Extracted exact timestamps from the Dec 1 transcript, created [2026-12-01_presentation_build_session.md](./2026-12-01_presentation_build_session.md), updated [README.md](../README.md), and committed (`3682e85`). |
| **11:00** | OSF Versioning Q&A | Asked how OSF automatic file versioning works in detail. | Verified COS help docs (`help.osf.io`) on same-filename revision stacking, MD5/SHA-1/SHA-256 hashes, immutable registrations, and third-party add-on caveats. |
| **12:56–13:15** | Human Platform-Currency Catch & Deck Update | **Human review catch:** Flagged that OSF is sunsetting **OSF Projects** and no longer allowing new projects (citing MIT Libraries guidance). | Verified COS timeline (**Nov 16, 2026**: no new OSF Projects; **Feb 19, 2027**: existing projects go read-only; **OSF Registries**, **Preprints**, and existing public DOIs remain active) and FSU data management options (**FSU OneDrive/SharePoint**, **Zenodo**, **FSU DigiNole**). Updated Slide 4 (`Preregistration & Archival Repos`), Slide 5 (`GitHub → Zenodo (DOI)`), Slides 2 & 9 badges, Slide 8 speaker notes (keeping Than et al.'s persistent `osf.io/wg82k` link intact), and [mike_facilitator_guide.md](../mike_facilitator_guide.md). Rebuilt & visually verified all 4 modified slides; committed (`6ce821d`, `5e55a72`). |
| **13:19–13:28** | Slide 2 Redesign (`/plan`) | Flagged Slide 2 as vague and visually unclear; asked for clarifying questions to refine it. | Redesigned Slide 2 around a 1-to-1 *Standard Research Methods ↔ AI-Integrated Methods* 4-row parallel plus a bottom 4-trigger *Don't wait for:* strip (*Journal Disclosure, Model Drift, Team Handoff, Peer Review*). |
| **13:35–14:58** | Full Editable Deck Migration (`/plan`) | **Human pivot:** Decided slides should be natively editable while preserving the FSU base theme (`Slidedeck.pptx`), reversing the Dec 1 decision to vectorize whole slides. | Deleted `render_graphics.py` and whole-slide PNGs (`assets/g*.png`); created [render_icons.py](../render_icons.py) for 24 standalone icons; refactored all 10 slides in [build_mike_deck.py](../build_mike_deck.py) into native editable PowerPoint shapes, connectors, rich text, and FSU theme-color bindings (`ACCENT_1`–`ACCENT_4`); committed (`bb28df0`). |
| **15:09–15:18** | Slide 3 Initial Redesign | Flagged Slide 3 as vague and asked for questions to tighten it in context of the full deck. | Rebuilt Slide 3 natively around messy day-to-day chats vs. 4 tool-agnostic research milestones plus a bottom *Simple Litmus Test*. |
| **15:28–15:55** | Full-Text Literature Audit & Summaries | Requested reading all 5 cited papers and writing one Markdown summary per paper under `paper_summaries/`, focusing heavily on AI use, methodology, and disclosure. | Retrieved open-access full texts via Europe PMC, arXiv, and SocArXiv/OSF; wrote [paper_summaries/01–05*.md](../paper_summaries/). **Human review:** Approved tightening 4 factual details on Slides 6–8 and **removing all speaker notes** from `Slidedeck_Mike.pptx`; committed (`c515b2c`). |
| **16:00–16:08** | Visual Cleanup & PowerPoint Font Fix | Requested removing subtitles from all slides and the 3 macOS window-dot circles from panel headers; reported a PowerPoint *Save with Fonts* AAT error on `Menlo` / `Menlo Bold`. | Removed all subtitles (adjusting Gold divider clearance below the top-right FSU logo) and removed `window_dots`; switched `FONT_MONO` from `"Menlo"` (macOS AAT) to `"Consolas"` (embeddable TrueType `.ttf`). |
| **16:19–16:26** | Google Slides Import Fix | Reported missing embedded images when uploading `Slidedeck_Mike.pptx` to Google Slides. | Diagnosed via OOXML inspection: PowerPoint stripped PNG fallbacks on save, leaving `<asvg:svgBlip>`-only references that Google Slides ignores. Upgraded [render_icons.py](../render_icons.py) to **512×512 transparent PNGs** (`8×` scale; `768×576` for `manuscript_waves_gold`) and switched [build_mike_deck.py](../build_mike_deck.py) to standard `<a:blip r:embed>` PNGs (`0` SVGs). |

---

## 2. Human Oversight & Key Course Corrections

1. **Platform-currency catch (OSF Projects sunset):** Caught that COS ended new **OSF Projects** on Nov 16, 2026 (three weeks prior to the workshop), prompting a shift across the deck and facilitator guide to distinguish **OSF Registries** (still active for preregistration) from active institutional storage (**FSU OneDrive/SharePoint**) and permanent archival repositories (**Zenodo / FSU DigiNole**).
2. **Editability over whole-slide graphics:** Overturned the Dec 1 rasterization choice in favor of 100% native editable shapes bound to FSU theme colors so collaborators can edit text, charts, and diagrams directly in PowerPoint or Google Slides.
3. **Full-text primary verification:** Required reading full open-access source papers rather than relying on abstracts, catching 4 precision fixes on Slides 6–8 and choosing to keep the deck note-free (centralizing facilitator script notes in [mike_facilitator_guide.md](../mike_facilitator_guide.md)).
4. **Cross-platform compatibility catches:** Caught both the PowerPoint macOS AAT font-embedding error on `Menlo` (fixed via `Consolas`) and Google Slides dropping `<asvg:svgBlip>` icons after PowerPoint round-trips (fixed via standard 512×512 transparent PNG blips).

---

## 3. Full-Text Paper Summaries Added (`paper_summaries/01–05`)

| File | Citation & Primary Source Verified | Key Verification Outcome |
| :--- | :--- | :--- |
| [01_sharpton_2026_llm_risk_framework.md](../paper_summaries/01_sharpton_2026_llm_risk_framework.md) | Sharpton, Davis II & Alexiev (2026), *PLOS Comp Biol* 22(9):e1014776 (`PMC13581008`) | Verified risk-tier framework & `PromptLab` repository details |
| [02_bridgeford_2026_twelve_quick_tips_ai_coding.md](../paper_summaries/02_bridgeford_2026_twelve_quick_tips_ai_coding.md) | Bridgeford et al. (2026), *PLOS Comp Biol* 22(7):e1014428 (`PMC13405308`) | Verified Tip-level Git commit safety-net guidance for AI-assisted coding |
| [03_humphries_2025_archival_transcription_llms.md](../paper_summaries/03_humphries_2025_archival_transcription_llms.md) | Humphries, Leddy, Downton et al. (2025), *Historical Methods* 58(3):175–193 (`arXiv:2411.03340`) | Verified modified vs. strict error rates (`1.8%` mod. CER / `3.5%` mod. WER; `3.0%` / `9.0%` strict) |
| [04_ma_2025_disclosing_genai_digital_humanities.md](../paper_summaries/04_ma_2025_disclosing_genai_digital_humanities.md) | Ma, Zhang & Wisnicki (2025), `arXiv:2507.03216` | Verified Digital Humanities survey stats (`63%` endorse disclosure vs. `28%` actually disclosed; `90%` want substantive notes) |
| [05_than_2025_qualitative_coding_llms.md](../paper_summaries/05_than_2025_qualitative_coding_llms.md) | Than, Fan, Law, Nelson & McCall (2025), *Sociological Methods & Research* 54(3):849–888 (`osf.io/wg82k`) | Verified `1,253` news articles, human–LLM agreement ranges, and open `osf.io/wg82k` replication package |

---

## 4. Verification Performed

- **Automated OOXML & Cross-Platform Audit:** Confirmed `0` `.svg` media parts / `0` `<asvg:svgBlip>` elements, standard `<a:blip r:embed>` references for all 512×512 PNG icons, embeddable TrueType fonts only (`Consolas`, `Open Sans`, `Open Sans SemiBold`), `0` slide notes across Slides 1–10, `0` bounds/logo collisions, and untouched [Slidedeck.pptx](../Slidedeck.pptx) (`637,179` bytes).
- **Visual Inspection:** Re-rendered modified slides to 1600px PNG thumbnails via `qlmanage` after the OSF sunset updates, full editable migration, subtitle/window-dot cleanup, and PNG icon switch.
