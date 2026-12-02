# Session History Summary — Responsible Use of AI Presentation Build

- **Date:** December 1–2, 2026 (2026-12-01 12:47–14:23 EST; follow-up & OSF sunset revision 2026-12-02 10:45–13:15 EST)
- **Human Author / Reviewer:** Mike
- **AI Assistant / Environment:** Antigravity CLI (Gemini)
- **Goal:** Create Mike's 10-minute segment (*Process of Research & AI-Integrated Methods*) and afternoon case study facilitation materials for the Dec 7, 2026 **Responsible Use of AI in Research** workshop, preserving the FSU Creative Theme from [Slidedeck.pptx](../Slidedeck.pptx).
- **Related Planning Trail:** [planning/01_implementation_plan_initial.md](../planning/01_implementation_plan_initial.md), [planning/02_implementation_plan_graphic_redesign.md](../planning/02_implementation_plan_graphic_redesign.md), [planning/03_walkthrough_final.md](../planning/03_walkthrough_final.md)
- **Git Commits (`main`):** `c31b22c` (initial deck & planning archive), `3682e85` (session log & README), `6ce821d` (OSF Projects sunset updates)

---

## 1. Chronological Milestone & Decision Log

| Time (EST) | Phase | Prompt / Action | Key Decision or Outcome |
| :--- | :--- | :--- | :--- |
| **Dec 1, 12:47** | Initial `/plan` & Discovery | Requested Mike's portion following [initial_instructions.md](../initial_instructions.md), focusing on tracking AI use across STEM, Humanities, and Social Sciences, plus highlighting Git for agentic changes. | Inspected [initial_instructions.md](../initial_instructions.md) and XML/theme metadata of [Slidedeck.pptx](../Slidedeck.pptx) (16:9 FSU Creative Theme, Garnet `#782F40` / Gold `#CEB888`, embedded `Open Sans`, Slide 3 draft case studies). |
| **Dec 1, 12:49–12:51** | Alignment Q&A & Plan v1 | Clarified output file handling, case study coverage, and audience technical background. | **Human decisions:** Build separate `Slidedeck_Mike.pptx` (keep original untouched); include facilitator questions for all 3 draft cases; target **mostly non-technical researchers** (high-level Git + equal weight to OSF, Word/Google Docs, lab notebooks). Drafted [01_implementation_plan_initial.md](../planning/01_implementation_plan_initial.md). |
| **Dec 1, 12:56–13:13** | Build v1 & Visual Audit | Approved Plan v1; generated initial 9-slide deck (`build_mike_deck.py`) and companion facilitator guide. | Automated geometry/logo audit passed (0 issues). Rendered all 9 slides via macOS Quick Look (`qlmanage`) and visually inspected every PNG, catching and fixing 6 layout/typography details (explicit paragraph breaks, zeroed pill/circle margins, flush header edges, Slide 2 examples, Slide 4 alignment). |
| **Dec 1, 13:20–13:27** | Redesign `/plan` & Literature Search | **Human pivot:** Requested two major upgrades — (1) concrete published literature examples for STEM, Humanities, and Social Sciences, and (2) shifting from word-heavy slides to a much more graphic-heavy presentation. | Searched live scholarly literature (2025–2026) across all three divisions. **Human design decisions:** Pure crisp **flat-vector graphics & UI mockups only** (no raster/AI-generated art), and **1 dedicated visual spotlight slide per discipline** (10 slides total). Drafted [02_implementation_plan_graphic_redesign.md](../planning/02_implementation_plan_graphic_redesign.md). |
| **Dec 1, 13:32–13:34** | Human Literature Correction | **Human review catch:** Flagged that *Conte (2026)* (*Umanistica Digitale*) may not be in English and requested English-language papers only. | Replaced Conte (2026) with peer-reviewed English-language **Humphries, Leddy, Downton et al. (2025)** (*Historical Methods*, DOI: `10.1080/01615440.2025.2500309`) alongside **Ma, Zhang & Wisnicki (2025)** (`arXiv:2507.03216`). Updated Plan v2. |
| **Dec 1, 13:38–13:52** | Graphic-Heavy Build v2 & Verification | Approved Plan v2; created [render_graphics.py](../render_graphics.py) (11 transparent 300-DPI vector graphics/UI mockups via `matplotlib` + `Pillow`), rebuilt [build_mike_deck.py](../build_mike_deck.py) and [mike_facilitator_guide.md](../mike_facilitator_guide.md). | Switched graphic font from `Helvetica Neue` to `DejaVu Sans` to eliminate 3 missing Unicode glyph warnings (`✓`, `↔`, `→`). Cut on-slide body text by ~75% (13–24 words on Slides 2–8). Visual inspection of all 10 rendered slides caught and fixed 5 micro-details (4-card right border margins, red strikethrough length, single-line kicker pills, chart label clearance, mini browser title padding). Documented in [03_walkthrough_final.md](../planning/03_walkthrough_final.md). |
| **Dec 1, 14:15** | Planning Archive | Requested saving underlying planning artifacts as ordered Markdown files under `planning/`. | Exported chronological plans and walkthrough into `planning/01–03*.md` plus preview PNGs in `planning/slides_preview/`. |
| **Dec 1, 14:17–14:23** | Git Initialization & Hygiene | Requested initializing a Git repository with a smart `.gitignore` (excluding bulky generated `.pptx` files). | **Human tracking decisions:** Ignore generated `*.pptx` (`!Slidedeck.pptx` exception keeps 624 KB base template), ignore reproducible `assets/` and `planning/slides_preview/`, add [README.md](../README.md), convert hardcoded `file:///Users/...` links to portable relative paths, and create initial commit `c31b22c` on `main`. |
| **Dec 2, 10:45–10:49** | Session Archival | Requested saving a session history summary under `sessions/` and documenting it in [README.md](../README.md). | Extracted exact timestamps from session transcript, created this summary, updated [README.md](../README.md), and committed (`3682e85`). |
| **Dec 2, 11:00** | OSF Versioning Q&A | Asked how OSF automatic file versioning works in detail. | Verified COS help docs (`help.osf.io`) on same-filename revision stacking, MD5/SHA-1/SHA-256 hashes, immutable registrations, and third-party add-on caveats. |
| **Dec 2, 12:56–13:06** | Human Platform-Currency Catch & Deck Update | **Human review catch:** Flagged that OSF is sunsetting **OSF Projects** and no longer allowing new projects (citing MIT Libraries guidance). | Verified COS timeline (**Nov 16, 2026**: no new OSF Projects; **Feb 19, 2027**: existing projects go read-only; **OSF Registries**, **Preprints**, and existing public DOIs remain active) and FSU data management options (**FSU OneDrive/SharePoint**, **Zenodo**, **FSU DigiNole**). Updated Slide 4 Panel 3 (`Preregistration & Archival Repos`), Slide 5 (`GitHub → Zenodo (DOI)`), Slides 2 & 9 badges, Slide 8 speaker notes (keeping Than et al.'s persistent `osf.io/wg82k` link intact), and [mike_facilitator_guide.md](../mike_facilitator_guide.md). Rebuilt & visually verified all 4 modified slides; committed (`6ce821d`). |

---

## 2. Human Oversight & Key Course Corrections

Documenting where human judgment directly shaped, constrained, or corrected AI outputs:

1. **Audience calibration:** Redirected Git coverage away from CLI-heavy workflows toward a high-level conceptual framing ("Track Changes for an entire project folder" via GitHub Desktop / VS Code / OSF) balanced equally with Word/Google Docs, OSF, and lab/qualitative notebooks.
2. **Visual density overhaul:** Identified that the v1 text-card slides were far too word-heavy for a live 10-minute talk, driving a ~75% text reduction and full redesign around 300-DPI flat-vector diagrams and realistic UI mockups.
3. **Graphic style constraint:** Explicitly chose pure crisp vector graphics and UI mockups over raster/generated illustrations for clarity and projector legibility.
4. **Literature language check:** Caught and rejected a non-English Humanities source (*Conte, 2026*), ensuring all 5 cited 2025–2026 references are English-language, verifiable, and accessible to attendees.
5. **Reproducible Git hygiene:** Decided to track only the lightweight FSU base template (`Slidedeck.pptx`), source scripts, and documentation while ignoring bulky generated binaries (`Slidedeck_Mike.pptx`, `assets/`, `planning/slides_preview/`).
6. **Platform-currency catch (OSF Projects sunset):** Caught that COS ended new **OSF Projects** on Nov 16, 2026 (three weeks prior to the workshop), prompting a shift in Slides 2, 4, 5, 8, 9 and the facilitator guide to distinguish **OSF Registries** (still active for preregistration) from active institutional storage (**FSU OneDrive/SharePoint**) and permanent archival repositories (**Zenodo / FSU DigiNole**).

---

## 3. Verified Literature Included (All English-Language, 2025–2026)

| Division | Citation & Verification Identifier | Role in Deck |
| :--- | :--- | :--- |
| **STEM** | Sharpton, Davis II & Alexiev (2026), *PLOS Computational Biology*, DOI: `10.1371/journal.pcbi.1014776` (`github.com/SharptonLab/PromptLab`) | Slide 6 — Open versioned prompt & validation repository |
| **STEM / Git** | Bridgeford et al. (2026), *PLOS Computational Biology*, DOI: `10.1371/journal.pcbi.1014428` | Slides 5 & 6 — Git commits as safety nets for AI-assisted scientific coding |
| **Humanities** | Humphries, Leddy, Downton et al. (2025), *Historical Methods* 58(3):175–193, DOI: `10.1080/01615440.2025.2500309` | Slide 7 — Archival manuscript transcription with logged prompts & ground-truth CER/WER audits |
| **Humanities** | Ma, Zhang & Wisnicki (2025), `arXiv:2507.03216` (DOI: `10.48550/arXiv.2507.03216`) | Slide 7 — Empirical Digital Humanities AI adoption vs. disclosure gap |
| **Social Sciences** | Than, Fan, Law, Nelson & McCall (2025), *Sociological Methods & Research* 54(3):849–888, DOI: `10.1177/00491241251339188` (`osf.io/wg82k`) | Slide 8 — Human vs. LLM qualitative coding with open OSF codebook, prompts, scripts & agreement checks |

---

## 4. Verification Performed

- **Automated PPTX & Asset Checks:** Zero missing font glyphs across all 11 graphics in `render_graphics.py`; zero bounds or top-right FSU logo collisions across all 10 slides; speaker notes verified on Slides 1–10; original [Slidedeck.pptx](../Slidedeck.pptx) confirmed untouched (`637,179` bytes).
- **Visual Inspection:** Every slide was rendered to 1600px PNG thumbnails via `qlmanage` and visually inspected across multiple polish iterations before sign-off.
- **Repository Hygiene Audit:** Verified `git status --ignored` excludes `Slidedeck_Mike.pptx`, `assets/`, and `planning/slides_preview/`, and confirmed zero hardcoded local user paths remain in tracked Markdown files.
