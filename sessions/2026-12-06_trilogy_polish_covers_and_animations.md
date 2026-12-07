# Session History Summary — December 6, 2026: Literature Trilogy Polish, Office Covers, Dedicated Case Studies & Animations

- **Date:** December 6, 2026 (00:02–23:16 EST)
- **Human Author / Reviewer:** Mike
- **AI Assistant / Environment:** Antigravity CLI (Gemini)
- **Goal:** Unify the STEM/Humanities/Social Sciences literature trilogy visually, polish the closing takeaway slide with a Git AI-trail link slot, expand the afternoon case studies into 3 dedicated de-scaffolded discussion slides, add matching office/session cover slides (15 slides total), add minimal Google Slides–safe click animations, and split session logs by day.
- **Note on Slide Number Evolution:** Deck grew across the day from **10 slides** → **12 slides** (3 dedicated Case Studies at 00:46) → **15 slides** (4 dark-Garnet section covers added at 01:32–01:38). Final slide mapping:
  - **Slide 1:** Part 1 Cover — **ITS** (*Inputs of Research & Data Security*)
  - **Slide 2:** Part 2 Cover — **AI for Research** (*Process of Research & AI-Integrated Methods*)
  - **Slides 3–10:** AI for Research 8 content slides (formerly Slides 2–9)
  - **Slide 11:** Part 3 Cover — **RISE** (*Outputs of Research & Research Misconduct*)
  - **Slide 12:** Afternoon Cover — **Case Study Discussions** (`Think – Pair – Share`)
  - **Slides 13–15:** Dedicated Case Studies 1–3
- **Git Status:** Ready for review/commit on `main` (`build_mike_deck.py`, `mike_facilitator_guide.md`, `README.md`, `sessions/`).

---

## 1. Chronological Milestone & Decision Log

| Time (EST) | Phase | Prompt / Action | Key Decision or Outcome |
| :--- | :--- | :--- | :--- |
| **00:02** | Session Archival | Requested compressing Dec 2–5 work into a session summary under `sessions/`. | Wrote combined Dec 2–6 session summary (later split into daily files at 22:42). |
| **00:05–00:08** | Humanities Spotlight Alignment (Slide 7 → final Slide 8) | Requested updating the Humanities slide to match the exact visual style of STEM and Social Sciences. | Rebuilt on the identical branching-workflow + 3-bar chart + open-archive layout (`50 Archival Pages` → `Human Proofed Key` vs. `HTR + LLM APIs` → `Scholar Audit`; Modified WER `13.2% → 8.9% → 3.5%` / `1.8% CER`; `Transcription_Pearl` GitHub pills), moving Ma et al. (2025) stats to supplemental talking points in [mike_facilitator_guide.md](../mike_facilitator_guide.md). |
| **00:10–00:21** | Literature Trilogy Critique & Social Sciences Middle Ground (Slides 6–8 → final Slides 7–9) | Requested a joint audience critique of the 3 discipline slides; found the first revised Social Sciences chart harder to parse and asked for a middle ground without `F1` jargon. | De-jargoned Humanities (`Handwriting OCR`, `1.8% char error`) and rebuilt Social Sciences with real, jargon-free Than et al. (2025) percentages (`1,253 News Articles`, `Reliability Audit` without checkmark, `Published prompt • temp = 0`, 2-bar split: `74–91%` Unanimous Agreement vs. `9–26%` Model Disagreements flagged for `Human review!`, plus a 1-line note that local Llama 3 / Gemma 2 matched GPT-4). |
| **00:27–00:38** | Closing Takeaway Polish & Kicker Removal (Slide 9 → final Slide 10) | Requested an audience critique of the closing slide, removal of `LITERATURE SPOTLIGHT` pills on the 3 discipline slides, and replacing the "Up Next" bar with space to link this Git repository. | Replaced cryptic `"Human check > prompt"` and soft subtitles with 4 concrete `11.6pt` habits (*Set AI role & limits*, *Logs, named drafts, or Git*, *Log how you verified outputs*, *Archive milestones for disclosure*); warmed Q&A box to `QUICK Q&A / Questions?`; replaced `Up Next: Mary` with an editable dark-Garnet / Gold-bordered box (`See this deck's AI trail (Git): [insert GitHub repo link]`); removed `LITERATURE SPOTLIGHT` pills from the 3 discipline slides so all titles align cleanly. |
| **00:41–00:46** | Dedicated Case Study Slides (final Slides 13–15) | Requested 3 full-page case study slides at the end so attendees can read and fully understand each scenario before discussing at their tables. | Replaced the single summary case slide with 3 dedicated Think-Pair-Share slides (*Case 1: Job Outcomes Dashboard & Simulator*, *Case 2: Youth Mental Health Triage Chatbot*, *Case 3: Elderly Quality-of-Life & Mobility Study*), each pairing a plain-English scenario + 2×2 key-fact tiles with 3 discussion prompts across Inputs, Process, and Outputs. |
| **01:32–01:38** | Office & Case Study Section Covers (Slides 1, 2, 11, 12) | Requested matching cover slides for `ITS`, `RISE`, and `Case Study Discussions`, replacing personal names (`Bobby`, `Mike`, `Mary`) with offices (`ITS`, `AI for Research`, `RISE`). | Built 4 matching dark-Garnet FSU cover slides in workshop order (`ITS` Part 1, `AI for Research` Part 2, `RISE` Part 3, and `Case Study Discussions` Afternoon `Think – Pair – Share` with 3 case pills), expanding the deck to **15 slides**. |
| **22:19–22:26** | Minimal OOXML Animations (Slides 3–10) | Requested minimal animations for each slide via clarifying Q&A (**Human decisions:** **Instant Appear** only, 1–2 punchline clicks on AI for Research content slides 3–10 only, 0 animations on covers & case studies, Google Slides compatible). | Implemented canonical ISO/IEC 29500 `<p:timing>` Instant Appear (`presetID="1"`) click groups via `add_appear_animations()` in [build_mike_deck.py](../build_mike_deck.py): **11 clicks total** (`2, 2, 2, 1, 1, 1, 1, 1` across Slides 3–10). |
| **22:34–22:37** | Case Study Prompt De-Scaffolding (Slides 13–15) | **Human review catch:** Requested removing pre-identified risk levels and pre-identified tracking tools (e.g., `Git`) from the Case Study slides so tables diagnose risk and select tracking workflows themselves. | Renamed `DATA & RISK` → `DATA SOURCE`, removed `(low sensitivity)`, `(high risk)`, `(high risk / PII)`, and `"sensitive"` labels, and rewrote Process & Methods prompts on Cases 1 and 3 to remain tool-agnostic. |
| **22:42** | Daily Session Log Split | Requested splitting the growing session summaries into one file per working day. | Split session history cleanly into 4 daily files (`2026-12-01`, `2026-12-02`, `2026-12-05`, `2026-12-06`) under `sessions/` and removed the merged multi-day file. |
| **22:46–22:50** | Public GitHub URL & Scannable QR Code (Slide 10) | Requested adding the public Git repo URL and a small scannable QR code to the closing slide. | Pulled live remote URL (`https://github.com/FSUAIforResearch/2026-12-ResponsibleResearchAI`), added `segno` QR generation (`qr_repo.svg` + high-contrast `qr_repo.png`, error correction `M`, `border=2`) to [render_icons.py](../render_icons.py), and updated Slide 10's bottom Garnet banner with the clickable repo box (`click_action.hyperlink` to preserve crisp white text over FSU's Garnet `hlink` theme color) plus a Gold-bordered `1.34"` QR card (`Scan for Git repo`). |
| **22:53–23:04** | Slide 9 Trim & Trilogy Alignment | Tested a 3-bar Human-Coder accuracy variant (`83% / 83% / 86%`), rejected it in favor of keeping the clearer 2-bar `74–91%` vs. `9–26%` (`Human review!`) visual, and requested trimming the extra small text on Slide 9. | Kept the 2-bar visual, removed the two `9.0pt` bar subtitles and the extra `9.4pt` line above the OSF box, and aligned the chart baseline (`py + 2.48`) cleanly with Slides 7 and 8 (`25 → 22` text shapes). |
| **23:15–23:16** | Sync Manual PowerPoint Edits to Script | Made direct manual edits in PowerPoint (`Slidedeck_Mike.pptx`) and asked to reflect them back into [build_mike_deck.py](../build_mike_deck.py). | Diffed all 15 slides and synced 2 human refinements back into [build_mike_deck.py](../build_mike_deck.py): removed the `"Already routine"` and `"Log in real time"` header badges on Slide 3, and tightened Slide 4's *Rule of Thumb* ending from `"log it once."` → `"log it."`. |

---

## 2. Human Oversight & Key Course Corrections

1. **Audience readability over technical jargon:** Pushed back when the first revised Social Sciences chart became harder to interpret (`F1` / mixed metrics), steering it to a single-scale `74–91%` vs. `9–26%` real-data comparison immediately clear to non-technical attendees.
2. **Walk-the-talk transparency:** Replaced the throwaway "Up Next" footer on the closing slide with a dedicated link slot for this Git repository so attendees can inspect the deck's own AI collaboration trail.
3. **Institutional framing & workshop alignment:** Replaced individual presenter names with FSU office names (`ITS`, `AI for Research`, `RISE`) and added full section covers so the deck works seamlessly as a unified workshop slide set.
4. **Pedagogical de-scaffolding on Case Studies:** Caught that pre-labeling risk tiers (`low sensitivity`, `high risk / PII`) and naming specific tools (`Git`) gave away the table discussion answers; stripped both so participants actively reason through data risk and tracking choices.
5. **Restrained, reliable animations:** Explicitly opted for **Instant Appear** only on 1–2 punchlines per talk slide (avoiding flashy fades/fly-ins or bullet-by-bullet click fatigue) while prioritizing PowerPoint + Google Slides reliability.

---

## 3. Final Verified Literature Catalog (`paper_summaries/`)

| File | Citation & Primary Source Verified | Role in Final 15-Slide Deck |
| :--- | :--- | :--- |
| [01_sharpton_2026_llm_risk_framework.md](../paper_summaries/01_sharpton_2026_llm_risk_framework.md) | Sharpton, Davis II & Alexiev (2026), *PLOS Comp Biol* 22(9):e1014776 (`PMC13581008`) | Supplemental STEM risk & prompt-audit reference in [mike_facilitator_guide.md](../mike_facilitator_guide.md) |
| [02_bridgeford_2026_twelve_quick_tips_ai_coding.md](../paper_summaries/02_bridgeford_2026_twelve_quick_tips_ai_coding.md) | Bridgeford et al. (2026), *PLOS Comp Biol* 22(7):e1014428 (`PMC13405308`) | **Slide 6** — Git commits as safety nets for agentic AI edits |
| [03_humphries_2025_archival_transcription_llms.md](../paper_summaries/03_humphries_2025_archival_transcription_llms.md) | Humphries, Leddy, Downton et al. (2025), *Historical Methods* 58(3):175–193 (`arXiv:2411.03340`) | **Slide 8** — Humanities archival transcription audit (`1.8%` mod. CER / `3.5%` mod. WER; `3.0%` / `9.0%` strict) |
| [04_ma_2025_disclosing_genai_digital_humanities.md](../paper_summaries/04_ma_2025_disclosing_genai_digital_humanities.md) | Ma, Zhang & Wisnicki (2025), `arXiv:2507.03216` | Supplemental Humanities disclosure-gap stats (`63%` endorse vs. `28%` disclosed; `90%` want substantive notes) in [mike_facilitator_guide.md](../mike_facilitator_guide.md) |
| [05_than_2025_qualitative_coding_llms.md](../paper_summaries/05_than_2025_qualitative_coding_llms.md) | Than, Fan, Law, Nelson & McCall (2025), *Sociological Methods & Research* 54(3):849–888 (`osf.io/wg82k`) | **Slide 9** — Social Sciences qualitative coding (`1,253` articles; `74–91%` unanimous agreement vs. `9–26%` model disagreements flagged for human review; `osf.io/wg82k`) |
| [06_gougherty_2024_ecological_llm_extraction.md](../paper_summaries/06_gougherty_2024_ecological_llm_extraction.md) | Gougherty & Clipp (2024), *npj Biodiversity* 3:13 (`PMC11332232`, Figshare: `10.6084/m9.figshare.24646302`) | **Slide 7** — STEM ecological extraction audit (`>50×` faster; `98.1%` Pathogen Name vs. `34.0%` Map Coordinates & `23.8%` Infection Rate) |

---

## 4. Final Verification Performed

- **Automated 15-Slide OOXML & Animation Audit:** Passed with **0 issues**:
  - `15` slides built cleanly; `0` `.svg` parts / `0` `<asvg:svgBlip>` elements; `25/25` standard `<a:blip r:embed>` PNG icon references (including `qr_repo.png`).
  - `11` verified Instant Appear click steps across Slides 3–10 (`2, 2, 2, 1, 1, 1, 1, 1`), `0` animations on Slides 1, 2, 11–15, `0` duplicate/broken target `spid` IDs, and strict `<p:timing>` schema ordering before `<p:extLst>`.
  - Embeddable TrueType fonts only (`Consolas`, `Open Sans`, `Open Sans SemiBold`); `0` slide notes; `0` bounds/logo collisions; original [Slidedeck.pptx](../Slidedeck.pptx) confirmed untouched (`637,179` bytes).
- **Visual Inspection:** Re-rendered modified slides to 1600px PNG thumbnails via `qlmanage` after each pass (Slides 1, 2, 7–15) and visually confirmed typography, alignment, chart legibility, and de-scaffolded Case Study wording.
