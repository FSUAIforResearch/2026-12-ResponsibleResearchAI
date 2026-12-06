# Facilitator Guide: Mike's Segment — Process of Research & AI-Integrated Methods

**Workshop:** Responsible Use of AI in Research (Dec 7, 2026)  
**Slide Deck:** [Slidedeck_Mike.pptx](./Slidedeck_Mike.pptx) (100% native editable shapes + high-res 512×512 transparent PNG icons for PowerPoint & Google Slides compatibility, generated via [render_icons.py](./render_icons.py) + [build_mike_deck.py](./build_mike_deck.py) from the FSU template in [Slidedeck.pptx](./Slidedeck.pptx))  
**Role in Run of Show:** Part 2 of 3 facilitator talks (**10 minutes maximum**, including clarificatory Q&A), bridging Bobby (*Inputs & Data Security*) and Mary (*Outputs & Research Misconduct*), followed by afternoon think-pair-share case study discussions (1:15–2:00pm).

---

## 1. Pacing Cue Sheet (10-Minute Visual Presentation)

| Slide | Topic | Target Duration | Cumulative | Visual Anchor & Talking Focus |
| :---: | :--- | :---: | :---: | :--- |
| **1** | Part 1 Cover: Inputs & Data Security (ITS) | — | — | Section cover slide for ITS (`1. Inputs (ITS)` highlighted). |
| **2** | Part 2 Cover: Process & AI-Integrated Methods (AI for Research) | 0:20 | 0:20 | Bridge from **ITS** (*Inputs*) → **AI for Research** (*Process*) → **RISE** (*Outputs*). |
| **3** | Document AI Like Any Research Instrument | 0:45 | 1:05 | 1-to-1 *Standard Methods ↔ AI-Integrated Methods* comparison (4 rows) + bottom 4-trigger *Don't wait for:* strip (*Journal Disclosure, Model Drift, Team Handoff, Peer Review*). |
| **4** | Track at Milestones, Not Keystrokes | 0:45 | 1:50 | Minimal 1-line *Skip the messy chats* strip → open horizontal `1 → 2 → 3 → 4` milestone timeline (*Scope & Plan → Data & Sources → Analysis & Coding → Final Draft & Share*) → single-line *Rule of Thumb* bar. |
| **5** | Everyday Tracking Tools (No Code Required) | 1:00 | 2:50 | 3 low-density columns: **Log It** (clean `A–D` spreadsheet with 3 cross-disciplinary rows), **Save Named Versions** (Word/Google Docs `Draft_v1_pre-AI` → `v2_AI-edit` → `v3_reviewed` + Track Changes), and **Plan, Store & Archive** (`OSF Registries` → `FSU OneDrive` → `Zenodo / DigiNole`). *(Verbal note if asked: OSF Projects retired Nov 16, 2026; existing projects go read-only Feb 19, 2027.)* |
| **6** | When AI Edits Your Files Directly: Enter Git | 1:15 | 4:05 | Chat (`1→1`) vs. Agentic AI (`Claude Code, Codex`, `1→4 files`) + Git `Snapshots & Sandboxes` (`Pre-AI → Sandbox Edit → Review & Merge`) + `clean.py` diff + `Local & private (GitHub Desktop, VS Code)` + *Bridgeford et al. (2026)*. |
| **7** | **STEM** Literature Spotlight | 0:55 | 5:00 | Ecological data extraction diagram (`100 Disease Reports` → `Human 4.5 hrs` vs. `Scripted R API 5 min, >50× faster` → `Field Audit`) + 3 headline bars (`98.1%` Pathogen Name vs. `34.0%` Map Coordinates & `23.8%` Infection Rate — 53 false `"100%"` values) + Figshare archive (`Published Prompt`, `R API Script`, `100 Reports`) (*Gougherty & Clipp 2024*). |
| **8** | **Humanities** Literature Spotlight | 0:55 | 5:55 | Archival transcription diagram (`50 Archival Pages` → `Human Proofed Key` vs. `Handwriting OCR + LLMs, 50× faster • 10 runs` → `Scholar Audit`) + 3-bar Modified WER staircase (`13.2%` Handwriting OCR → `8.9%` Claude 3.5 → `3.5%` Cross-Model OCR + Claude, `1.8%` char error; strict `9.0%`/`3.0%`) + `Transcription_Pearl` GitHub package (*Humphries et al. 2025*; supplemental DH disclosure gap: *Ma et al. 2025*). |
| **9** | **Social Sciences** Literature Spotlight | 0:55 | 6:50 | Hybrid qualitative coding diagram (`1,253 News Articles` → `Human Coders: 14-page codebook` vs. `Local LLMs + GPT-4, Published prompt • temp = 0` → `Reliability Audit`) + 2-bar real agreement split (`74–91%` Unanimous Agreement vs. `9–26%` Model Disagreements → `Human review!`; local Llama 3 / Gemma 2 matched GPT-4; Fleiss's κ = `0.62–0.88`) + SocArXiv preprint & appendices (`osf.io/wg82k`) (*Than et al. 2025*). |
| **10** | Four Habits + Repo Trail & Q&A | 0:50 + 2:20 Q&A | 10:00 | Recap 4 concrete habits, closing takeaway + live link to this presentation's Git AI audit trail, invite quick Q&A. |
| **11** | Part 3 Cover: Outputs & Research Misconduct (RISE) | — | — | Section cover slide for RISE (`3. Outputs (RISE)` highlighted). |
| **12** | Afternoon Cover: Case Study Discussions | Afternoon | 1:15pm | Section cover introducing the Think-Pair-Share session across all three offices (*ITS, AI for Research & RISE*) and listing Cases 1–3. |
| **13–15** | Case Studies 1–3: Think-Pair-Share | Afternoon | 1:15–2:00pm | Three dedicated full-page discussion slides (one per case: *Job Outcomes Dashboard*, *Youth Mental Health Triage Chatbot*, *Elderly Quality-of-Life & Mobility Study*), each with a plain-English scenario, 4 key-fact tiles, and 3 table questions spanning Inputs, Process, and Outputs. |

---

## 2. Verified English-Language Literature Reference Sheet

Every example featured on Slides 5–8 is grounded in recent (2024–2026), English-language scholarly literature (detailed per-paper methodology and AI-disclosure summaries live in [paper_summaries/](./paper_summaries/)):

### STEM
1. **Gougherty, A. V., & Clipp, H. L. (2024).** *Testing the reliability of an AI-based large language model to extract ecological information from the scientific literature.* **npj Biodiversity**, 3, 13. *(Slide 6 Spotlight)*  
   - **DOI:** `10.1038/s44185-024-00043-9` (`PMC11332232`)  
   - **Open Data & R Script (Figshare):** `10.6084/m9.figshare.24646302`  
   - **Talking Point:** Scripted R API extraction (`text-bison-001`, `temp = 0`, verbatim prompt, 13 API safety-filter refusals transparently logged) ran **>50× faster** than a blind human reviewer (5 min vs. 268 min across 100 tree disease reports). Field-by-field auditing revealed **100% Country / 98.1% Pathogen / 91.7% Host** accuracy, but **34.0% Coordinates** and **23.8% Incidence** (hallucinating `100%` on 53 reports with no incidence data despite `"use NA"` instructions)—proving why human QA must test every field.
2. **Bridgeford, E. W., Campbell, I. D., Chen, Z., Lin, Z., Ritz, H., Vandekerckhove, J., & Poldrack, R. A. (2026).** *Twelve quick tips for AI-assisted coding in science.* **PLOS Computational Biology**, 22(7), e1014428. *(Slide 5)*  
   - **DOI:** `10.1371/journal.pcbi.1014428` (`PMC13405308`)  
   - **Companion Jupyter Book:** `https://poldracklab.org/12qt_ai_assisted_coding`  
   - **Talking Point:** Recommends incremental **Git commits** as rollback safety nets before agentic edits (Claude Code, Codex), externally managed context/memory files, human-authored tests to catch AI-generated **"paper tests,"** and Tip 12 workflow documentation—while noting that stochastic AI chats aren't strictly reproducible, making versioned code primary.
3. **Sharpton, T., Davis II, E. W., & Alexiev, A. (2026).** *A practical risk framework for large language model use in life science research.* **PLOS Computational Biology**, 22(9), e1014776. *(Supplemental Reference)*  
   - **DOI:** `10.1371/journal.pcbi.1014776` (`PMC13581008`)  
   - **Open Repository & Zenodo Archive:** `https://github.com/SharptonLab/PromptLab` (`10.5281/zenodo.20855199`)  
   - **Talking Point:** Supplemental life-science risk & documentation framework (`PromptLab`: 24 runnable prompts × 6 models, 94.4% pass rate, 3-reviewer Git audit branch + Zenodo DOI).

### Humanities
3. **Humphries, M., Leddy, L. C., Downton, Q., Legace, M., McConnell, J., Murray, I., & Spence, E. (2025).** *Unlocking the Archives: Using Large Language Models to Transcribe Handwritten Historical Documents.* **Historical Methods: A Journal of Quantitative and Interdisciplinary History**, 58(3), 175–193.  
   - **DOI:** `10.1080/01615440.2025.2500309` *(preprint: `arXiv:2411.03340`; open software: `https://github.com/mhumphries2323/Transcription_Pearl`)*  
   - **Talking Point:** Benchmarks `gpt-4o-06-08-2024`, `Claude Sonnet-3.5`, and `Gemini 1.5 Pro 002` (`temp = 0.0`, 10 runs × 50 private unpublished pages withheld to prevent training-data contamination) with verbatim prompts ("retain spelling errors, grammar, syntax, and punctuation as well as line breaks... marginalia"). Shows same-model self-correction fails while heterogeneous correction works—reaching **1.8% modified CER / 3.5% modified WER** (**3.0% / 9.0% strict**) for Transkribus Titan corrected by Claude Sonnet-3.5, plus a granular *Note on AI Use in this Manuscript*.
4. **Ma, R., Zhang, X., & Wisnicki, A. (2025).** *Disclosing Generative AI Use in Digital Humanities Research.* **arXiv preprint.**  
   - **DOI:** `10.48550/arXiv.2507.03216`  
   - **Talking Point:** Empirical survey of 99 Digital Humanities scholars (open 30-question instrument) quantifying the attitude-vs.-practice disclosure gap: **63%** say GenAI disclosure is necessary—and **90%** of those want real substance (**54%** brief model/role disclosure, **36%** detailed process/prompts, vs. **7%** Yes/No)—yet only **28%** have actually disclosed in practice, citing fear of "AI disclosure penalties." Notably, **87%** look to publishers and **86%** to universities to set clear standards.

### Social Sciences
5. **Than, N., Fan, L., Law, T., Nelson, L. K., & McCall, L. (2025).** *Updating "The Future of Coding": Qualitative Coding with Generative Large Language Models.* **Sociological Methods & Research**, 54(3), 849–888.  
   - **DOI:** `10.1177/00491241251339188`  
   - **SocArXiv Preprint & Appendices:** `https://osf.io/wg82k` (`DOI: 10.31235/osf.io/wg82k_v2`)  
   - **Talking Point:** Compares local open-source Ollama models (`Llama3:70b`, `Llama3.1:70b`, `Gemma2:27b`) against `GPT-4` (`temp = 0`, fixed seed) on 1,253 long-form U.S. newsweekly articles, publishing the codebook summary, verbatim prompts, and agreement tables in Appendices A–F of the permanently hosted SocArXiv preprint (`osf.io/wg82k`) and sharing code/LLM outputs on GitHub (while withholding copyrighted source articles). Demonstrates **1-sentence justifications**, **interprompt/intermodel Fleiss's κ (0.62–0.88)**, majority voting (raising the F1 floor from 0.59 to 0.75), and focusing human review on the 9–26% disagreement cases. *(Note: OSF Preprints/SocArXiv remain active and unaffected by the Nov 16, 2026 OSF Projects sunset; for new replication packages, pair GitHub with Zenodo, FSU DigiNole, or disciplinary repos like ICPSR/QDR.)*

---

## 3. Afternoon Think-Pair-Share: Mike's Case Study Questions (Process & Methods Lens)

Aligned with Jared's (JP's) three draft case studies on Slide 3 of [Slidedeck.pptx](./Slidedeck.pptx) and presented as a section cover plus dedicated full-page Think-Pair-Share slides on **Slides 12–15** of [Slidedeck_Mike.pptx](./Slidedeck_Mike.pptx).

### Case 1: Job Outcomes by Academic Major (Public Dashboard & Simulator)
- **Context:** Public labor statistics • Spencer Foundation • Elsevier & Oxford UP • **Replit** used to vibe code a public-facing dashboard and simulator.
- **Core Questions (on Slide 10):**
  1. *How do you verify "vibe-coded" simulation math?*
  2. *What Git / version trail backs a live public dashboard?*
- **Follow-Up Probes:**
  - *If Replit updates its underlying model or packages post-launch, how do you keep the published paper tied to a frozen snapshot (e.g., a GitHub release archived to Zenodo with a DOI, or FSU DigiNole)?*
  - *Would a short "Validation & Version History" tab on the public dashboard satisfy both Spencer Foundation and Oxford UP reviewers?*

### Case 2: Youth Mental Health Referral & Triage Chatbot
- **Context:** Custom referral/triage chatbot • **Gemini** • Discretionary funds • **FDOH** collaborators • Springer & Sage.
- **Core Questions (on Slide 10):**
  1. *How do you track prompt & silent model drift?*
  2. *Who approves & logs updates across FSU + FDOH?*
- **Follow-Up Probes:**
  - *In human-facing AI interventions, the system prompt, referral directory, and Gemini model version ARE the experimental instrument—how do you prove which exact version a participant interacted with?*
  - *How should pre-deployment safety/red-team test logs be archived for Springer/Sage peer review?*

### Case 3: Network Effects on Elderly Quality of Life (Mobility + Qualitative Study)
- **Context:** Cell phone mobility data + qualitative survey & interviews • **NIH/NIA** • **Claude Code** for analytics support & composite case generation • Publication venues unknown.
- **Core Questions (on Slide 10):**
  1. *How do Git diffs audit multi-file agentic edits?*
  2. *How do you separate real interviews from composite cases?*
- **Follow-Up Probes:**
  - *If a grad student runs a Claude Code session modifying three scripts overnight, how does the PI review the diff before trusting the results?*
  - *How do you keep sensitive interview transcripts out of GitHub, Zenodo, or DigiNole while still sharing verifiable scripts, de-identified prompt templates, and qualitative memos for NIH Data Management & Sharing expectations?*

---

## 4. Copy-Paste Template: Lightweight AI Use Log

| Date | Project Stage | Tool & Version | Role / Task Boundary | Tracking Artifact / Snapshot | Human Verification & Edits |
| :--- | :--- | :--- | :--- | :--- | :--- |
| `YYYY-MM-DD` | Design / Prep / Analysis / Drafting | e.g., `Claude Code (Sonnet 4)` or `Gemini 2.5 Pro` | What AI did (and did *not*) do | Link to Git commit, Docs/OneDrive version, Zenodo/DigiNole DOI, or saved chat PDF | How you checked, tested, corrected, or overruled the output |
| | | | | | |
