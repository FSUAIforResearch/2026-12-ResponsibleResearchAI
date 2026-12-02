# Facilitator Guide: Mike's Segment — Process of Research & AI-Integrated Methods

**Workshop:** Responsible Use of AI in Research (Dec 7, 2026)  
**Slide Deck:** [Slidedeck_Mike.pptx](./Slidedeck_Mike.pptx) (100% native editable shapes + embedded vector SVG icons, generated via [render_icons.py](./render_icons.py) + [build_mike_deck.py](./build_mike_deck.py) from the FSU template in [Slidedeck.pptx](./Slidedeck.pptx))  
**Role in Run of Show:** Part 2 of 3 facilitator talks (**10 minutes maximum**, including clarificatory Q&A), bridging Bobby (*Inputs & Data Security*) and Mary (*Outputs & Research Misconduct*), followed by afternoon think-pair-share case study discussions (1:15–2:00pm).

---

## 1. Pacing Cue Sheet (10-Minute Visual Presentation)

| Slide | Topic | Target Duration | Cumulative | Visual Anchor & Talking Focus |
| :---: | :--- | :---: | :---: | :--- |
| **1** | Section Hero: Process & AI-Integrated Methods | 0:20 | 0:20 | Bridge from Bobby (*Inputs*) → **Mike (*Process*)** → Mary (*Outputs*). |
| **2** | Document AI Like Any Research Instrument | 0:45 | 1:05 | 1-to-1 *Standard Methods ↔ AI-Integrated Methods* comparison (4 rows) + bottom 4-trigger *Don't wait for:* strip (*Journal Disclosure, Model Drift, Team Handoff, Peer Review*). |
| **3** | Track at Milestones, Not Keystrokes | 0:45 | 1:50 | 5-station lifecycle pathway + sweeping Teal *Human Verification* bar. |
| **4** | Everyday Tracking Tools (No Code Required) | 1:00 | 2:50 | 4 flat-UI mockups: AI Use Log, Word Track Changes, OSF Registries + OneDrive + Zenodo/DigiNole, Lab Notebooks & Qualitative Memos. *(Note: OSF Projects sunset Nov 16, 2026; existing projects go read-only Feb 19, 2027.)* |
| **5** | When AI Edits Your Files Directly: Enter Git | 1:15 | 4:05 | Chat (`1→1`) vs. Agent (`1→5 files`) + Git Branch Rail & Red/Green Diff UI + `GitHub → Zenodo (DOI)` + *Bridgeford et al. (2026)*. |
| **6** | **STEM** Literature Spotlight | 0:55 | 5:00 | `PromptLab` repo tree + Git safety-net commits + synthetic tests (*Sharpton et al. 2026; Bridgeford et al. 2026*). |
| **7** | **Humanities** Literature Spotlight | 0:55 | 5:55 | 18th–19th c. archival transcription audit (1.8% CER / 3.5% WER) + DH disclosure gap (*Humphries et al. 2025; Ma et al. 2025*). |
| **8** | **Social Sciences** Literature Spotlight | 0:55 | 6:50 | Hybrid human/LLM qualitative coding + code-by-code reliability chart + `osf.io/wg82k` (*Than et al. 2025*). |
| **9** | Four Habits + Handoff to Mary & Q&A | 0:50 + 2:20 Q&A | 10:00 | Recap 4 icon habits, quote handoff to Mary, invite 1–2 quick clarificatory questions. |
| **10** | Case Study Discussion: Process Lens | Afternoon | 1:15–2:00pm | Streamlined visual cards for JP's 3 draft cases (think-pair-share). |

---

## 2. Verified English-Language Literature Reference Sheet

Every example featured on Slides 5–8 is grounded in recent (2025–2026), English-language scholarly literature:

### STEM
1. **Sharpton, T., Davis II, E. W., & Alexiev, A. (2026).** *A practical risk framework for large language model use in life science research.* **PLOS Computational Biology.**  
   - **DOI:** `10.1371/journal.pcbi.1014776`  
   - **Open Repository:** `https://github.com/SharptonLab/PromptLab`  
   - **Talking Point:** Demonstrates how life-science teams pair their code with an open `PromptLab` repository archiving exact model settings, tested prompts, and downstream verification checks.
2. **Bridgeford, E. W., et al. (2026).** *Twelve quick tips for AI-assisted coding in science.* **PLOS Computational Biology.**  
   - **DOI:** `10.1371/journal.pcbi.1014428`  
   - **Talking Point:** Directly recommends incremental **Git commits** as safety nets when working with agentic coding tools (Claude Code, Cursor, Copilot)—allowing researchers to inspect diffs and cleanly revert whenever an AI introduces subtle scientific bugs.

### Humanities
3. **Humphries, M., Leddy, L. C., Downton, Q., Legace, M., McConnell, J., Murray, I., & Spence, E. (2025).** *Unlocking the Archives: Using Large Language Models to Transcribe Handwritten Historical Documents.* **Historical Methods: A Journal of Quantitative and Interdisciplinary History**, 58(3), 175–193.  
   - **DOI:** `10.1080/01615440.2025.2500309` *(preprint: `arXiv:2411.03340`)*  
   - **Talking Point:** Benchmarks commercial LLMs on 18th–19th century English archival manuscripts using documented paleographic prompts, auditing outputs against human ground-truth keys to detect silent modernization/hallucinations and transparently reporting error rates (as low as 1.8% CER / 3.5% WER).
4. **Ma, R., Zhang, X., & Wisnicki, A. (2025).** *Disclosing Generative AI Use in Digital Humanities Research.* **arXiv preprint.**  
   - **DOI:** `10.48550/arXiv.2507.03216`  
   - **Talking Point:** Empirical survey and interview study showing Digital Humanities scholars widely adopt LLMs for transcription, translation, and editing while formal methodological disclosure lags behind—highlighting how simple named snapshots and transparent preface/footnote statements close the gap.

### Social Sciences
5. **Than, N., Fan, L., Law, T., Nelson, L. K., & McCall, L. (2025).** *Updating "The Future of Coding": Qualitative Coding with Generative Large Language Models.* **Sociological Methods & Research**, 54(3), 849–888.  
   - **DOI:** `10.1177/00491241251339188`  
   - **Open Replication Package:** `https://osf.io/wg82k`  
   - **Talking Point:** Systematically compares GPT-4, Llama 3, and Gemma against human hand-coding, publishing the entire replication trail on OSF—codebooks, prompt templates, scripts, and code-by-code agreement metrics showing where human interpretive review remains essential. *(Timely note: existing public OSF archives like `osf.io/wg82k` remain permanently readable; for new projects starting after Nov 16, 2026, deposit the same 4-part package on Zenodo, FSU DigiNole, or disciplinary repos like ICPSR/QDR.)*

---

## 3. Afternoon Think-Pair-Share: Mike's Case Study Questions (Process & Methods Lens)

Aligned with Jared's (JP's) three draft case studies on Slide 3 of [Slidedeck.pptx](./Slidedeck.pptx) and visualized on **Slide 10** of [Slidedeck_Mike.pptx](./Slidedeck_Mike.pptx).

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
