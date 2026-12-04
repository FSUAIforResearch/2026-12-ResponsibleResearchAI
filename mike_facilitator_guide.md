# Facilitator Guide: Mike's Segment — Process of Research & AI-Integrated Methods

**Workshop:** Responsible Use of AI in Research (Dec 7, 2026)  
**Slide Deck:** [Slidedeck_Mike.pptx](./Slidedeck_Mike.pptx) (100% native editable shapes + high-res 512×512 transparent PNG icons for PowerPoint & Google Slides compatibility, generated via [render_icons.py](./render_icons.py) + [build_mike_deck.py](./build_mike_deck.py) from the FSU template in [Slidedeck.pptx](./Slidedeck.pptx))  
**Role in Run of Show:** Part 2 of 3 facilitator talks (**10 minutes maximum**, including clarificatory Q&A), bridging Bobby (*Inputs & Data Security*) and Mary (*Outputs & Research Misconduct*), followed by afternoon think-pair-share case study discussions (1:15–2:00pm).

---

## 1. Pacing Cue Sheet (10-Minute Visual Presentation)

| Slide | Topic | Target Duration | Cumulative | Visual Anchor & Talking Focus |
| :---: | :--- | :---: | :---: | :--- |
| **1** | Section Hero: Process & AI-Integrated Methods | 0:20 | 0:20 | Bridge from Bobby (*Inputs*) → **Mike (*Process*)** → Mary (*Outputs*). |
| **2** | Document AI Like Any Research Instrument | 0:45 | 1:05 | 1-to-1 *Standard Methods ↔ AI-Integrated Methods* comparison (4 rows) + bottom 4-trigger *Don't wait for:* strip (*Journal Disclosure, Model Drift, Team Handoff, Peer Review*). |
| **3** | Track at Milestones, Not Keystrokes | 0:45 | 1:50 | Noisy day-to-day chats (*Skip*) collapsing into 4 verified tool-agnostic milestones (*Scope & Plan, Data & Sources, Analysis & Coding, Final Draft & Share*) + bottom *Simple Litmus Test* bar. |
| **4** | Everyday Tracking Tools (No Code Required) | 1:00 | 2:50 | 4 flat-UI mockups: AI Use Log, Word Track Changes, OSF Registries + OneDrive + Zenodo/DigiNole, Lab Notebooks & Qualitative Memos. *(Note: OSF Projects sunset Nov 16, 2026; existing projects go read-only Feb 19, 2027.)* |
| **5** | When AI Edits Your Files Directly: Enter Git | 1:15 | 4:05 | Chat (`1→1`) vs. Agent (`1→5 files`) + Git Branch Rail & Red/Green Diff UI + `GitHub → Zenodo (DOI)` + *Bridgeford et al. (2026)*. |
| **6** | **STEM** Literature Spotlight | 0:55 | 5:00 | `PromptLab` (24 prompts × 6 models, 94.4% pass, Zenodo DOI) + Git safety-net commits & avoiding "paper tests" (*Sharpton et al. 2026; Bridgeford et al. 2026*). |
| **7** | **Humanities** Literature Spotlight | 0:55 | 5:55 | 18th–19th c. archival transcription audit (1.8% modified CER / 3.5% modified WER via HTR + Claude; 3.0%/9.0% strict) + DH survey disclosure gap (63% endorse vs. 28% disclosed) (*Humphries et al. 2025; Ma et al. 2025*). |
| **8** | **Social Sciences** Literature Spotlight | 0:55 | 6:50 | Hybrid human/LLM qualitative coding (local Ollama + GPT-4, Fleiss's κ = 0.62–0.88) + SocArXiv preprint & appendices (`osf.io/wg82k`) + GitHub code (*Than et al. 2025*). |
| **9** | Four Habits + Handoff to Mary & Q&A | 0:50 + 2:20 Q&A | 10:00 | Recap 4 icon habits, quote handoff to Mary, invite 1–2 quick clarificatory questions. |
| **10** | Case Study Discussion: Process Lens | Afternoon | 1:15–2:00pm | Streamlined visual cards for JP's 3 draft cases (think-pair-share). |

---

## 2. Verified English-Language Literature Reference Sheet

Every example featured on Slides 5–8 is grounded in recent (2025–2026), English-language scholarly literature (detailed per-paper methodology and AI-disclosure summaries live in [paper_summaries/](./paper_summaries/)):

### STEM
1. **Sharpton, T., Davis II, E. W., & Alexiev, A. (2026).** *A practical risk framework for large language model use in life science research.* **PLOS Computational Biology**, 22(9), e1014776.  
   - **DOI:** `10.1371/journal.pcbi.1014776` (`PMC13581008`)  
   - **Open Repository & Zenodo Archive:** `https://github.com/SharptonLab/PromptLab` (`10.5281/zenodo.20855199`)  
   - **Talking Point:** Unites upstream prompt constraints, risk-calibrated verification, and a 4-question documentation framework (applied to the authors' own `AI disclosure` section). Its CC-BY-4.0 `PromptLab` library tests 24 runnable prompts across 6 models (144 cells, 94.4% pass rate) with 3-reviewer audit trails on a dedicated Git branch (`resubmission-evidence`) and Zenodo DOI.
2. **Bridgeford, E. W., Campbell, I. D., Chen, Z., Lin, Z., Ritz, H., Vandekerckhove, J., & Poldrack, R. A. (2026).** *Twelve quick tips for AI-assisted coding in science.* **PLOS Computational Biology**, 22(7), e1014428.  
   - **DOI:** `10.1371/journal.pcbi.1014428` (`PMC13405308`)  
   - **Companion Jupyter Book:** `https://poldracklab.org/12qt_ai_assisted_coding`  
   - **Talking Point:** Recommends incremental **Git commits** as rollback safety nets before agentic edits (Claude Code, Cursor), externally managed context/memory files, human-authored tests to catch AI-generated **"paper tests,"** and Tip 12 workflow documentation—while noting that stochastic AI chats aren't strictly reproducible, making versioned code primary.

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
