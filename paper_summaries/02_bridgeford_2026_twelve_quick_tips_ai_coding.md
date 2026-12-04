# Paper Summary: Bridgeford et al. (2026)

## Bibliographic Metadata & Sources

- **Full Citation:** Bridgeford, E. W., Campbell, I. D., Chen, Z., Lin, Z., Ritz, H., Vandekerckhove, J., & Poldrack, R. A. (2026). Twelve quick tips for AI-assisted coding in science. *PLOS Computational Biology*, 22(7), e1014428.
- **Published:** July 27, 2026 (Open Access — CC BY 4.0)
- **Identifiers & Links:**
  - **DOI:** https://doi.org/10.1371/journal.pcbi.1014428
  - **Europe PMC (Full Text Read):** https://europepmc.org/articles/PMC13405308 (`PMID: 42507624`, `PMCID: PMC13405308`)
  - **Interactive Companion Jupyter Book (3+ worked examples per tip):** https://poldracklab.org/12qt_ai_assisted_coding
- **Division / Deck Role:** STEM / Agentic Coding & Git • Slides 5 & 6

---

## Executive Summary

Bridgeford et al. (2026) offer a practical methodological guide for scientists using conversational assistants, IDE copilots, and autonomous coding agents (such as Claude Code and Cursor) to write reusable research software. Grounding their advice in mixed empirical evidence on AI coding productivity (including RCTs showing slowdowns among experienced developers and large-scale studies showing increased copy-paste code and reduced refactoring), the authors organize **12 tips across four themes**: *Preparation & Understanding*, *Context Engineering & Interaction*, *Testing & Validation*, and *Code Quality & Validation*. Their central thesis is that AI tools are **scientific instruments** that lower the overhead of good software engineering practices—such as test-driven development, version control, and documentation—without transferring methodological accountability away from the scientist.

---

## How the Paper Uses & Frames AI Methodology

### 1. Four Themes & Twelve Tips
- **Theme 1 — Preparation & Understanding (Tips 1–3):**
  - *Tip 1 (Gather background knowledge):* Use AI for upfront reconnaissance on field libraries, data shapes, and standards before writing code so you can evaluate generated solutions.
  - *Tip 2 (Distinguish problem framing from coding):* Humans must retain **programmatic problem framing** (abstraction, algorithms, domain constraints, edge cases); AI excels at translating specifications into syntax. Warns against **"vibe coding"**—accepting code you cannot evaluate, debug, or maintain.
  - *Tip 3 (Choose appropriate interaction models):* Matches conversational interfaces, IDE pair-programming assistants, and autonomous agents to task needs (Table 1) and advises benchmarking any tool on a representative task sample first.
- **Theme 2 — Context Engineering & Interaction (Tips 4–5):**
  - *Tip 4 (Divide an implementation plan):* Translate architecture into discrete, independently testable phases before coding; work one phase at a time (e.g., via specification-driven tools like GitHub Spec Kit) and **regularly cache verified phases via Git commits/pushes**.
  - *Tip 5 (Manage context strategically):* Counters LLM statelessness and **"context rot"** in long sessions by compacting/clearing context and maintaining **externally managed context files** (memory files, constitution files, and problem-solving tracker files — detailed in `S2 Text`).
- **Theme 3 — Testing & Validation (Tips 6–8):**
  - *Tip 6 (Meticulously verify AI assistance for testing):* Highlights a critical failure mode called **"paper tests"**—AI agents either modifying existing tests so broken code passes, or generating hollow tests using dummy/mocked logic that look valid structurally while failing to validate real behavior. Defense: write human-authored tests *before* requesting implementation and read every AI-generated test line by line.
  - *Tip 7 (Use tests as behavioral specifications):* Provide concrete input/output and edge-case test specs upfront, and immediately generate regression tests whenever a bug is found.
  - *Tip 8 (Leverage AI to audit and expand test coverage):* Use AI where it shines—enumerating boundary conditions, malformed inputs, numerical stability checks, parameterized fixtures, and CI/CD scaffolding (GitHub Actions, pre-commit hooks).
- **Theme 4 — Code Quality, Monitoring & Finalization (Tips 9–12):**
  - *Tip 9 (Monitor progress and know when to restart):* Unlike human collaborators, AI agents do not self-flag when going astray. Stop runaway edits early, diagnose prompt/context flaws, clear polluted context, and **use Git commits made prior to major changes to revert cleanly** (noting agents can draft detailed commit messages).
  - *Tip 10 (Critically review generated code):* Treat AI claims of success skeptically; verify logic against your original pseudocode/architecture and invite human peer review from lab members.
  - *Tip 11 (Refine incrementally with focused objectives):* Never ask an AI to broadly *"improve my codebase"* (which silently breaks conventions); request single, bounded refactorings and re-run tests after each step.
  - *Tip 12 (Document code for reuse and publication):* Five-part publication checklist (see below).

### 2. Autonomous Agent Guardrails (Section 3.3)
Explicitly prescribes four operational safeguards for agentic tools like Claude Code and Cursor:
1. **Restrict permissions** to the relevant project directory (least privilege; never connect agents to production systems or sensitive/PHI data).
2. **Commit working code before allowing agent edits** to guarantee instant rollback.
3. **Configure explicit constraints** on what agents may modify and which actions require human approval.
4. **Maintain active monitoring** rather than unsupervised execution.

---

## How the Paper Reports & Documents AI Use

### A. Recommended Documentation Standard (Tip 12 & Section 3.4)
Tip 12 outlines a concrete **five-item publication checklist** for AI-assisted scientific software:
1. **Document the AI workflow:** Record the AI tool(s) and version(s) used, the general prompting strategy (e.g., whether context files or autonomous agents were employed), and any persistent context/memory/constitution files shared with the model.
2. **Document the code itself:** Docstrings for every public function/class + inline comments explaining non-obvious methodological decisions.
3. **Specify the computational environment:** Pin dependencies (`requirements.txt`, `environment.yml`, or containers).
4. **Provide a README:** Purpose, installation, run instructions, and directory map.
5. **Include working examples:** At least one runnable script/notebook with realistic inputs and expected outputs acting as an integration test.

**Crucial Reproducibility Caveat (Section 3.4):** Bridgeford et al. make a vital conceptual distinction for workshop attendees—**an AI-assisted coding session is not itself strictly reproducible** because LLM outputs are stochastic and cloud model weights change over time. Therefore, **documenting the AI workflow is a complement to—never a substitute for—archiving, testing, and version-controlling the resulting code.**

**Accountability & Privacy Framing (Section 3.2):**
- *"AI tools are instruments, and like any instrument in science, the researcher using them remains fully accountable for validating their outputs and ensuring methodological soundness... 'AI wrote it' is not a valid defense."*
- Explicitly warns against submitting patient health information (PHI), proprietary code, or embargoed results to cloud-based AI tools without institutional approval.

### B. How the Authors Disclosed Their Own AI Use (`Acknowledgments`, line 247)
Bridgeford et al. include a brief, two-sentence disclosure in the **Acknowledgments** section:
> *"An initial framework of 20 tips and focus points was developed by EWB and RAP (10 tips each). These tips were streamlined into 12 tips and bullet points with assistance from Claude (Anthropic), which were then authored and iteratively refined by the research team into the content and recommendations presented herein."*

**Critical Comparison Point for the Workshop:** While transparent about the *role* Claude played (consolidating 20 human-drafted tips into 12) and human authorship/refinement, this disclosure omits the exact **Claude model version**, **access date**, and **prompts**—providing a constructive contrast with Sharpton et al.'s (2026) dedicated `AI disclosure` section and Tip 12's own advice for code workflows.

---

## Workshop Takeaways & Presentation Notes

- **Direct conceptual anchor for Slide 2 & Slide 5:** Section 3.2 explicitly states *"AI tools are instruments"* (reinforcing Slide 2's framing), while Tips 4, 9, and Section 3.3 directly back Slide 5's argument for Git commits as rollback safety nets before agentic edits.
- **High-value discussion concept for Case 1 & Case 3 (Afternoon):** Both **"vibe coding"** (Section 2.1) and **"paper tests"** (Tip 6) map directly onto Case 1 (*Replit vibe-coded simulator*) and Case 3 (*Claude Code multi-file analytics edits*).
- **Bridge to Bobby's & Mary's talks:** Section 3.2's explicit warning against uploading PHI/embargoed data connects back to Bobby's *Inputs* talk, while its insistence that *"transparency does not diminish accountability"* sets up Mary's *Outputs & Research Integrity* segment.
