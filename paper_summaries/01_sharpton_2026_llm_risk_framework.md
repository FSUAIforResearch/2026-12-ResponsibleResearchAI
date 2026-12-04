# Paper Summary: Sharpton, Davis II & Alexiev (2026)

## Bibliographic Metadata & Sources

- **Full Citation:** Sharpton, T., Davis II, E. W., & Alexiev, A. (2026). A practical risk framework for large language model use in life science research. *PLOS Computational Biology*, 22(9), e1014776.
- **Published:** September 16, 2026 (Open Access — CC BY 4.0)
- **Identifiers & Links:**
  - **DOI:** https://doi.org/10.1371/journal.pcbi.1014776
  - **Europe PMC (Full Text Read):** https://europepmc.org/articles/PMC13581008 (`PMID: 42748119`, `PMCID: PMC13581008`)
  - **Companion Open-Source Repository (`PromptLab`):** https://github.com/SharptonLab/PromptLab
  - **Zenodo Archives:** https://doi.org/10.5281/zenodo.21170206 (v1.1.0 panel evaluation cited in paper) • https://doi.org/10.5281/zenodo.20855199 (concept DOI)
- **Division / Deck Role:** STEM • Slide 6 (*Auditable AI Code & Prompt Repositories*)

---

## Executive Summary

Sharpton, Davis II, and Alexiev (2026) argue that existing guidance for using large language models (LLMs) in life science research splits prompting and verification into separate silos, leaving scientists either checking every output exhaustively or trusting fluent text uncritically. They propose a **three-layer, risk-calibrated framework** uniting (1) **upstream prompt design** to narrow failure modes before output is generated, (2) **downstream verification scaled to risk** across output verifiability, researcher domain expertise, and consequence of error, and (3) **proportional documentation and accountability**. To make the framework immediately actionable, the authors accompany the paper with six supplementary implementation guides (`S1–S6 Files`) and an open-source CC-BY-4.0 GitHub/Zenodo repository (**PromptLab**) containing 24 runnable, failure-mode-annotated prompts tested across a 6-model panel.

---

## How the Paper Uses & Frames AI Methodology

### 1. Core Architectural Premise
- Treats LLMs as statistical next-token predictors rather than truth-retrieval engines, highlighting **four characteristic failure modes**: **hallucination** (fluent fabrication, especially severe on specialized or frontier life-science topics), **sycophancy** (RLHF-induced agreement compounding researcher confirmation bias), **overconfidence**, and **plausible-but-incorrect chain-of-thought reasoning**.
- Treats **tool-augmented assistants** (web search, file reading, code execution, cross-session memory) as the default case in 2026, noting that tools relocate rather than eliminate verification risk (e.g., models can misread retrieved sources or execute syntactically valid but logically flawed code).

### 2. Layer 1 — Upstream Prompt Design as Risk Management
- Every research prompt should contain **four core components** (Fig 1): **Context**, **Task specification**, **Constraints** (e.g., *"never infer"*, *"do not generate citations"*, explicit `"NR"` null values for missing data), and **Output format**.
- For systematic extraction at scale, the paper recommends **API-enforced structured JSON schemas** (via JSON/structured-output modes or tool calling) with confidence flags so low-confidence fields automatically queue for human review—while warning that schema compliance guarantees *form*, never *truth*.
- Summarizes advanced techniques: **chain-of-thought** (exposes reasoning steps, though fluent reasoning can rest on false premises), **iterative targeted revision**, **meta-prompting** (having the model ask clarifying questions first), **few-shot examples**, and **cross-model validation** (running prompts across models from *different providers* because models favor their own outputs; disagreement reliably flags claims to audit).
- Pre-verification prompt diagnostics: testing a prompt on a **known-answer case** and running multiple generations to detect underspecified tasks via output inconsistency.

### 3. Layer 2 — Risk-Calibrated Downstream Verification
- Matches checking effort across **three dimensions** (Fig 2):
  1. **Output verifiability** (directly testable code/citations vs. subjective interpretation).
  2. **Researcher domain expertise** (ability to recognize subtle domain errors).
  3. **Consequence of error** (brainstorming vs. published statistics or clinical guidelines).
- Maps tasks to three escalating tiers: **Green** (spot-check, low stakes within expertise), **Amber** (systematic verification, publication-bound or elevated stakes), and **Red** (mandatory external/expert validation outside researcher's expertise—e.g., consulting a statistician regardless of how plausible LLM statistical advice sounds).
- Lists four universal **red flags** requiring immediate audit: results matching expectations *too* perfectly (sycophancy), unfamiliar citations in one's own field, unsourced precise statistics, and confident advice outside one's domain.
- Applies both layers across five concrete life-science tasks: **literature synthesis** (prohibit citation generation; verify every citation against the primary source by hand; never ask an LLM to verify its own citations), **writing assistance** (*scaffold* vs. *crutch* distinction), **code generation** (highest verifiability, but watch for silent logic bugs using known-answer and edge-case tests), **statistical reasoning** (require assumption enumeration + external check), and **administrative tasks** (lowest risk entry point).

### 4. Empirical Testing of the `PromptLab` Repository
- Developed **24 runnable prompts** organized by task (`fundamentals/`, `literature/`, `writing/`, `code/`, `statistics/`, `validation/`, `documentation/`), each following a standardized metadata format (*Task Description, When to Use / When NOT to Use, Prompt with `{PLACEHOLDERS}`, Example Input/Output, Standardized Test Input, Failure Modes, Verification Requirements, Model Notes*).
- Evaluated all 24 prompts on **2026-06-25** across a fixed **6-model panel** (`Claude Sonnet 4.6`, `Claude Opus 4.7`, `GPT-5.5`, `Gemini 2.5 Pro`, `NVIDIA Nemotron 3 Super 120B`, and `StepFun Step-3.7 Flash`) at **`temperature = 0.0`** where supported (reasoning models used enforced provider defaults), producing a **144-cell evaluation matrix** (plus a legacy `2026-02-04` Claude Opus 4 column retained for shelf-life comparison).
- **Results:** 24/24 prompts passed the panel threshold (≥4 of 6 models passing); overall cell pass rate was **94.4%** (`Claude Sonnet 4.6`, `Claude Opus 4.7`, and `GPT-5.5` passed 24/24; `Gemini 2.5 Pro` 23/24; `Nemotron 3 Super 120B` 21/24; `Step-3.7 Flash` 20/24). The 8 `Needs-revision` cells included two undisputed methodological failures on Step-3.7 Flash (citation fabrication and missed extraction), three truncation issues, and three single-reviewer flags resolved conservatively.
- All three authors independently graded outputs against `guides/verification-checklist-extended.md` using a browser-based static review tool (`docs/`). On the 118-cell 3-way overlap, inter-reviewer agreement reached **Fleiss's κ = 0.554** (pairwise Cohen's κ: 0.378–0.717), archived transparently on a dedicated Git branch (`resubmission-evidence`) so `main` stays uncluttered.

---

## How the Paper Reports & Documents AI Use

### A. Recommended Documentation Standard (Section 6)
Three core principles:
1. **Unconditional human accountability:** LLMs cannot be authors; disclosure never transfers responsibility.
2. **Proportional logging (anti-bureaucracy):** *"Comprehensive logging of every interaction is neither practical nor necessary; what matters is describing the role models played and how outputs were verified."*
3. **Prompts as methodology:** Whenever prompts systematically shape research outputs, exact prompts or templates must be published alongside analytical methods.

Four practical documentation questions researchers should answer in a Methods section or supplement:
1. **What models were used** (including version or access date)?
2. **What purposes did they serve** (task scope and boundaries)?
3. **How were outputs verified** (checks, tests, primary-source audits)?
4. **What human judgment was applied** (revisions, overrides, authorship responsibility)?

### B. How the Authors Disclosed Their Own AI Use (`AI disclosure`, pp. 156–166)
Sharpton et al. serve as the **gold-standard exemplar** among all five workshop papers—explicitly applying their own four-question framework and companion repository template to their own manuscript:
- **Models & access dates:** Disclosed using **Claude (Anthropic)** via its web interface and via **Claude Code** during **January–March and June–July 2026** for drafting/refining prose, structural improvements, and drafting supplementary materials, plus developing the `PromptLab` prompts with Claude Code.
- **Explicit boundaries:** Stated that all scientific content, claims, and interpretations are the authors' own, that **the model was not used to generate citations**, and that **all figures were author-created** (no generative-AI images).
- **System-under-test reporting:** Documented all six panel model names, exact capture date (`2026-06-25`), temperature setting (`0.0` vs. reasoning-model defaults), and persistent Zenodo DOI (`10.5281/zenodo.21170206`).
- **Verification & accountability:** Reported applying their own pre-publication verification checklist to the manuscript and supplements (checking every citation against its primary source and verifying factual/statistical claims) and having all three authors independently audit every panel test cell, affirming *"No AI system is an author."*

---

## Workshop Takeaways & Presentation Notes

- **Direct validation for Slides 2 & 3:** Section 6 almost verbatim echoes our core framing—four lightweight questions instead of keystroke logging—making Sharpton et al. an ideal citation to cite verbally on Slides 2–3 as well as Slide 6.
- **Git + Zenodo workflow model:** Keeping raw review audit trails on a separate Git branch (`resubmission-evidence`) and minting a Zenodo concept DOI (`10.5281/zenodo.20855199`) directly illustrates Slide 5's `GitHub → Zenodo (DOI)` pattern.
- **Accuracy nuance for Slide 6:** Note that `SharptonLab/PromptLab` is a **task-organized prompt, diagnostics, and verification-template library** (with `tests/SUMMARY.md` and per-cell test logs), rather than a single biological analysis script repository—useful nuance to keep accurate when speaking to Slide 6.
