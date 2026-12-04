# Paper Summary: Than, Fan, Law, Nelson & McCall (2025)

## Bibliographic Metadata & Sources

- **Full Citation:** Than, N., Fan, L., Law, T., Nelson, L. K., & McCall, L. (2025). Updating "The Future of Coding": Qualitative Coding with Generative Large Language Models. *Sociological Methods & Research*, 54(3), 849–888.
- **Preprint Read (Full Text, R2-final, 77 pp. including Tables & Appendices A–F + Online Appendix):** SocArXiv preprint `wg82k_v2` (published April 18, 2025).
- **Identifiers & Links:**
  - **Published DOI:** https://doi.org/10.1177/00491241251339188
  - **SocArXiv Preprint (Full Text Read):** https://osf.io/wg82k / https://osf.io/preprints/socarxiv/wg82k_v2 (`DOI: 10.31235/osf.io/wg82k_v2`)
  - **Code & Output Sharing Statement:** Authors Note & OSF metadata state full copyrighted news articles cannot be posted publicly, while direct LLM outputs and code are slated for GitHub.
- **Division / Deck Role:** Social Sciences • Slide 8 (*Human–LLM Qualitative Coding*)

---

## Executive Summary

Than, Fan, Law, Nelson, and McCall (2025) test whether instruction-tuned generative LLMs—specifically three **open-source local models run via Ollama** (`Llama3:70b`, `Llama3.1:70b`, `Gemma2:27b`) and proprietary **`GPT-4`**—can replicate and augment traditional iterative qualitative coding on long-form, nuanced social science texts. Benchmarking against a human hand-coded corpus of **1,253 U.S. newsweekly articles** (1980–2012, mean 1,089 words) coded for explicit and implicit coverage of economic inequality (McCall 2013), they find that zero-shot LLMs match acceptable human intercoder reliability and approach prior supervised machine learning (`weighted F1` up to `0.83` on relevance and `0.77` on inequality), with open-source models trailing GPT-4 by only **0.01–0.03 F1**. Rather than replacing qualitative scholars, the authors propose a **Researcher–LLM–Researcher workflow** combining iterative codebook-derived prompts, 1-sentence natural-language justifications, **interprompt and intermodel reliability (Fleiss's κ = 0.62–0.88)**, majority voting, and targeted human hand-coding of ambiguous disagreement cases.

---

## How the Paper Uses & Reports AI Methodology

### 1. Corpus, Task & Ground-Truth Benchmark
- **Dataset:** 1,253 long-form articles from *Time*, *Newsweek*, and *U.S. News & World Report* (1980–2012; mean length **1,089 words / 1,389 tokens**, ranging up to ~10,000 tokens), originally hand-coded by >6 trained graduate/undergraduate RAs using a **14-page single-spaced hand-coding guide** (summary reproduced in Appendix A).
- **Why this task is hard:** Detecting economic inequality requires **holistic, full-document reading**—often relying on implicit cultural/relational cues across separate paragraphs (e.g., contrasting yachts and welfare with a snarky tone without ever using the words "rich," "poor," or "inequality"). Sentence/paragraph chunking failed during early pilots (Footnote 4).
- **Two-step sequential binary classification (Table 1):**
  1. *Step 1 (`N = 1,253`):* Relevant (categories 1–3) vs. Irrelevant (category 4).
  2. *Step 2 (`N = 786` relevant articles):* Mentions economic inequality explicitly/implicitly (category 1) vs. other economic topics (categories 2–3).

### 2. Models, Deployment Platform & Reproducibility Settings
- **Four main models compared:**
  - **Open-source (pre-quantized, run locally via Ollama / `llama.cpp`):** `Llama3:70b` (8,182-token context), `Gemma2:27b` (8,182-token context), `Llama3.1:70b` (128,000-token context).
  - **Closed-source benchmark:** `GPT-4` (8,182-token context; preliminary prompt exploration also used `GPT-3.5 Turbo`, reported in Online Appendix).
- **Explicit parameter & cost reporting:**
  - Set **`temperature = 0`** and a **fixed seed** across all tests (while candidly noting in Footnote 7 that `temperature = 0` may not guarantee full determinism depending on undocumented model engineering).
  - Reported **API cost**: `$50–$70` per GPT-4 test run vs. free local open-source execution.
  - Reported **hardware & runtimes** in Appendix F for fine-tuning benchmarks (`bert-base-uncased` on GPT-3.5 Turbo summaries: 3 days on a MacBook Pro i9, 5–9 hours on NVIDIA A6000/A100; LoRA fine-tuning of `Gemma2` on NVIDIA H100 80GB: ~29 min/run across 20 runs).
  - Candidly acknowledged **Ollama quantization** as a reproducibility-vs.-performance trade-off (Footnote 2) and **potential training-data contamination** since U.S. newsweeklies likely appear in LLM pretraining corpora (Section 7.2).

### 3. Systematic Prompting Experiments & Verbatim Documentation
All core prompt templates (Table 2), preliminary prompt variations (Appendix C & Online Appendix Tables OA1–OA2), and every researcher- and LLM-generated category definition (Appendix D) are published verbatim:
- **Core prompt anatomy (Table 2):**
  1. System role: `"You are a news classifier."`
  2. Meta-statement framing the domain.
  3. Optional definition (`"Read this definition: " + def`).
  4. Full article title + text (`"Read this article: " + text`, truncated only if exceeding context window).
  5. **Command placed at the END** requesting a binary label *plus a 1-sentence justification* (Appendix C proved placing the command first caused verbose, unparseable summaries that broke replication).
- **Three definition conditions tested × Zero-shot & Few-shot:**
  - *No definition (baseline):* Relevant `F1 = 0.74–0.83`; Inequality `F1 = 0.70–0.74`.
  - *Researcher-generated definition (distilled from 14-page codebook):* Relevant `F1 = 0.73–0.83`; Inequality `F1 = 0.69–0.77` (`GPT-4` peak `0.77`, `Gemma2` `0.74`).
  - *LLM-generated definition (2-step LLM summarization of the codebook + appendix, hand-merged to remove duplicates):* Hurt coarser relevance coding (`F1 = 0.59–0.81`) but slightly improved open-source models on nuanced inequality coding (`Llama3` `0.75`, `Gemma2` `0.75`, while `GPT-4` dropped sharply to `0.59`!).
  - *Few-shot (2 full-length example articles):* Degraded open-source models (`Gemma2` dropped to `0.59–0.60`), likely due to context overload with three long documents, while `GPT-4` held steady at `0.75`.
  - *Fine-tuning check (Appendix F):* Fine-tuned `BERT` (`F1 = 0.82` relevant, `0.67` inequality) and LoRA fine-tuned `Gemma2` (collapsed into classifying nearly all articles relevant at ≥600 training samples) failed to outperform zero-shot instruction-tuned LLMs.

### 4. Qualitative Interpretability & Interprompt / Intermodel Reliability (Sections 6.5–6.6)
Two methodological innovations that directly generalize to researchers *without* pre-existing ground-truth labels:
1. **1-Sentence Natural Language Justifications:** Requiring the LLM to explain *why* in one sentence exposes which concepts triggered the classification (e.g., correctly noting when an affirmative-action article also discussed wealth concentration), letting researchers audit model reasoning just as they would debrief human RAs.
2. **Interprompt & Intermodel Reliability (`Fleiss's κ`):**
   - Across prompts and models, Fleiss's κ ranged from **`0.62` to `0.88`**.
   - **Majority voting** across ≥2 prompts or models did not dramatically raise the ceiling (`0.84` vs. `0.83`), but **dramatically raised the accuracy floor** (lowest F1 jumped from `0.59` to `0.75`), screening out unpredictable single-model/single-prompt failures.
   - **Strategic Human Triage:** Three prompts or models agreed unanimously on **74% to 91%** of documents—allowing researchers to spot-check unanimous cases and concentrate deep human qualitative coding on the **9% to 26%** of ambiguous disagreement cases!

---

## How the Paper Reports & Documents AI Use

### A. Methodological Transparency & Open-Source Stance
- **Strong open-source advocacy (Section 3 & Table 4):** Explicitly recommends **against** closed proprietary models like GPT-4 for academic social science—citing hidden training data, silent unannounced model updates that break reproducibility, and API costs—and demonstrates empirically that local open-source models (`Llama3`, `Gemma2`) match GPT-4 within 0.01–0.03 F1 on zero-shot qualitative coding.
- **Exhaustive methodological appendices:** Publishes the coding guide summary (Appendix A), prior SML baseline (Appendix B), prompt-order sensitivity tests (Appendix C), all researcher- and LLM-generated definitions across all 4 models (Appendix D), interprompt/intermodel reliability & majority-voting tables (Appendix E), fine-tuning hardware/hyperparameters (Appendix F), and exploratory GPT-3.5/4.0 prompt logs (Online Appendix).
- **Copyright-aware data sharing (Authors Note & OSF metadata):** Transparently explains why the copyrighted newsweekly corpus cannot be posted publicly, while committing to share direct LLM outputs and analysis code on GitHub.

### B. Self-Disclosure of AI Use in Manuscript Preparation
- All reported AI use in the paper is **experimental/methodological** (using GPT-3.5 Turbo, GPT-4, Llama3, Llama3.1, Gemma2, and BERT as research instruments, including GPT-3.5 Turbo for summarizing long articles for the BERT benchmark in Appendix F and LLMs for generating draft codebook definitions in Section 6.4).
- The preprint contains **no separate statement** regarding whether generative AI was used for manuscript writing, copyediting, or formatting.

---

## Workshop Takeaways & Presentation Notes

- **Powerhouse methodological model for Slide 8:** The **Researcher–LLM–Researcher workflow** (Table 4), **1-sentence justifications**, **interprompt/intermodel Fleiss's κ**, and **majority voting + human review of the 9–26% disagreement cases** give qualitative social scientists a rigorous, concrete audit protocol.
- **Silent model drift & open models:** Section 3 directly reinforces Slide 2's *Model Drift* trigger—highlighting that closed cloud models update without notice and making the case for local open-weight models (via Ollama) when reproducibility and privacy matter.
- **Important accuracy correction to keep in mind for Slide 8 & Facilitator Guide:**
  - `https://osf.io/wg82k` resolves specifically to the **SocArXiv Preprint** (`DOI: 10.31235/osf.io/wg82k_v2`, which *is* permanently hosted on OSF Preprints and unaffected by the OSF Projects sunset!), containing the full paper plus Appendices A–F (codebook summary, verbatim prompts, and agreement tables).
  - The Authors Note states that analysis code and direct LLM outputs are shared on **GitHub** (not an OSF Project), while copyrighted source articles cannot be posted publicly—worth keeping precise when presenting Slide 8!
