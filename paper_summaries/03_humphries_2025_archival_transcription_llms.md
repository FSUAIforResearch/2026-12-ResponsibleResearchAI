# Paper Summary: Humphries, Leddy, Downton et al. (2025)

## Bibliographic Metadata & Sources

- **Full Citation:** Humphries, M., Leddy, L. C., Downton, Q., Legace, M., McConnell, J., Murray, I., & Spence, E. (2025). Unlocking the Archives: Using Large Language Models to Transcribe Handwritten Historical Documents. *Historical Methods: A Journal of Quantitative and Interdisciplinary History*, 58(3), 175–193.
- **Preprint Read (Full Text, 29 pp.):** Humphries et al. (2024, Nov 2). *Unlocking the Archives: Large Language Models Achieve State-of-the-Art Performance on the Transcription of Handwritten Historical Documents.* `arXiv:2411.03340v1 [cs.CV]`.
- **Identifiers & Links:**
  - **Published DOI:** https://doi.org/10.1080/01615440.2025.2500309
  - **arXiv Preprint (Full Text Read):** https://arxiv.org/abs/2411.03340 (PDF: https://arxiv.org/pdf/2411.03340.pdf)
  - **Open-Source Software & Evaluation Scripts (`Transcription Pearl`):** https://github.com/mhumphries2323/Transcription_Pearl
- **Division / Deck Role:** Humanities • Slide 7 (*Transparent Archival Transcription*)

---

## Executive Summary

Humphries et al. (2025) systematically benchmark three frontier multimodal LLMs (`gpt-4o-06-08-2024`, `Claude Sonnet-3.5`, and `Gemini 1.5 Pro 002`) against specialized Handwritten Text Recognition (HTR) software (Transkribus PyLaia and Titan Super Model) on a real-world corpus of 50 handwritten 18th- and 19th-century English archival documents. They introduce **Transcription Pearl**, a 3,907-line open-source Python GUI enabling historians to run batch API transcription and secondary correction passes without fine-tuning or image preprocessing. While single-pass LLMs outperformed out-of-the-box Transkribus at ~50× the speed and ~1/50th the cost, the paper's standout methodological findings are that (1) **homogeneous LLM self-correction fails**, whereas (2) **heterogeneous cross-model correction** (especially Claude Sonnet-3.5 correcting Transkribus Titan outputs) achieves near-human accuracy (**1.8% modified CER / 3.5% modified WER**; **3.0% strict CER / 9.0% strict WER**).

---

## How the Paper Uses & Reports AI Methodology

### 1. Exact Models, APIs & Hyperparameters Reported
The paper models rigorous methodological reporting for Humanities LLM benchmarks:
- **Models pinned with exact identifiers:** OpenAI `gpt-4o-06-08-2024`, Anthropic `Claude Sonnet-3.5`, and Google `Gemini 1.5 Pro 002` (plus early contamination testing on `Gemini-1.5-Pro-001`), compared against Transkribus `PyLaia` and `Titan Super Model`.
- **Why APIs over chat windows:** Explicitly explains that programmatic APIs (via `Transcription Pearl`) allow exact prompt/parameter control, batch JSON handling, retry logic (up to 3 attempts), asynchronous parallel calls, and stronger commercial API data-retention guarantees (no training on inputs).
- **Exact hyperparameters:** `temperature = 0.0` (maximizing determinism) and `Top-P = 1.0`, zero-shot prompting, images resized to max `2048 px` on the longest side.
- **Open-source limitation acknowledged:** Notes they could not test local open-weight models like Llama 3.2 due to local compute constraints.

### 2. Verbatim Prompts Published in Full (pp. 11–12)
Both the **Transcription** and **Correction** System + User prompts are published word-for-word in the main text:
- **Transcription System Message (excerpt):** Instructs the model to minimize CER/WER, work *"character by character, word by word, line by line"*, *"retain spelling errors, grammar, syntax, and punctuation as well as line breaks"*, include headers/footers/marginalia/insertions/page numbers where indicated by the author, and output `"Transcription:"` followed only by the transcript.
- **Correction System Message (excerpt):** Supplies both the `<Rough Transcription>` text and the original handwritten page image, instructing the model to preserve original spelling, syntax, punctuation, line breaks, and catchwords, pay special attention to misread digits, and output `"Corrected Transcript:"`.

### 3. Training-Data Contamination Audit & Private Ground-Truth Design
A standout methodological contribution directly relevant to responsible AI research:
- During pilot testing, `Gemini-1.5-Pro-001` refused to transcribe documents from major digitized collections (McGill University, Harvard University Archives, University of Michigan's William Clements Library) with a **`"recitation"` stop reason**—revealing that publicly digitized archives had already been ingested into frontier model training sets, which artificially deflated CER/WER by several standard deviations.
- To prevent benchmark leakage, the team constructed an **unpublished 50-page (9,911-word) ground-truth corpus** from researchers' own North American fur-trade photographs (1761–1827, 33 distinct hands: 13 B&W microfilm scans, 26 medium/high-res scans, 11 iPhone handheld photos including blurry and dimly lit pages).
- Ground truth was generated via Transkribus and then **manually corrected and proofed by the research team**, documenting editorial rules (marginalia inserted where marked; struck-through text excluded; dates/abbreviations retained).
- **Deliberate Data Withholding for Integrity (Data Availability Statement, p. 29):** Openly shares all software and error-calculation scripts (`CER_WER.py`, `Transcription Pearl`) on GitHub, while **intentionally not publishing the 50-page test corpus online** so it is not scraped into future LLM training data and remains valid for future benchmarking.

### 4. Replicated Evaluation Metrics, Variance & Error Auditing
- Ran every model and pairing **10 independent times** on the 50-page corpus (**500 pages per model per test**), reporting **mean, standard deviation, high, and low** error rates alongside latency and exact USD token cost.
- Reported **two explicit error definitions** computed via open Python scripts (`jiwer`, `difflib`, `nltk`, `inflect`, `enchant`) and exported per-word error CSVs for qualitative analysis:
  - **Strict CER/WER:** Counts *every* capitalization, punctuation, and archaic-spelling divergence as an error.
  - **Modified CER/WER:** Ignores capitalization/punctuation differences and archaic-to-modern spelling normalization (e.g., `employ'd` → `employed`), while still penalizing all other substitutions, digit errors, insertions, and deletions.
- **Key Quantitative Findings:**
  - *Single-pass LLM (best: Claude Sonnet-3.5):* **7.3% strict CER / 15.9% strict WER**; **5.7% modified CER / 8.9% modified WER** (beating Transkribus Titan's 8.0% / 19.7% strict and 6.6% / 13.2% modified) at `$0.0038–$0.0096/page` vs. `$0.26/page` for Transkribus.
  - *Homogeneous self-correction:* Statistically ineffective (~1–2% change; `gpt-4o` actually degraded slightly by 1–2%), confirming that models fail to catch errors consistent with their own statistical weights.
  - *Heterogeneous LLM-to-LLM correction (best: Gemini 1.5 Pro-002 + Claude Sonnet-3.5):* **5.7–5.8% strict CER / 13.8–14.0% strict WER**; **4.1–4.2% modified CER / 6.9–7.0% modified WER** (`~$0.0138/page`).
  - *Hybrid HTR + LLM correction (best: Transkribus Titan + Claude Sonnet-3.5):* **3.0% strict CER / 9.0% strict WER**; **1.8% modified CER / 3.5% modified WER** (`~$0.27/page`), approaching experienced human accuracy (with ~4/5 of remaining strict errors being punctuation, capitalization, or historical spelling modernization).

---

## How the Paper Disclosed Its Own AI Use (`Note on AI Use in this Manuscript`, p. 24)

Humphries et al. include a dedicated, transparent **Note on AI Use in this Manuscript** right before the Funding Statement—distinguishing AI used *as the object of study* from AI used *to build the code and prepare the manuscript*:
> *"GitHub Copilot and Claude Sonnet-3.5 were used to assist with python coding and to generate the documentation for that code; Claude Sonnet-3.5 was used to convert references in the works cited to the correct format; to check the text for errors (specifically: grammar and spelling, missing citation information, formatting, and statistical discrepancies between tables and the text), and to write a first-draft of the abstract."*

**Disclosure Strengths & Minor Gaps:**
- **Strengths:** Names specific tools/models (`GitHub Copilot`, `Claude Sonnet-3.5`) and enumerates granular, bounded roles (Python coding, code docs, bibliography formatting, table-vs.-text statistical cross-checking, abstract first draft).
- **Minor Gaps:** Does not specify access dates/snapshot IDs for the manuscript-assistance passes or state explicitly how authors verified the AI-assisted code/abstract draft (though the empirical results tables and open GitHub code are independently auditable).

---

## Workshop Takeaways & Presentation Notes

- **Stellar Humanities exemplar for Slide 7:** Demonstrates that non-STEM scholars can run highly reproducible, quantitatively audited LLM workflows—publishing exact prompts, model versions, temperature settings, dual strict/modified metrics, variance across 10 runs, and a clear manuscript AI disclosure note.
- **Cross-model checking lesson:** Their empirical proof that **LLMs cannot reliably self-correct their own errors** (whereas a *second, different* model catches them) reinforces Sharpton et al.'s cross-model validation advice and Slide 2/3's insistence on human verification.
- **Two accuracy refinements to keep in mind for Slide 7:**
  1. The `1.8% CER / 3.5% WER` headline figure specifically reflects **modified CER/WER** on the **hybrid Transkribus (Titan) → Claude Sonnet-3.5 correction** pipeline (strict CER/WER for that pipeline is `3.0% / 9.0%`, and pure LLM-to-LLM modified CER/WER is `4.1% / 6.9–7.0%`).
  2. The paper's verbatim prompt focuses on retaining *"spelling errors, grammar, syntax, and punctuation as well as line breaks... headers, footers, marginalia"* (it does not use the phrase `mark [illegible]` shown in Slide 7's illustrative prompt card).
- **Data-privacy & contamination nuance:** Withholding the unpublished benchmark corpus to prevent future training-data leakage is an insightful data-governance nuance for Humanities and Social Science researchers.
