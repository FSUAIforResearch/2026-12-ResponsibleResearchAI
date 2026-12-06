# Paper Summary: Gougherty & Clipp (2024)

## Bibliographic Metadata & Sources

- **Full Citation:** Gougherty, A. V., & Clipp, H. L. (2024). Testing the reliability of an AI-based large language model to extract ecological information from the scientific literature. *npj Biodiversity*, 3, 13.
- **Identifiers & Links:**
  - **Published DOI:** https://doi.org/10.1038/s44185-024-00043-9
  - **Europe PMC Open Access Full Text:** https://europepmc.org/article/PMC/PMC11332232 (`PMC11332232`)
  - **Open Data & R Extraction Script (Figshare):** https://doi.org/10.6084/m9.figshare.24646302
- **Division / Deck Role:** STEM • Slide 6 (*STEM: Auditing LLM Ecological Data Extraction*)

---

## Executive Summary

Gougherty & Clipp (2024) formally benchmarked a scripted Large Language Model (`text-bison-001`) against an independent human reviewer tasked with extracting seven ecological variables from **100 published emerging infectious tree disease reports** (*Plant Disease* "First reports"). The scripted LLM completed extraction in **~5 minutes vs. ~268 minutes** for the human reviewer (**>50× faster**). However, field-by-field auditing revealed a stark accuracy split: the LLM achieved **91.7%–100% accuracy** on discrete/categorical identities (country, pathogen, host), moderate accuracy on sampling year (**72.1%**), and **poor accuracy on quantitative/spatial variables** (**34.0%** exact match on geographic coordinates; **23.8%** overall accuracy on pathogen incidence, including hallucinating `100%` incidence on **53 reports** that contained no incidence data despite explicit instructions to return `NA`). The paper demonstrates both the speed of scripted LLM extraction and why field-level human quality assurance is essential before downstream scientific analysis.

---

## How the Paper Uses & Reports AI Methodology

### 1. Exact Model, API Workflow & Parameters Reported
- **Model pinned by exact version:** Google **`text-bison-001`** (a generative text completion model chosen specifically because it returns structured text without chatty conversational filler).
- **Fully scripted API pipeline (no manual copy-paste):** Accessed via Google's developer API using the `httr` package in **R**, returning pipe-delimited (`|`) rows saved directly to an Excel file.
- **Determinism setting:** Explicitly set **`temperature = 0`** to maximize repeatability and reduce stochastic variance, citing the Vertex AI API parameter reference.
- **Safety-filter refusal logging:** Transparently reported an operational hurdle rarely documented in papers — **13 of 100** plant-disease reports were initially blocked by the API as "derogatory" or "toxic" and only returned outputs after the authors adjusted safety filter thresholds (87 worked at default thresholds).

### 2. Verbatim Prompt Published in Full
The entire extraction prompt is reproduced word-for-word in the *Methods* section, alongside the iterative lessons that shaped it (explicitly requesting scientific names, decimal degrees with negative west/south signs, separate rows for multiple hosts/locations, `NA` for missing data, and pipe `|` delimiters because location names contained commas):
- Requested 7 fields: `(i) Pathogen`, `(ii) Host`, `(iii) Percentage` (incidence), `(iv) Year`, `(v) Location`, `(vi) Country`, and `(vii) Latitude / Longitude` in decimal degrees.
- Explicit guardrail instruction: *"If any of the information is not included in the abstract, use NA. ... Always use scientific names when possible. Do not summarize the abstract. Return only a table."*

### 3. Independent Human Validation & Quantitative Audit
- **Blind human baseline:** Second author (H. L. Clipp), who had not previously worked with the dataset, independently extracted all 100 reports (268 minutes total).
- **Discrepancy adjudication:** First author (A. V. Gougherty) audited every disagreement between the LLM and human reviewer to verify ground truth, explicitly documenting matching tolerances (e.g., `subsp.` / `ssp` / `sp.` taxonomic formatting flexibility).
- **Field-by-Field Reliability Metrics (Exact Matches & Cohen's κ):**
  - **Country:** **100%** exact match (`κ = 1.0`).
  - **Pathogen (N = 103):** **98.1%** exact match (`κ = 0.98`, CI `0.95–1.0`). The lone discrepancy was a subtle plausible-sounding hallucination: the model invented `"Candidatus Phytoplasma alni"` (a name not in the report or published literature) for `"Alder yellows phytoplasma"`.
  - **Host (N = 132):** **91.7%** exact match (`κ = 0.92`, CI `0.87–0.96`); errors were primarily omissions when reports listed multiple hosts.
  - **Year (N = 147 cases):** **72.1%** overall accuracy (mismatches occurred especially for multi-year ranges).
  - **Geographic Coordinates (N = 46 unique report locations):** Only **34.0%** exact match — **16** minor and **8** severe failures converting degrees–minutes–seconds to decimal degrees (placing 2 Australian records east of Japan), plus **2** context errors extracting survey coordinates instead of first-record coordinates and failure to catch an author typo in longitude. Unexpectedly, the LLM also auto-geocoded **70** uncoordinated locations (98.6% correct country, but **3** coordinates fell in bodies of water 40 m–5.2 km offshore).
  - **Pathogen Incidence % (N = 147 cases):** Only **23.8%** overall accuracy — **95 false positives**, including assigning **`100%` incidence to 53 of 100 reports** that reported no incidence data at all (ignoring the explicit `"use NA"` rule). Where an incidence number *was* present, extraction matched **96.2%** (25/26).

### 4. Open Artifacts & Reproducibility
- **Data & Code Availability Statement:** Both the source text of the 100 disease reports and the complete R script to query the API are permanently archived with a citable DOI on **Figshare** (`10.6084/m9.figshare.24646302`).

---

## Key Takeaways for Mike's Workshop (Slide 6)

1. **Concrete, zero-jargon STEM benchmark:** Extracting species, countries, coordinates, and infection percentages from 100 disease reports is immediately understandable across biology, engineering, environmental science, and non-STEM fields.
2. **Averages hide critical failure modes:** Reporting only ">90% accuracy on names" would have missed catastrophic quantitative failures (34% coordinate accuracy, 53 hallucinated `100%` incidence values, and a plausible-sounding invented Latin species name).
3. **Model transparency in practice:** The paper models every core practice from Slides 2–4 — exact model ID (`text-bison-001`), `temperature = 0`, verbatim prompt, documented API refusal adjustments (13/100 reports), blind human audit, and a citable Figshare archive (`10.6084/m9.figshare.24646302`).
