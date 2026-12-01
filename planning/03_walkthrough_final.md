# Walkthrough: Mike's Portion — Graphic-Heavy & Literature-Backed Redesign

## What Changed

Following your feedback, [Slidedeck_Mike.pptx](../Slidedeck_Mike.pptx) was rebuilt from the ground up into a **10-slide graphic-heavy presentation** backed by **verified, English-language 2025–2026 peer-reviewed literature** across STEM, Humanities, and Social Sciences, while keeping the original [Slidedeck.pptx](../Slidedeck.pptx) untouched:

1. **[render_graphics.py](../render_graphics.py)** *(NEW)* — Generates 11 crisp **300-DPI flat-vector diagrams, custom icons, charts, and realistic UI mockups** (saved in `assets/`) color-matched to the FSU Creative Theme (`#782F40` Garnet, `#CEB888` Gold, `#415563` Slate, `#2B7A75` Teal), with zero raster/AI-generated art and zero missing font glyphs.
2. **[build_mike_deck.py](../build_mike_deck.py)** & **[Slidedeck_Mike.pptx](../Slidedeck_Mike.pptx)** *(UPDATED)* — Slashed on-slide body text by **~75%** (Slides 2–8 carry just **13–24 words** of slide chrome above their hero visual), moved detailed explanations and literature talking points into paced speaker notes (staying strictly inside the 10-minute cap), and gave each discipline its own spacious visual spotlight slide:
   - **Slide 5 (Git & Agentic AI)** + **Slide 6 (STEM)**: **Sharpton, Davis II & Alexiev (2026)** (*PLOS Comp Biol*, DOI: `10.1371/journal.pcbi.1014776`, `github.com/SharptonLab/PromptLab`) and **Bridgeford et al. (2026)** (*PLOS Comp Biol*, DOI: `10.1371/journal.pcbi.1014428`).
   - **Slide 7 (Humanities)**: **Humphries, Leddy, Downton et al. (2025)** (*Historical Methods* 58(3):175–193, DOI: `10.1080/01615440.2025.2500309`) and **Ma, Zhang & Wisnicki (2025)** (`arXiv:2507.03216`).
   - **Slide 8 (Social Sciences)**: **Than, Fan, Law, Nelson & McCall (2025)** (*Sociological Methods & Research* 54(3):849–888, DOI: `10.1177/00491241251339188`, `osf.io/wg82k`).
   - **Slide 10 (Afternoon Case Studies)**: Streamlined visual cards with custom header graphics and 2 punchy questions per case.
3. **[mike_facilitator_guide.md](../mike_facilitator_guide.md)** *(UPDATED)* — Updated pacing cue sheet for Slides 1–10 plus a **Verified English-Language Literature Reference Sheet** (full citations, DOIs, repository links, and concise verbal talking points).

---

## Visual Verification of All 10 Slides

Every slide was audited programmatically (0 bounds violations, 0 FSU logo collisions, speaker notes populated on all 10 slides) and visually inspected across two render passes (fixing 5 micro-details on pass 2: 4-card right border margins on Slides 2 & 9, exact red strikethrough width on Slide 4, single-line literature kicker pills on Slides 6–8, extra clearance under the threshold line on Slide 8, and browser title padding on Slide 10).

> [!NOTE]
> Quick Look thumbnails substitute a fallback serif font for slide titles; opening [Slidedeck_Mike.pptx](../Slidedeck_Mike.pptx) in Microsoft PowerPoint renders the embedded FSU `Open Sans` / `Open Sans SemiBold` fonts cleanly alongside the crisp 300-DPI vector graphics.

````carousel
![Slide 1 — Section Hero](./slides_preview/slide_01.pptx.png)
<!-- slide -->
![Slide 2 — Memory Fades. Documentation Doesn't.](./slides_preview/slide_02.pptx.png)
<!-- slide -->
![Slide 3 — Track at Milestones, Not Keystrokes](./slides_preview/slide_03.pptx.png)
<!-- slide -->
![Slide 4 — Everyday Tracking Tools (No Code Required)](./slides_preview/slide_04.pptx.png)
<!-- slide -->
![Slide 5 — When AI Edits Your Files Directly: Enter Git](./slides_preview/slide_05.pptx.png)
<!-- slide -->
![Slide 6 — Literature Spotlight: STEM](./slides_preview/slide_06.pptx.png)
<!-- slide -->
![Slide 7 — Literature Spotlight: Humanities](./slides_preview/slide_07.pptx.png)
<!-- slide -->
![Slide 8 — Literature Spotlight: Social Sciences](./slides_preview/slide_08.pptx.png)
<!-- slide -->
![Slide 9 — Four Habits to Start Tomorrow + Q&A](./slides_preview/slide_09.pptx.png)
<!-- slide -->
![Slide 10 — Case Study Discussion: Process & Methods Lens](./slides_preview/slide_10.pptx.png)
````

---

## Validation Results

| Check | Result |
| :--- | :--- |
| Original [Slidedeck.pptx](../Slidedeck.pptx) untouched | Passed (`637,179` bytes, original mtime preserved) |
| 300-DPI vector graphics (`render_graphics.py`) | Passed (`11` transparent PNGs, `0` font/glyph warnings) |
| Deck build (`build_mike_deck.py`) | Passed (`exit 0`, `10` slides built) |
| On-slide text density | Passed (Slides 2–8: `13–24` main words each; ~75% reduction vs. v1) |
| Geometry, safe-margin & FSU logo clearance audit | Passed (`0` issues across all 10 slides) |
| English-language literature verification | Passed (all 5 cited 2025–2026 works verified in English with DOIs) |
| Full visual inspection (pass 1 → pass 2 polish) | Passed (all 10 slides verified clean) |
