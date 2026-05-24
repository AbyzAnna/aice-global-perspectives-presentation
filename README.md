# AICE Global Perspectives AS — Individual Presentation

Interactive presentation site + editable PPTX for the Cambridge **AICE Global Perspectives AS (9239/03)** individual presentation.

**Research question:** *To what extent can neurobiological interventions treat adolescent sleep disorder resulting from minority stress if they lack integrated psychosocial support?*

## What's in this repo

| File | Purpose |
|---|---|
| `index.html` | Full interactive presentation (sidebar TOC, charts, speaker notes, keyboard nav) |
| `app.js` | Slide rendering + Chart.js drawing + keyboard navigation |
| `content.js` | All slide content (titles, bullets, chart data, speaker notes) — edit here to change the deck |
| `pptx-export.js` | **Browser-side text → .pptx converter** powered by [PptxGenJS](https://gitbrent.github.io/PptxGenJS/) |
| `styles.css` | Site styles (editorial / serif design language) |
| `build_pptx.py` | Python generator for the editable .pptx (uses `python-pptx`) |
| `June2026_9239_03_U0444_####_Presentation.pptx` | Pre-generated editable deck — open in PowerPoint, Keynote, or Google Slides |

## How to use

### Run the site locally

Just open `index.html` in a browser. Everything is static — no build step.

### Use the text → PPTX converter

Scroll past the deck to the **Text → PPTX converter** section.
Paste any narration in this lightweight format:

```
# Slide title
- Bullet one
- Bullet two
> Speaker notes go here.
---
# Next slide
- ...
```

Click **Convert & download .pptx** — you'll get a fully editable PowerPoint file with consistent styling.

### Regenerate the editable PPTX from Python

```bash
python3 -m pip install python-pptx
python3 build_pptx.py
```

Outputs `June2026_9239_03_U0444_####_Presentation.pptx` with real, editable chart objects (not images).

## Submission checklist (from AICE rubric)

- [x] 8–10 minute presentation deck with voiceover-ready speaker notes
- [x] All "AP Seminar" / "IRR" references replaced with "AICE Global Perspectives AS" / "Presentation"
- [x] Reference list included as two dedicated slides
- [x] Signposting with section labels (Introduction · Local · National · Global · …)
- [x] First-person, audience-aware narration in speaker notes
- [x] Charts, diagrams, and visual reference list
- [x] Local → national → global impact progression
- [x] Range of source types (peer-reviewed meta-analyses, RCTs, academic book, BMJ commentary)
- [x] Evidence from multiple global contexts (US, UK, Sweden, Singapore, Canada/Australia)
- [x] Source credibility explained on dedicated slide
- [x] Sources compared / contrasted (Agree vs. Tension grid)
- [x] Individual solution backed by evidence (school-embedded integrated sleep clinics)
- [x] Clear conclusion, implications, and limitations
- [x] File name follows `June2026_9239_03_U0444_####_Presentation` convention

> Before submission, replace `####` in the filename and on the title slide with your candidate number.

## Recording the voiceover (8–10 minutes)

1. Open the .pptx in PowerPoint or Google Slides.
2. Use **Insert → Audio → Record Audio** per slide, or PowerPoint's **Slide Show → Record from Beginning**.
3. Speaker notes in the .pptx are the narration script — read them at a steady ~150 words per minute.
4. Export as one of the accepted formats: `.mp4`, `.mov`, `.m4v` (≤ 25 GB).
5. Upload to Google Classroom with the standardized filename.
