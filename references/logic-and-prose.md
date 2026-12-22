# Slide-Count Planning, `deck_plan` Contract, and Natural Prose

Base every content decision on audience priority and readability rather than fixed templates or absolute bans.

## 1. Autonomous Slide-Count Planning & Dual-Density Tracks

Do not lock to a rigid page count unless the user specifies one. Choose both the **slide count** and the **density track** from the presentation's real use case:

- **Track A — Presenter-Led (Live Defense, Pitch, Keynote):** Pass the **10-second Squint Test**. High whitespace, crisp short anchors (`<= 60` Chinese chars / `<= 35` English words per column), strong single visual focal point so the audience listens rather than reads walls of text.
- **Track B — Self-Reading / Slidedoc (Course Handout, Consulting Deliverable, Review Deck):** Standalone readability without a speaker. Concise complete claim sentences (`<= 90` Chinese chars / `<= 55` English words per column), structured tables, and explicit data-scope/source notes.

**Slide-count pacing:**
- **Single concept / worked problem:** 4 to 7 slides (Fast Mode default).
- **Course report / project defense:** 10 to 16 slides (Full Mode default). Include either clean **chapter dividers** or a minimal **top chapter progress tracker** on `10+` slide decks so the audience never loses orientation.
- **Guiding test:** Split a slide when it mixes two independent claims; merge slides when one holds only filler.

## 2. The `deck_plan` Intermediate Checkpoint (Anti-Repetition Contract)

Before writing rendering code, write a concise `deck_plan.md` (or JSON/YAML) listing one compact block per slide:

- Slide number, role (`cover`, `divider`, `content`, `summary`, `closing`, `backup`), and density track (`presenter-led` or `self-reading`)
- Title (checked via Ghost Deck test—in Full Mode, confirm this low-fidelity title skeleton before styling)
- Single core takeaway (max 1 sentence)
- **`layout_pattern`** (`hero-visual`, `asymmetric-split`, `two-col-compare`, `3-line-table`, `chart-callout`, `process-flow`, `kpi-strip`, `photo-story`) — **never repeat the exact same `layout_pattern` on two consecutive content slides**
- Planned visual carrier & explicit data source/scope (measured, literature range, or schematic)

When QA flags a single slide, patch only that slide's block and build code rather than regenerating the entire deck.

The machine-checked `deck_plan.md` table uses these five columns in order:

| slide | role | title | layout_pattern | visual_carrier |
| --- | --- | --- | --- | --- |
| 1 | cover | One claim per title | hero-visual | KPI statement |

For decks with **10 or more slides**, default to `theme.py` plus one module per 5–6 slides, or use `slides_data.json`. During repair, read and edit only the affected slide's source partition.

## 3. End-to-End Logic Chain & Genre-Matched Titles

Build a continuous reasoning chain excluding dividers (e.g., Problem/Context -> Method/Evidence -> Analysis/Comparison -> Verification/Risk -> Conclusion/Next Steps).

- **Ghost Deck Check:** Read only the slide titles in order. A reviewer should trace the full argument without opening body text.
- **Match title style to deck genre:**
  - **Business / decision decks:** Concise assertion titles work when advancing a genuine claim (e.g., *"Direct-to-Lab Shipping Cuts Lead Time by 38%"*).
  - **Academic / research / teaching decks:** Prefer short, natural noun-phrase or crisp finding headings (e.g., *"Experimental Setup and Baseline Metrics"*, *"Boundary Conditions & Derivation"*, *"Error Analysis"*) over forced slogan sentences.
  - **Avoid AI-slogan phrasing** (e.g., *"Remember Three Core Principles"*, *"Ensure Zero Errors"*, *"先……再……稳步推进"*). Sound like a calm, competent human presenter.

## 4. Weighted Text Curation & No Speaker Notes Default

- **Cut redundancy, not substance:** High-weight anchors (key parameters, source citations, final results, decision thresholds) stay visible at normal readable body size (`>= 13.5 pt`) in crisp primary dark ink, never shrunk into faint gray micro-text.
- **No Speaker Notes by default:** Leave PowerPoint Speaker Notes (`notes_slide`) **empty** unless the user explicitly asks for speaker notes or a presentation script. If content overflows a slide, tighten the wording directly, split into two clean slides, or place deep derivations in a Backup Slide.

## 5. Natural Prose Defaults

- **Questions:** Cover and slide titles (`cover_title` / `title`) must use crisp declarative statements or plain noun phrases—**never** rhetorical-question hooks (`?`/`？`, `为何`, `为什么`, `如何`, `怎么`). Place genuine research questions naturally inside the body copy.
- **Contrast phrasing:** Occasional contrast clarifies a real distinction; avoid repetitive *"not A, but B"* formulas or vague intensifiers. Replace adjectives with numbers or mechanisms.
- **Micro-eyebrows & subtitles:** Skip floating eyebrows and gray premise lines unless they carry real navigation value.
- **List markers:** Default to clean numbering (`01 02 03` or `1. 2. 3.`), spacing, or alignment over repetitive bullet-dot spam (`•` / `·`).
- **Middle-dot (`·`) & separator restraint:** Reserve `·` strictly for scientific compound units (e.g., `mS·cm^{-1}`, `Ω·cm^{2}`, `N·m` without spaces) and foreign-name transliteration. Do **not** spam ` · ` as decorative separators across titles, subtitles, tags, or footers (e.g., `A · B · C`); use clean whitespace, right-aligned page numbers, or line breaks instead.

## 6. Closing & Backup Etiquette

- Keep **Summary / Conclusions**, **References**, and **Thank You / Q&A** in proper order on **separate slides** (Thank You is always last; if references are short `<= 6` items they may sit cleanly on a dedicated References slide before Thank You, or neatly below a light closing if requested). Do not cram recap bullets beside a giant closing heading.
- For teaching or worked-problem decks, keep the cover focused on the topic and goals instead of spoiling every final answer up front.
- Put extra derivations, raw tables, and anticipated Q&A in numbered **Backup Slides** after closing.
