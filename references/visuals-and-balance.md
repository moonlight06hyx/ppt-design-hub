# Cohesive Styling, Info-Bearing Visuals, and Engine Adapters

## Five Rhythm-Page Roles and Restraint Rules

Map the deck plan to five rhythm-page types. A `cover` or `title` role carries a proposition in large type. A `body` role with `process-flow` or a relationship diagram explains how factors connect. A `body` role with a chart or figure is an evidence-led visual page. A `body` role with `two-col-compare` or `3-line-table` is a comparison page. A `closing` role gathers the finding and next action. Vary the visual carrier while preserving a single reading path.

Do not draw card borders around parallel points that are not independently meaningful. Keep theme accent color at or below **10% of the slide area**, focused on one or two anchors. Split a process flow or infographic when it exceeds **9 nodes**. Footer/source exceptions apply only in the bottom **12%** of the slide and to text of **80 characters or fewer**.

Every visual element on a slide must earn its space by communicating real information within one unified visual language.

## 1. Whole-Deck Cohesion, Focus & Genre Blueprints

- **Same-Surface Continuity (No Default Dark-Bookend Sandwich):** Do **not** default to a pitch-dark cover (`#0F172A` / `#141C24`) + pure-white body + pitch-dark closing sandwich. Unless the user explicitly requests dark bookends or supplies a dark-cover institutional template, keep Cover, Chapter Dividers, Interior Slides, and Closing on the **same cohesive surface tone** (e.g., clean off-white/light-gray academic surfaces with shared accent bars, typography, and geometry, or all-dark only when the entire deck is a dark keynote).
- **Single Focal Point & Reading Path (Squint Test):** Every slide must have **one unmistakable primary visual anchor** and a clean left-to-right / top-to-bottom reading path—never 4 equal-weight boxes competing for attention.
- **Crisp Primary-Ink Body Typography (Anti-"AI Gray Subtext"):** All real body paragraphs, bullet explanations, and card descriptions must use **crisp primary dark ink** (`#1A222C`–`#2D3748` on light slides) at uniform readable size (`14–15 pt`), matching clean academic/defense tables and body blocks. Never wash out body prose into uniform pale-gray (`#5A6676` / `#64748B` / `#7F8C8D`) subtext under every bold heading—reserve muted gray strictly for footers, page numbers, and short figure source citations.
- **High-Contrast Text Discipline:** Always verify `>= 2.5:1`–`3.0:1` contrast (never leave dark ink on a dark cover or invisible text inside a colored banner).
- **Global Color System Lock:** Lock ONE color system across the entire deck (Mono greyscale + 1 semantic accent is the cleanest baseline when extra colors add no real meaning). Never let one chart or slide break away into a separate palette.
- **Template Distillation & In-Place Adaptation (EasySlides / Institutional Templates):** When the user provides an institutional or commercial `.pptx` template (or reference screenshot), separate **visual grammar** (surface tone, header bar, emblem slot, chapter tracker, typography, whitespace) from **data & chart selection** (never copy placeholder numbers or force a chart type from a template). For `.pptx` templates, **edit in place** (clone/delete slides and replace text/images) to preserve intentional vector art, while scrubbing 100% of placeholders (`点击添加标题`, `加入你的文字描述`, `202X`) and widening cramped badge boxes (`0\n1` -> `01`).
- **Chinese Academic & Thesis Defense Archetype (High-Craft Native Patterns):**
  - **Cover:** Clean white/off-white surface + top university emblem slot + full-width deep-navy/institutional title band (use the actual thesis/paper title, never generic `"开题答辩"` alone) + crisp icon-prefixed metadata (`答辩人` / `指导老师` / `时间`).
  - **Top Chapter Tracker (10+ slides):** Left university emblem + right horizontal chapter strip where only the active chapter is filled in primary dark accent and inactive chapters remain muted light gray.
  - **Structured Academic Cards:** Prefer crisp **thin dashed-border cards** (`#94A3B8` dashed border, zero drop shadow) paired with a solid dark pill badge on the left (or a unified top navy header banner spanning 3 dashed columns) and crisp dark body text—cleaner and more authentic than generic rounded-shadow AI cards.
  - **Composite Figure Panel:** Frame multi-panel scientific figures (A–G) in one crisp hairline rounded border on the right (60–65% width) beside concise structured metadata cards on the left (35%), with 2 clean icon + dark-text metric callouts underneath.

## 2. Info-Bearing Visuals, Data Decluttering & Honest Charts (Lieflat + BCG Discipline)

- **Reject decorative filler:** Abstract glass textures, random stock photos, or generic clip-art icons with zero domain meaning do not count as informative visuals.
- **Data Contract First (`matplotlib` / SVG):**
  - **One Conclusion Per Chart:** Chart count follows independent conclusions, not the number of spreadsheet columns. Treat title, side annotations, source line, and whitespace as integral parts of the chart.
  - **Never Break Bar-Chart Axes (`柱状图不断轴`):** Bar length must stay strictly proportional to value (start bar axes at zero). For extreme outliers, use full scale, a main plot + inset zoom box, or an explicit visual break note—never silently truncate a bar axis.
  - **Two Reading Speeds:** Use **Glance charts** (bold sorted bars, direct top values, Grey + 1 Accent highlight) for live defense/executive slides, and **Editorial/Lupi charts** (hairlines, countable units, side annotations, generous whitespace) for deep reading reports/handouts.
  - **Grey + 1 Accent & Direct Labeling:** Render baseline/secondary series in neutral light gray (`#B8C2CC`) and highlight **only the focal series/bar** in the deck's primary accent color. Delete standalone legend boxes whenever possible; place color-matched labels directly beside curve endpoints or above bars.
  - **Declutter & Delta-Callout Clearance:** Remove top/right spines and heavy gridlines (`apply_mpl_theme(accent_hex=...)`). Keep delta/drop arrowheads (`-60%`, `消除 91%`) at least `10%` of the Y-axis range clear of bar value labels so arrows never touch or pierce text.
  - **Mandatory Bottom-Left Source / Scope Line:** Every slide containing quantitative data, charts, or comparison tables must include a crisp bottom-left scope/source note explicitly distinguishing measured values, literature ranges, or schematic trends.
- **Clean Paper-Figure Cropping & Honest Placeholders:** Keep axis titles, scale bars, and subplot labels intact; crop out adjacent journal columns or browser UI artifacts. When authentic lab photos or microscopy figures are unavailable, use a clean proportional placeholder slot instead of fabricating data.

## 3. Layout Freedom (Anti-Box Default)

- Do not wrap every text cluster in matching rounded drop-shadow cards or repeat the same `layout_pattern` across consecutive slides.
- Combine **whitespace, hairlines, and asymmetric ratios** (e.g., 1:2 or 3:7 split: large visual beside concise numbered points). Use symmetric columns when comparing true equals.
- **Guard against orphan wraps & header collisions:** Reserve clear right-side breathing room (`>= 2.6 in`) for institutional logos so long slide titles never collide with the logo; widen numbered badges/pills so short labels (`01`, `Q1`, `DED`) never wrap mid-word.
- **Keep bullet markers consistent** inside every card/column (never mix `·` and `•`), and strip leading spaces after manual newlines inside table cells.

## 4. Readability Floor (Shared Across Engines)

Use semantic roles rather than ad-hoc sizes. Note that `yu-apple` uses a `1920x1080` logical canvas (`1.5x` of `1280x720`), so pixel floors scale proportionally:

| Role | `.pptx` (`13.33x7.5 in`) | HTML `1280x720` | HTML `1920x1080` (`yu-apple`) |
| --- | --- | --- | --- |
| Slide Title | `22-26 pt` | `30-36 px` | `44-56 px` |
| Section Header | `16-18 pt` | `21-24 px` | `32-36 px` |
| **Body & Equations** | **`14-16 pt` (floor `13.5 pt`, crisp dark ink)** | **`19-22 px` (floor `18 px`)** | **`24-32 px` (floor `24 px`)** |
| Tables & Short Captions (`<= 55` chars) | `12-14 pt` (floor `12.0 pt`) | `16-18 px` (floor `15 px`) | `22-26 px` (floor `22 px`) |
| Footer / Page # (`<= 80` chars) | `9.5-11 pt` (bottom strip) | `12-14 px` (bottom strip) | `18-21 px` (bottom strip) |

Keep title-to-body ratio around `1.4x-1.7x` so headings never shout over cramped body copy.

## 5. Engine-Specific Rules (Apply Only the Active Engine)

### A. Editable `.pptx` (`python-pptx` or `ppt-master`)
- **`python-pptx` builds:** Import `scripts/pptx_helpers.py` instead of calling `Pt(...)` directly. Use `add_title()`, `add_section_header()`, `add_body()`, `add_table_cell()`, `add_caption()` (`<= 55` chars), `add_footer()` (`<= 80` chars), `style_academic_table()`, and `apply_mpl_theme()`.
- **`ppt-master` builds:** Follow `ppt-master`'s own single-route SVG workflow and `svg_quality_checker.py`, explicitly setting **`Speaker Notes = false`** in `design_spec.md §I` (skipping `executor-notes.md`) unless the user explicitly asked for speaker notes or narration, then run `scripts/lint_deck.py` on the exported `.pptx` as the final hard gate (recursive group inspection is built in).
- **Strip theme shadows on flat shapes:** In from-scratch builds, call `strip_shadow(shape)` (clears `<a:effectLst/>` and sets `<p:style><a:effectRef idx="0">`) so PowerPoint/LibreOffice never render fuzzy gray drop shadows on lines or tint strips.
- **Typeset math, chemical formulas, and units cleanly:** Never leave raw ASCII underscores (`x_max`, `q_V`, `TiₓSiᵧN_H`) or raw Unicode sub/sup (`U+2070–U+209F`). Use `add_rich_runs()` for `_{sub}` / `^{sup}` OOXML baseline runs, native Office Math (`ppt-master`), or `render_formula_png()` for multi-term stacked fractions.

### B. HTML / PDF (`yu-apple` or Headless Browser)
- Lock typography using `:root` CSS custom properties (`--fs-title`, `--fs-body`, `--fs-caption`, `--fs-footer`) scaled to the active canvas (`1920x1080` for `yu-apple` vs. `1280x720`), and forbid inline `font-size` overrides below the floor.
- Render formulas with KaTeX/MathJax or inline SVG rather than plain-text subscripts.
- Match `@page` / viewport size strictly to 16:9 (`1920x1080` or `1280x720`) with `overflow: hidden` only after verifying zero clipping via rendered PNG inspection.
