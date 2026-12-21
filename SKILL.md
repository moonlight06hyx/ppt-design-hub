---
name: ppt-design-hub
description: Skin-agnostic, hard-gated presentation methodology hub and PPT skill-group router combining autonomous slide-count planning, single-engine routing (ppt-master / yu-apple / built-in python-pptx + pptx_helpers.py), optional diagram-design illustration handoff, deck_plan checkpointing, deterministic lint_deck.py QA (zero tiny-font leaks, shadows, Windows CJK mojibake, unwanted speaker notes, or raw underscores), and contact-sheet visual review. Use when planning, creating, auditing, or upgrading PPTX, Google Slides, or HTML/PDF decks.
---
# PPT Design Hub

Apply **weighted design judgment backed by deterministic code gates** rather than soft prompt reminders that models ignore under layout pressure.

## Precedence Rule (Overrides Generic Built-In Defaults)

When `ppt-design-hub` is active, its typography, surface cohesion, Windows-font portability, OOXML subscript/superscript, no-speaker-notes policy, and `lint_deck.py` hard gates **strictly override** any generic built-in PowerPoint helper or `deck_kit` defaults (e.g., dark-cover/white-body bookend splits, `Noto Sans CJK SC`, raw Unicode `₆₅⁻¹`, washed-out gray body subtext, `9–11 pt` labels, or auto-generated Speaker Notes). Explicit user instructions (such as a specified template, brand palette, font size, or request for speaker notes) always take highest precedence over these defaults.

## PPT Skill-Group Router (Pick Exactly One Primary Engine)

Never load or mix two primary slide-generation engines on the same deck. When operating inside a multi-skill environment (e.g., Antigravity PPT Skill Group), `ppt-design-hub` acts as the **sole top-level router and final QA gate**:

1. **Complex / visual-heavy `.pptx` from scratch (when `ppt-master` is available):** Route to **`ppt-master` (`Generate PPTX`)** for SVG -> native editable DrawingML `.pptx`. Explicitly set **`Speaker Notes = false`** in `design_spec.md §I` (skipping `executor-notes.md`) unless the user explicitly requested notes or narrated video.
2. **Existing `.pptx` template adaptation / in-place editing:** Route to **`ppt-master` (`Edit Native PPTX` via `pptx_to_svg.py --roundtrip`)** for heavy vector templates, or **built-in `python-pptx` in-place editing** for clean text/table/photo replacement (never feed a raw `.pptx` directly into `ppt-master Generate PPTX` as a template).
3. **Fast / academic / standalone `.pptx` (or environments without `ppt-master`, e.g., Gemini client):** Execute directly using this skill's **built-in `python-pptx` + `scripts/pptx_helpers.py` engine**.
4. **Apple-minimal keynote / 4K PNG / PDF reading deck (no editable `.pptx` needed):** Route to **`yu-apple`** (`1920x1080` HTML -> 4K PNG / PDF).
5. **Optional Auxiliary Helpers (Never Primary Engine):**
   - Invoke **`diagram-design`** when a slide needs a bespoke architectural schematic or infographic asset, then embed the rendered visual into the active primary engine. Pass the active deck's palette tokens (`paper`/`ink`/`accent`), use `--system-fonts` with `'Microsoft YaHei'` for Simplified Chinese offline portability, and explicitly run `export_svg.py` (or `export_png.py` if Playwright is installed).
   - Invoke **`humanizer-zh`** (Chinese) / **`stop-slop`** (English) to remove AI-template phrasing from slide titles, bullets, and conclusions—while preserving exact technical terms, formulas, and quantitative data (add **`anti-defensive-writing`** only for formal paper/defense narrative framing when appropriate, keeping scientific honesty intact).
6. **Universal QA Gate:** Regardless of which engine builds the deck, every deliverable returns here for **`lint_deck.py` + rendered PNG inspection** before handoff.

## Non-Negotiable Hard Gates

1. **Zero Raw Font Sizes & Crisp Body Ink:** When generating `.pptx` with `python-pptx`, import semantic role helpers from `scripts/pptx_helpers.py` instead of scattering raw `Pt(...)` calls. Body/equation runs are locked at `>= 13.5 pt` in **crisp primary dark ink** (`#1A222C`–`#2D3748` on light slides; never washed-out gray `#5A6676`/`#64748B` AI subtext), tables/short captions (`<= 55` chars) at `>= 12.0 pt`, and footers (`<= 80` chars) at `9.5-11.5 pt`.
2. **Windows Font & Subscript Portability (Zero Mojibake):** Never use Linux-only CJK fonts (`Noto Sans CJK SC`, `Noto Serif CJK SC`, `WenQuanYi`) or raw Unicode subscript/superscript characters (`U+2070–U+209F`, e.g. `₆`, `₅`, `₃`, `₂`, `⁻`, `⁺`, `ₓ`) in `.pptx` text or tables—Windows PowerPoint's `Microsoft YaHei` lacks those glyphs and renders tofu boxes (`□□`). Always use `Microsoft YaHei` / `DengXian` / `Arial` and `add_rich_runs("Li_{6}PS_{5}Cl", ...)` (OOXML `<a:rPr baseline="-25000"/>` / `"30000"`).
3. **No Speaker Notes by Default:** Do **NOT** populate PowerPoint Speaker Notes (`notes_slide`) unless the user explicitly requests speaker notes or a speech script. When text overflows a slide, **never** shrink font size or dump overflow into hidden Speaker Notes—instead, tighten the phrasing directly, split into two cleaner slides, or move extended derivations to a Backup Slide.
4. **Cohesive Cover-to-Body Surface:** Keep Cover, Body, and Closing on the **same cohesive surface tone** (all clean light surfaces by default for academic/defense decks, or all dark only for full dark keynotes). Do not default to pitch-dark cover + pure-white body + pitch-dark closing sandwiches unless explicitly requested or dictated by a user template.
5. **Machine Lint & Mandatory Receipt Before Delivery:** After every build, run `python scripts/lint_deck.py <deck.pptx|deck.html>` (use `python3` on Linux/macOS; on Windows prefer `python` if `python3` hits the Store stub; pass `--allow-notes` only if the user explicitly asked for speaker notes). Any `P0` failure exits with code `1` and **blocks delivery** until patched. Always report the exact `lint_deck.py` PASS line (`RESULT: PASS (0 P0, ...)`) in your final handoff so Stage 1 cannot be skipped silently.

## Modes

- **Fast Mode** (`<= 7` slides, worked-problem decks, or user says "direct build"): Skip the 3-slide sample gate. Still write `deck_plan.md`, run `lint_deck.py`, and inspect rendered PNGs.
- **Full Mode** (`8+` slides, formal defense, or high-stakes proposal): Confirm the `deck_plan.md` outline and/or 3 sample slides (cover, one core visual slide, one structured comparison/derivation slide) before building the full deck.

## Bundled Modules (Load Only What Applies)

- `references/logic-and-prose.md` — Autonomous slide-count planning, Presenter-led vs. Self-reading density tracks, `deck_plan` anti-repetition contract, Ghost Deck flow, genre-matched titles, middle-dot restraint, and closing etiquette.
- `references/visuals-and-balance.md` — Whole-deck surface cohesion, crisp primary-ink typography, Chinese academic defense visual grammar, Lieflat/BCG chart decluttering, Template-Adaptation Mode, and **separate** `.pptx` vs. HTML/PDF (`1280x720` & `1920x1080`) technical rules.
- `references/audit-and-qa.md` — Two-stage binary Pass/Fail audit (`lint_deck.py` + `render_preview.py` visual review) and targeted-patch rebuild rules.
- `references/companion-setup.md` — Agent-friendly setup guide pointing to official upstream MIT repositories when companion skills (`ppt-master`, `yu-apple`, `diagram-design`, `humanizer-zh`, `stop-slop`, `anti-defensive-writing`) are missing locally (ask user confirmation before installing).
- `scripts/pptx_helpers.py` — Semantic typography role API (with runtime font-size & caption/footer length assertions), `strip_shadow()`, OOXML subscript/superscript parser, `style_academic_table()`, `apply_mpl_theme()`, and high-DPI transparent formula PNG renderer.
- `scripts/lint_deck.py` — Deterministic CLI linter checking tiny fonts, Windows CJK font portability, raw Unicode sub/sup tofu risk, unwanted speaker notes, washed-out gray body text, dark-bookend background splits, wrapped text-box collisions, decorative ` · ` spam, rhetorical-question titles (`QUESTION_TITLE`), AI-prose clichés/translation-ese (`AI_PROSE_PATTERN`), stacked defensive disclaimers (`DEFENSIVE_HEDGING`), default OOXML shadows, raw ASCII underscores, Chinese/English template placeholders, table-indent junk, and out-of-bounds shapes.
- `scripts/render_preview.py` — Cross-platform `.pptx` -> PDF -> per-slide PNGs + contact-sheet generator for Stage 2 visual review.

## Standard Workflow

1. **Route & Plan (`deck_plan.md`):** Pick one primary engine from the router above (plus optional `diagram-design` if needed). Decide slide count and density track from content volume; verify causal flow via Ghost Deck titles and ensure no adjacent slides repeat the same `layout_pattern`.
2. **Design:** Align cover, body, and closing under one cohesive surface and global color lock (`references/visuals-and-balance.md`). Assign real code-drawn plots/diagrams (`matplotlib`/SVG/`diagram-design`) for quantitative or structural content.
3. **Build & De-AI Prose Pass:** Execute via the chosen primary engine. Read `references/logic-and-prose.md` and run a lightweight prose pass (invoking `humanizer-zh` for Chinese decks or `stop-slop` for English decks when copy has AI-slogan phrasing, repetitive "not A, but B" contrast formulas, or bloated filler) while keeping formulas, units, and measured data untouched. Leave Speaker Notes empty unless explicitly requested.
4. **Gate 1 — Deterministic Lint (Mandatory):** Run `python scripts/lint_deck.py <output_file>`. Fix every reported `P0` defect (and review `P1` warnings) with targeted edits to the offending slide/plan and re-run until exit code `0`.
5. **Gate 2 — Visual Inspection:** Run `python scripts/render_preview.py <deck.pptx> --out preview/` (or `yu-apple`'s 4K PNG/contact-sheet export for HTML) and review both the contact sheet and per-slide PNGs for overlaps, balance, chart legibility, and cover-to-body continuity (`references/audit-and-qa.md`). Cap Stage 2 visual patch loops at **2 passes** (re-render only affected slides on pass 2); if unresolved after 2 passes, deliver the usable deck together with a concise root-cause diagnostic card (slide numbers, issue type, and concrete next-step options).
