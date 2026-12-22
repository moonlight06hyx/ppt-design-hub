# Two-Stage Binary Audit Gate and Targeted Patching

Treat the first completed build as a **draft**. Never deliver a deck until it passes **both** Stage 1 (deterministic machine lint) and Stage 2 (rendered PNG visual inspection).

## Stage 1: Deterministic Machine Lint (Mandatory Hard Gate)

Run `ppt-lint` first. If the global command is unavailable, run `python "<SKILL_DIR>/scripts/lint_deck.py" <deck>`. Include `.pdf` exports in this gate and retain the versioned `RESULT: PASS` line with the first eight SHA-256 characters. Use `--json`, `--p0-only`, and `--max-issues` for report shape and `--plan` / `--charts-meta-dir` for plan and generated-chart checks. After `--fix`, use its automatic relint result as the new receipt.

Run the bundled linter on the built file (use `python` on Windows if `python3` hits the Store stub; pass `--allow-notes` ONLY if the user explicitly requested speaker notes):

```bash
python scripts/lint_deck.py <path-to-deck.pptx-or-deck.html>
```

The linter recursively inspects **grouped shapes** (`ppt-master` output), resolves **paragraph-inherited font sizes**, checks **Windows PowerPoint font & subscript portability**, enforces **empty Speaker Notes by default**, detects **wrapped vertical-spill collisions**, flags **washed-out AI-gray body prose** and **dark-cover/light-body bookend splits**, auto-detects **HTML canvas width** (`1920x1080` vs. `1280x720`), and exits with code `1` if any `P0` defect is found:

- **`SPEAKER_NOTES` (P0, `.pptx`):** Non-empty PowerPoint Speaker Notes (`notes_slide`) when `--allow-notes` is not set. Leave Speaker Notes empty unless the user explicitly asks for them.
- **`UNICODE_SUBSUP` (P0, `.pptx`):** Raw Unicode subscript/superscript characters (`U+2070–U+209F`, e.g., `₆`, `₅`, `₃`, `₂`, `⁻`, `⁺`, `ₓ`, `ₙ`) in text or tables. Windows PowerPoint's `Microsoft YaHei` lacks these glyphs and renders tofu boxes (`□□`). Replace with `add_rich_runs("Li_{6}PS_{5}Cl")` (OOXML `baseline`).
- **`NON_WINDOWS_FONT` (P0, `.pptx`):** Linux-only CJK fonts (`Noto Sans CJK`, `Noto Serif CJK`, `WenQuanYi`, `Source Han Sans/Serif`) not pre-installed on Windows PowerPoint. Replace with `Microsoft YaHei` / `DengXian` / `SimHei` / `Arial`.
- **`TINY_FONT` (P0):**
  - `.pptx`: Any non-margin body/equation text `< 13.5 pt` (table cells and short `<= 55`-char captions have a `12.0 pt` floor; top/bottom margin page numbers and short tags are exempted).
  - HTML: Body `font-size` `< 24 px` on `1920x1080` (`yu-apple`) canvases or `< 18 px` on `1280x720` canvases (including resolved `:root` `--fs-*` CSS custom properties; tables allow `22 px` / `15 px`).
- **`TEXT_COLLISION` (P0/P1, `.pptx`):** Header/title overlapping top-right logo (`P0`), wrapped text (such as oversized KPI numbers) spilling vertically into a text box below (`P0`), or static pairwise text-box overlap (`P1` visual verification).
- **`BADGE_ORPHAN_WRAP` (P0, `.pptx`):** Narrow badge/pill/tag wrapping a short label (`<= 8` chars, e.g. `01`, `Q1`) onto 2+ lines.
- **`LOW_CONTRAST` (P0, `.pptx`):** Explicit text RGB vs. solid fill/background contrast `< 2.5:1` (catches dark text on dark covers).
- **`PAGE_NUM_MISMATCH` (P0, `.pptx`):** Footer/header `X / Y` total does not match actual slide count.
- **`FOOTER_STUFFING` (P0):** Footer-zone shape carrying `> 80` characters.
- **`DEFAULT_SHADOW` (P0, `.pptx`):** Shape using `<a:effectRef idx="2">` or non-zero theme shadow index.
- **`RAW_UNDERSCORE` (P0):** Raw math/chemical ASCII underscores (`q_V`, `tau_w`, `TiₓSiᵧN_H`) in visible text outside URLs/code.
- **`PLACEHOLDER` (P0):** Leftover `TODO`, `TBD`, `Lorem ipsum`, `[Insert ...]`, `GENERAL PRESENTATION TEMPLATE`, `在新标签页中打开`, `点击添加标题`, `点击输入`, `加入你的文字描述`, `在此录入`, `这里输入`, `202X`, or `PART FORE`.
- **`OUT_OF_BOUNDS` (P0, `.pptx`):** Content-bearing shape (text/table/chart) extending past canvas margins by `> 0.08 in` (intentional empty decorative bleed shapes are ignored).
- **`WASHED_OUT_BODY` / `BOOKEND_BG_SPLIT` / `DOT_SPAM` / `TABLE_INDENT` / `TITLE_DRIFT` / `BULLET_MIX` / `QUESTION_TITLE` / `AI_PROSE_PATTERN` / `DEFENSIVE_HEDGING` (P1, `.pptx`):** Flags washed-out gray AI subtext on light-surface body prose (`#5A6676`/`#64748B`, respecting each shape's own solid fill before falling back to slide background), abrupt pitch-dark cover/closing against light body slides, `>= 10` decorative ` · ` separators, leading spaces after manual newlines inside table cells, content-slide title Y-position drift `> 0.35 in` from median, mixed bullet markers inside a single text box, rhetorical-question cover/slide titles (`?`/`？`, `为何`/`为什么`/`如何`/`怎么`), AI-template prose clichés/translation-ese, and `>= 3` stacked defensive disclaimer phrases.

### Mandatory Prescription for `TINY_FONT` / Overflow
When `lint_deck.py` flags `TINY_FONT`, `BADGE_ORPHAN_WRAP`, or `TEXT_OVERFLOW_RISK`, **do not shrink font size and do not dump text into Speaker Notes**. Execute one of:
1. Tighten redundant wording directly while keeping key numbers and mechanisms intact.
2. Widen the badge/column, split the slide into two cleaner slides, or move extended derivations to a Backup Slide and update `deck_plan.md`.

## Stage 2: Visual Inspection (Rendered PNGs + Contact Sheet)

Before visual review, compare generated chart summaries in `intermediate/charts/<stem>.meta.json` with the metrics shown in the deck. Use `ppt-preview` first, falling back to `python "<SKILL_DIR>/scripts/render_preview.py"` only when the global command is unavailable.

Only **after** `lint_deck.py` exits with code `0`, render every slide to PNG and generate a full-deck contact sheet:

```bash
python scripts/render_preview.py <path-to-deck.pptx> --out preview/
```

(For `yu-apple` HTML decks, use `yu-apple`'s 4K PNG + contact-sheet export and verify against its `qa-checklist.md`.)

Review every adaptive `contact_sheet_*.png` in the first pass. Open individual slide PNGs only when a fine formula or dense table needs a closer look. Gather all affected slide numbers, fix those slides together in one edit pass, then run `ppt-preview <deck> --pages <affected-pages>`. The second pass reviews only the resulting `patch_sheet.png`.

Review with fresh eyes for what code cannot detect:

1. **Quick Flip Cohesion (Contact Sheet):** Cover, body, and closing share one cohesive surface tone (no abrupt dark-cover/light-body sandwich unless explicitly requested), palette, header/footer frame, crisp dark body ink, and continuous page numbers.
2. **Spatial & Collision Check (P0):** No clipped cover titles, orphan single-character title wraps (`总结汇\n报`), overlapping chart data labels or arrows touching/piercing value labels, messy leading spaces on wrapped table cells, or overflowing cards.
3. **Clean Paper-Figure Cropping (P0):** Cropped paper figures/tables must have zero leftover adjacent journal text, zero clipped axis titles/scale bars, and zero browser UI strings.
4. **Scientific Typography & Closing Check (P1):** Chemical formulas and units use native OOXML `baseline` subscripts/superscripts (`add_rich_runs("Li_{6}PS_{5}Cl")`) rather than raw Unicode `U+2070–U+209F`; Summary, References, and Thank You are cleanly ordered (Thank You is always last).
5. **Natural Prose / Anti-AI-Tone Check (P1):** Scan titles, card headings, and closing bullets for robotic slogans, repetitive `"不是……而是……"` / `"not A, but B"` formulas, or vague filler. When present, tighten via `humanizer-zh` (Chinese) or `stop-slop` (English) without altering technical accuracy or data.

## Targeted Patch Loop

- **FAIL:** Fix only the specific failing slide(s) reported by Stage 1 or Stage 2—do not rewrite the entire build script unless the overall palette/grid changed.
  - **Stage 1 (`lint_deck.py`):** Cheap and deterministic—keep patching until exit code `0` (`0 P0`).
  - **Stage 2 (Visual PNG inspection):** Cap at **2 patch passes** (on pass 2, re-render and inspect only the modified slide(s)). If defects remain after 2 passes, deliver the best usable deck immediately and include a concise **root-cause diagnostic card**: failing slide numbers, category (copy density / missing asset / template limit / layout drift), and 1–2 actionable options for the user.
- **PASS:** Deliver the deck with a brief 2-line confirmation receipt stating the exact `lint_deck.py` output (`RESULT: PASS (0 P0, ...)`), visual check status, and key fixes applied (if rebuilt).
