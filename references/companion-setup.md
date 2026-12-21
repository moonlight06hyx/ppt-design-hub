# Companion Skills Self-Deployment Guide

`ppt-design-hub` is a **zero-bundling** router and QA hub: it contains no third-party source code.
When a routed companion skill is not installed locally, agents should **inform the user and request confirmation** before cloning or installing packages from the official upstream repositories below.

> All 6 upstream repositories are published under the **MIT License**. Always install from the official URLs below and verify any required runtime dependencies before running.

## Official Companion Repositories

| Skill | Role in `ppt-design-hub` | Official Repository | Optional / Extra Setup |
| --- | --- | --- | --- |
| `ppt-master` | Primary engine for complex native editable `.pptx` from scratch (`Generate PPTX`) and heavy template round-trips (`Edit Native PPTX`) | https://github.com/hugohe3/ppt-master | Follow its own README; **always set `Speaker Notes = false`** unless the user explicitly asks for notes |
| `yu-apple` | Primary engine for Apple-minimal `1920x1080` HTML → 4K PNG / PDF reading decks | https://github.com/ttyineworld/yu-apple | Run `npm install` + `npx playwright install chromium` inside the `yu-apple` folder |
| `diagram-design` | Auxiliary schematic / infographic generator (HTML/SVG/PNG) | https://github.com/cathrynlavery/diagram-design | `export_svg.py` is pure Python; `export_png.py` / `export_pdf.py` require Python `playwright` + Chromium |
| `humanizer-zh` | Auxiliary Chinese de-AI prose editor | https://github.com/op7418/Humanizer-zh | Pure Markdown skill, zero extra deps |
| `stop-slop` | Auxiliary English de-AI prose editor | https://github.com/hardikpandya/stop-slop | Pure Markdown skill, zero extra deps |
| `anti-defensive-writing` | Auxiliary academic narrative framing (reduces excessive hedging) | https://github.com/Adkid-Zephyr/anti-defensive-writing-Skill | Install `skills/anti-defensive-writing` (ZH) or `skills/anti-defensive-writing-en` (EN); zero extra deps |

## Agent Deployment Procedure

1. **Detect the host skills directory** (e.g., `~/.claude/skills/`, `~/.codex/skills/`, `~/.gemini/config/skills/`, or the active workspace's skills folder).
2. **Check whether the needed companion skill is already installed** before cloning anything.
3. **Ask the user for confirmation** before cloning an external repository or installing npm/pip/Playwright packages (especially Chromium, which is ~200 MB).
4. **Clone minimally (`--depth 1`) and copy only the skill folder** containing `SKILL.md` into the host skills directory:

```bash
# Example (replace <SKILLS_DIR> with your host's skills folder)
git clone --depth 1 https://github.com/hugohe3/ppt-master.git /tmp/ppt-master
cp -r /tmp/ppt-master/skills/ppt-master "<SKILLS_DIR>/ppt-master"

git clone --depth 1 https://github.com/ttyineworld/yu-apple.git "<SKILLS_DIR>/yu-apple"
# Optional for 4K PNG/PDF export:
# cd "<SKILLS_DIR>/yu-apple" && npm install && npx playwright install chromium

git clone --depth 1 https://github.com/cathrynlavery/diagram-design.git /tmp/diagram-design
cp -r /tmp/diagram-design/skills/diagram-design "<SKILLS_DIR>/diagram-design"

git clone --depth 1 https://github.com/op7418/Humanizer-zh.git "<SKILLS_DIR>/humanizer-zh"
git clone --depth 1 https://github.com/hardikpandya/stop-slop.git "<SKILLS_DIR>/stop-slop"

git clone --depth 1 https://github.com/Adkid-Zephyr/anti-defensive-writing-Skill.git /tmp/adw
cp -r /tmp/adw/skills/anti-defensive-writing "<SKILLS_DIR>/anti-defensive-writing"
```

5. **Keep updates non-destructive:** When syncing git-backed skill folders with `robocopy /MIR` or `rsync --delete`, exclude `.git`, `.github`, `node_modules`, and `__pycache__`.
6. **Fallback when offline or declined:** If the user declines installing `ppt-master` or `yu-apple`, execute directly with `ppt-design-hub`'s built-in `python-pptx` + `scripts/pptx_helpers.py` engine and run `scripts/lint_deck.py` + `scripts/render_preview.py` as usual.
