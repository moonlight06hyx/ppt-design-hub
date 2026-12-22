from __future__ import annotations

import shutil
import subprocess
import sys
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from ppt_design_hub.pptx_helpers import add_body, add_cover_title, add_footer, add_rich_runs, style_academic_table


def _add_text(slide, left, top, width, height, text, role="body", **style):
    shape = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    paragraph = shape.text_frame.paragraphs[0]
    if role == "cover_title":
        add_cover_title(paragraph, text, **style)
    elif role == "body":
        add_body(paragraph, text, **style)
    else:
        add_rich_runs(paragraph, text, role=role, **style)
    return shape


def _add_footer(slide, text):
    shape = slide.shapes.add_textbox(Inches(0.55), Inches(7.02), Inches(12), Inches(0.24))
    add_footer(shape.text_frame.paragraphs[0], text)


def build_demo(write_receipt: bool = False) -> tuple[Path, str]:
    examples_dir = Path(__file__).resolve().parent
    deck_path = examples_dir / "demo.pptx"
    plan_path = examples_dir / "sample_deck_plan.md"
    receipt_path = examples_dir / "DEMO_LINT_RECEIPT.txt"

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    cover = prs.slides.add_slide(prs.slide_layouts[6])
    _add_text(cover, 0.8, 1.15, 11.5, 1.6, "Measured evidence clarifies the design", role="cover_title", size_pt=38)
    _add_text(cover, 0.85, 3.0, 8.2, 0.65, "A compact three-slide sample for the ppt-design-hub quality gate.", size_pt=18)
    _add_text(cover, 0.85, 4.0, 3.3, 1.15, "42%", role="kpi_hero", size_pt=40, bold=True, color_rgb=(155, 29, 32))
    _add_footer(cover, "Demo values illustrate layout only")

    evidence = prs.slides.add_slide(prs.slide_layouts[6])
    _add_text(evidence, 0.75, 0.55, 11.8, 0.5, "The evidence supports the design choice", role="title", size_pt=25, bold=True)
    _add_text(evidence, 0.8, 1.25, 10.5, 0.65, "The measured result and the published baseline point in the same direction.", size_pt=17)
    table = evidence.shapes.add_table(3, 2, Inches(0.8), Inches(2.15), Inches(8.5), Inches(2.2)).table
    rows = (("Measure", "Observed value"), ("Baseline", "31%"), ("Updated method", "42%"))
    for row_index, row in enumerate(rows):
        for column_index, value in enumerate(row):
            table.cell(row_index, column_index).text = value
    style_academic_table(table, highlight_rows=(2,))
    _add_text(evidence, 0.8, 4.75, 10.5, 0.6, "The difference remains visible without compressing the body text.", size_pt=17)
    _add_footer(evidence, "Source: measured sample; figures are illustrative")

    closing = prs.slides.add_slide(prs.slide_layouts[6])
    _add_text(closing, 0.8, 0.7, 11.5, 0.55, "The next test resolves the remaining risk", role="title", size_pt=25, bold=True)
    steps = ("01  Repeat the measurement", "02  Check the boundary condition", "03  Record the verified result")
    for index, step in enumerate(steps):
        _add_text(closing, 1.0, 1.75 + index * 1.0, 9.8, 0.55, step, size_pt=18)
    _add_text(closing, 1.0, 5.25, 10.0, 0.55, "A narrow plan keeps the next decision tied to evidence.", size_pt=17)
    _add_footer(closing, "Run the follow-up against a documented source")

    prs.save(deck_path)
    command = shutil.which("ppt-lint")
    if command:
        lint_command = [command, str(deck_path), "--plan", str(plan_path)]
    else:
        lint_command = [sys.executable, str(ROOT / "scripts" / "lint_deck.py"), str(deck_path), "--plan", str(plan_path)]
    result = subprocess.run(lint_command, cwd=ROOT, capture_output=True, text=True, encoding="utf-8", check=False)
    receipt = result.stdout
    if result.stderr:
        receipt += result.stderr
    if write_receipt:
        receipt_path.write_text(receipt, encoding="utf-8")
    if result.returncode != 0 or "RESULT: PASS" not in receipt:
        raise RuntimeError(f"Demo lint failed:\n{receipt}")
    return deck_path, receipt


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(description="Build and lint the 3-slide demo deck.")
    parser.add_argument("--write-receipt", action="store_true", help="Overwrite examples/DEMO_LINT_RECEIPT.txt")
    args = parser.parse_args()
    deck, lint_receipt = build_demo(write_receipt=args.write_receipt)
    print(f"Built {deck}")
    print(lint_receipt, end="")
