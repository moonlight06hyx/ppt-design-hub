import sys
from pathlib import Path

import fitz

sys.path.insert(0, str(Path(__file__).parents[1] / "scripts"))
from lint_deck import lint_pdf


def make_pdf(path: Path, width: float, height: float, text: str = "Slide text"):
    doc = fitz.open()
    page = doc.new_page(width=width, height=height)
    if text:
        page.insert_text((40, 60), text, fontsize=18)
    doc.save(path)
    doc.close()


def test_lint_pdf_accepts_16_9_page(tmp_path):
    path = tmp_path / "good.pdf"
    make_pdf(path, 960, 540)
    p0, p1 = lint_pdf(path)
    assert not any("PDF_ASPECT_RATIO" in item for item in p0)
    assert not any("PDF_BLANK_PAGE" in item for item in p0)


def test_lint_pdf_flags_blank_and_wrong_aspect(tmp_path):
    path = tmp_path / "bad.pdf"
    make_pdf(path, 595, 842, text="")
    p0, _ = lint_pdf(path)
    assert any("PDF_ASPECT_RATIO" in item for item in p0)
    assert any("PDF_BLANK_PAGE" in item for item in p0)


def test_lint_pdf_normalizes_font_size_and_checks_plan(tmp_path):
    path = tmp_path / "tiny.pdf"
    doc = fitz.open()
    page = doc.new_page(width=960, height=810)
    page.insert_text((40, 300), "Tiny text", fontsize=10)
    doc.save(path)
    doc.close()
    plan = tmp_path / "deck_plan.md"
    plan.write_text(
        "| slide | role | title | layout_pattern | visual_carrier |\n"
        "| --- | --- | --- | --- | --- |\n"
        "| 1 | body | Tiny | evidence | text |\n",
        encoding="utf-8",
    )
    p0, _ = lint_pdf(path, plan=plan)
    assert any("TINY_FONT" in item for item in p0)

