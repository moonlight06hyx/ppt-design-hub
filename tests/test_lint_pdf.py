import sys
from pathlib import Path

import pymupdf as fitz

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


def test_pdf_footer_810pt_page_is_exempt_and_low_resolution_image_warns(tmp_path):
    from PIL import Image

    image_path = tmp_path / "small.png"
    Image.new("RGB", (40, 40), "white").save(image_path)
    path = tmp_path / "images.pdf"
    doc = fitz.open()
    page = doc.new_page(width=1440, height=810)
    page.insert_text((40, 100), "Readable body", fontsize=22)
    page.insert_text((40, 790), "Footer", fontsize=8)
    page.insert_image(fitz.Rect(100, 200, 700, 600), filename=str(image_path))
    doc.save(path)
    doc.close()
    p0, p1 = lint_pdf(path)
    assert not any("TINY_FONT" in item for item in p0)
    assert any("LOW_RES_IMAGE" in item for item in p1)


def test_pdf_bloat_and_rasterized_page(tmp_path):
    from PIL import Image

    image_path = tmp_path / "full.png"
    Image.new("RGB", (1920, 1080), "white").save(image_path)
    path = tmp_path / "raster.pdf"
    doc = fitz.open()
    page = doc.new_page(width=960, height=540)
    page.insert_image(page.rect, filename=str(image_path))
    doc.save(path, garbage=0, deflate=False)
    doc.close()
    _, p1 = lint_pdf(path, config={"thresholds": {"pdf_bloat_bytes": 1}})
    assert any("PDF_RASTERIZED_PAGE" in item for item in p1)
    assert any("PDF_BLOAT" in item for item in p1)


def test_pdf_average_page_over_three_mb_warns(tmp_path):
    path = tmp_path / "large.pdf"
    make_pdf(path, 960, 540)
    with path.open("ab") as handle:
        handle.write(b" " * (3 * 1024 * 1024 + 1))
    _, p1 = lint_pdf(path)
    assert any("PDF_BLOAT" in item and "average page size" in item for item in p1)


def test_type0_descendant_embedded_font_and_yu_apple_exemptions(monkeypatch, tmp_path):
    class Rect:
        width = 960
        height = 540

    class Page:
        rect = Rect()
        def get_text(self, mode):
            return "visible" if mode == "text" else {"blocks": []}
        def get_images(self, full=True):
            return []
        def get_drawings(self):
            return []
        def get_fonts(self, full=True):
            return [(10, "ttf", "Type0", "Embedded CJK", "F1", "Identity-H", 0)]

    class Document:
        def __enter__(self):
            return self
        def __exit__(self, *args):
            return None
        def __len__(self):
            return 1
        def __iter__(self):
            return iter([Page()])
        def xref_get_key(self, xref, key):
            if xref == 10 and key == "DescendantFonts":
                return "array", "[ 11 0 R ]"
            if xref == 11 and key == "FontDescriptor":
                return "xref", "12 0 R"
            if key == "FontDescriptor":
                return "null", "null"
            return "null", "null"
        def xref_object(self, xref, compressed=False):
            return "<< /FontFile2 13 0 R >>" if xref == 12 else ""

    path = tmp_path / "font.pdf"
    path.write_bytes(b"pdf")
    monkeypatch.setattr(fitz, "open", lambda filename: Document())
    _, p1 = lint_pdf(path)
    assert not any("PDF_FONT_NOT_EMBEDDED" in item for item in p1)

    class PingFangPage(Page):
        def get_fonts(self, full=True):
            return [(10, "ttf", "Type0", "PingFang SC", "F1", "Identity-H", 0)]

    class UnembeddedDocument(Document):
        def __iter__(self):
            return iter([PingFangPage()])
        def xref_get_key(self, xref, key):
            return "null", "null"

    monkeypatch.setattr(fitz, "open", lambda filename: UnembeddedDocument())
    _, yu_apple_p1 = lint_pdf(path, profile="yu-apple")
    _, academic_p1 = lint_pdf(path, profile="academic")
    assert not any("PDF_FONT_NOT_EMBEDDED" in item for item in yu_apple_p1)
    assert any("PDF_FONT_NOT_EMBEDDED" in item for item in academic_p1)

