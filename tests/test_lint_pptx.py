import sys
import io
from pathlib import Path

import pytest
from PIL import Image, ImageOps
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn

sys.path.insert(0, str(Path(__file__).parents[1] / "scripts"))
from lint_deck import _collect_background_candidates, _effective_pt, _is_omath_run, _lint_picture, _rotation_is_protective, lint_pptx


def test_lint_pptx_accepts_regular_text(tmp_path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(1))
    p = box.text_frame.paragraphs[0]
    run = p.add_run()
    run.text = "A clear statement"
    run.font.size = Pt(18)
    run.font.color.rgb = RGBColor(20, 20, 20)
    path = tmp_path / "deck.pptx"
    prs.save(path)
    p0, _ = lint_pptx(path)
    assert not any("IMAGE_DISTORTION" in item for item in p0)


def test_lint_pptx_flags_explicit_opaque_shadow(tmp_path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    shape = slide.shapes.add_shape(1, Inches(1), Inches(1), Inches(3), Inches(1))
    from pptx.oxml.ns import qn
    sppr = shape._element.find(qn("p:spPr"))
    from pptx.oxml import parse_xml
    from pptx.oxml.ns import nsdecls
    sppr.append(parse_xml(f'<a:effectLst {nsdecls("a")}><a:outerShdw blurRad="1" rot="0" dist="1"><a:srgbClr val="000000"/></a:outerShdw></a:effectLst>'))
    path = tmp_path / "shadow.pptx"
    prs.save(path)
    p0, _ = lint_pptx(path)
    assert any("DEFAULT_SHADOW" in item for item in p0)


def test_soft_shadow_is_exempt_but_hard_shadow_is_p0(tmp_path):
    results = {}
    for label, alpha in (("soft", 15000), ("hard", 15001)):
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1), Inches(1), Inches(2), Inches(1))
        from lxml import etree
        style = shape._element.find(qn("p:style"))
        style.find(qn("a:effectRef")).set("idx", "0")
        sppr = shape._element.find(qn("p:spPr"))
        effect = etree.SubElement(sppr, qn("a:effectLst"))
        shadow = etree.SubElement(effect, qn("a:outerShdw"))
        color = etree.SubElement(shadow, qn("a:srgbClr"))
        etree.SubElement(color, qn("a:alpha")).set("val", str(alpha))
        path = tmp_path / f"{label}.pptx"
        prs.save(path)
        results[label] = lint_pptx(path)[0]
    assert not any("DEFAULT_SHADOW" in item for item in results["soft"])
    assert any("DEFAULT_SHADOW" in item for item in results["hard"])


def test_group_footer_keeps_footer_font_exemption(tmp_path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    group = slide.shapes.add_group_shape()
    group.left, group.top, group.width, group.height = Inches(1), Inches(7.0), Inches(3), Inches(0.3)
    box = group.shapes.add_textbox(Inches(0), Inches(0), Inches(2), Inches(0.3))
    run = box.text_frame.paragraphs[0].add_run()
    run.text = "1/1"
    run.font.size = Pt(10)
    path = tmp_path / "group-footer.pptx"
    prs.save(path)
    p0, _ = lint_pptx(path)
    assert not any("TINY_FONT" in item for item in p0)


def test_nested_group_transform_and_rotated_descendants_skip_collision(tmp_path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    outer = slide.shapes.add_group_shape()
    outer.left, outer.top, outer.width, outer.height = Inches(1), Inches(1), Inches(4), Inches(3)
    inner = outer.shapes.add_group_shape()
    inner.left, inner.top, inner.width, inner.height = Inches(0.5), Inches(0.5), Inches(3), Inches(2)
    inner.rotation = 45
    for text in ("first", "second"):
        box = inner.shapes.add_textbox(Inches(0.1), Inches(0.1), Inches(2), Inches(0.7))
        run = box.text_frame.paragraphs[0].add_run()
        run.text = text
        run.font.size = Pt(18)
    path = tmp_path / "rotated-group.pptx"
    prs.save(path)
    p0, p1 = lint_pptx(path)
    assert _rotation_is_protective(str(45 * 60000))
    assert not any("TEXT_COLLISION" in item for item in p0 + p1)


def test_rotated_shape_itself_skips_collision(tmp_path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    for i, angle in enumerate((45, 0)):
        box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(2), Inches(1))
        box.rotation = angle
        run = box.text_frame.paragraphs[0].add_run()
        run.text = f"label {i}"
        run.font.size = Pt(18)
    path = tmp_path / "rotated-shape.pptx"
    prs.save(path)
    p0, p1 = lint_pptx(path)
    assert not any("TEXT_COLLISION" in item for item in p0 + p1)


def test_translucent_card_degrades_contrast_to_p1(tmp_path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    card = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1), Inches(1), Inches(4), Inches(2))
    card.fill.solid()
    card.fill.fore_color.rgb = RGBColor(0, 0, 0)
    color = card.fill._xPr.find(qn("a:solidFill"))[0]
    from lxml import etree
    etree.SubElement(color, qn("a:alpha")).set("val", "50000")
    text = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(2))
    text.fill.background()
    run = text.text_frame.paragraphs[0].add_run()
    run.text = "white body text on card"
    run.font.size = Pt(18)
    run.font.color.rgb = RGBColor(255, 255, 255)
    path = tmp_path / "translucent-card.pptx"
    prs.save(path)
    _, p1 = lint_pptx(path)
    assert any("CONTRAST_UNVERIFIABLE" in item for item in p1)


def test_nonstatic_fill_degrades_contrast_once_per_shape(tmp_path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    text = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(2))
    text.fill.gradient()
    for value in ("first paragraph", "second paragraph"):
        paragraph = text.text_frame.paragraphs[0] if not text.text_frame.paragraphs[0].text else text.text_frame.add_paragraph()
        run = paragraph.add_run()
        run.text = value
        run.font.size = Pt(18)
        run.font.color.rgb = RGBColor(255, 255, 255)
    path = tmp_path / "gradient-text.pptx"
    prs.save(path)
    _, p1 = lint_pptx(path)
    assert sum("CONTRAST_UNVERIFIABLE" in item for item in p1) == 1


def test_opaque_dark_card_resolves_transparent_white_text(tmp_path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    card = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1), Inches(1), Inches(4), Inches(2))
    card.fill.solid()
    card.fill.fore_color.rgb = RGBColor(0, 0, 0)
    card._element.find(qn("p:style")).find(qn("a:effectRef")).set("idx", "0")
    text = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(2))
    text.fill.background()
    run = text.text_frame.paragraphs[0].add_run()
    run.text = "white body text on opaque card"
    run.font.size = Pt(18)
    run.font.color.rgb = RGBColor(255, 255, 255)
    path = tmp_path / "opaque-card.pptx"
    prs.save(path)
    p0, _ = lint_pptx(path)
    assert not any("LOW_CONTRAST" in item for item in p0)


def test_group_opaque_dark_card_resolves_transparent_white_text(tmp_path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    group = slide.shapes.add_group_shape()
    group.left, group.top, group.width, group.height = Inches(1), Inches(1), Inches(4), Inches(2)
    card = group.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(4), Inches(2))
    card.fill.solid()
    card.fill.fore_color.rgb = RGBColor(0, 0, 0)
    card._element.find(qn("p:style")).find(qn("a:effectRef")).set("idx", "0")
    text = group.shapes.add_textbox(Inches(0), Inches(0), Inches(4), Inches(2))
    text.fill.background()
    run = text.text_frame.paragraphs[0].add_run()
    run.text = "white group card text"
    run.font.size = Pt(18)
    run.font.color.rgb = RGBColor(255, 255, 255)
    path = tmp_path / "group-opaque-card.pptx"
    prs.save(path)
    p0, _ = lint_pptx(path)
    assert not any("LOW_CONTRAST" in item for item in p0)


def test_picture_boundaries_vector_exif_crop_and_severity(tmp_path):
    class ImageShape:
        name = "test-picture"
        crop_left = crop_right = crop_top = crop_bottom = 0.0

        def __init__(self, blob, ext="png"):
            self.image = type("Image", (), {"blob": blob, "ext": ext})()

    vector_p0, vector_p1 = [], []
    _lint_picture(ImageShape(b"<svg viewBox='0 0 10 10'>ignored</svg>", "svg"), 1, (0, 0, 1, 1), vector_p0, vector_p1)
    assert vector_p0 == [] and vector_p1 == []

    oriented = Image.new("RGB", (40, 80), "white")
    exif = oriented.getexif()
    exif[274] = 6
    stream = io.BytesIO()
    oriented.save(stream, format="JPEG", exif=exif.tobytes())
    exif_p0, exif_p1 = [], []
    _lint_picture(ImageShape(stream.getvalue(), "jpg"), 1, (0, 0, 0.4, 0.2), exif_p0, exif_p1)
    assert not any("IMAGE_DISTORTION" in item for item in exif_p0 + exif_p1)

    guarded = ImageShape(stream.getvalue(), "jpg")
    guarded.crop_left = -1.0
    guarded.crop_right = -1.0
    guarded_p0, guarded_p1 = [], []
    _lint_picture(guarded, 1, (0, 0, 1, 1), guarded_p0, guarded_p1)
    assert isinstance(guarded_p0, list) and isinstance(guarded_p1, list)

    square = io.BytesIO()
    Image.new("RGB", (1000, 1000), "white").save(square, format="PNG")
    severe_p0, severe_p1 = [], []
    _lint_picture(ImageShape(square.getvalue()), 1, (0, 0, 1, 0.5), severe_p0, severe_p1)
    assert any("P0 IMAGE_DISTORTION" in item for item in severe_p0)
    moderate_p0, moderate_p1 = [], []
    _lint_picture(ImageShape(square.getvalue()), 1, (0, 0, 0.93, 1), moderate_p0, moderate_p1)
    assert any("P1 IMAGE_DISTORTION" in item for item in moderate_p1)
    low_p0, low_p1 = [], []
    _lint_picture(ImageShape(square.getvalue()), 1, (0, 0, 10, 10), low_p0, low_p1)
    assert any("LOW_RES_IMAGE" in item for item in low_p1)


def test_omath_run_is_exempt_from_ordinary_text_rules():
    prs = Presentation()
    run = prs.slides.add_slide(prs.slide_layouts[6]).shapes.add_textbox(0, 0, 100, 100).text_frame.paragraphs[0].add_run()
    run.text = "x"
    math = parse_xml(f'<m:oMath {nsdecls("m")}/>' )
    run._r.getparent().remove(run._r)
    math.append(run._r)
    run._r.getparent().append(run._r)
    assert _is_omath_run(run)


def test_field_run_properties_are_read_from_field_nodes():
    prs = Presentation()
    paragraph = prs.slides.add_slide(prs.slide_layouts[6]).shapes.add_textbox(0, 0, 100, 100).text_frame.paragraphs[0]
    run = paragraph.add_run()
    run.text = "field"
    run.font.size = None
    from lxml import etree
    field = etree.Element(qn("a:fld"))
    etree.SubElement(field, qn("a:rPr")).set("sz", "900")
    paragraph._p.append(field)
    assert _effective_pt(run, paragraph) == 9.0
    paragraph2 = prs.slides.add_slide(prs.slide_layouts[6]).shapes.add_textbox(0, 0, 100, 100).text_frame.paragraphs[0]
    run2 = paragraph2.add_run()
    run2.text = "field-ppr"
    run2.font.size = None
    field2 = etree.Element(qn("a:fld"))
    etree.SubElement(etree.SubElement(field2, qn("a:pPr")), qn("a:defRPr")).set("sz", "1000")
    paragraph2._p.append(field2)
    assert _effective_pt(run2, paragraph2) == 10.0


def test_background_candidate_order_counts_shapes_without_coordinates():
    from pptx.enum.dml import MSO_FILL
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    class Fill:
        type = MSO_FILL.BACKGROUND
    missing_coords = type("Shape", (), {"shape_type": MSO_SHAPE_TYPE.AUTO_SHAPE, "left": None, "top": None, "width": None, "height": None, "fill": Fill()})()
    visible = type("Shape", (), {"shape_type": MSO_SHAPE_TYPE.PICTURE, "left": Inches(1), "top": Inches(1), "width": Inches(2), "height": Inches(1), "fill": Fill()})()
    slide = type("Slide", (), {"shapes": [missing_coords, visible]})()
    candidates = _collect_background_candidates(slide)
    assert candidates and candidates[0][0] == 2

