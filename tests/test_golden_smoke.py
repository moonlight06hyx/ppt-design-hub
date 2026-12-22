from __future__ import annotations

import sys
from pathlib import Path

import pymupdf
from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

sys.path.insert(0, str(Path(__file__).parents[1] / "src"))

from ppt_design_hub.lint_deck import lint_pdf, lint_pptx
from ppt_design_hub.pptx_helpers import ROLE_FONT_SPECS, add_rich_runs, style_academic_table


def _add_footer(slide, text: str) -> None:
    box = slide.shapes.add_textbox(Inches(0.5), Inches(7.0), Inches(12), Inches(0.3))
    run = box.text_frame.paragraphs[0].add_run()
    run.text = text
    run.font.size = Pt(10)


def test_ppt_master_group_soft_shadow_omath_and_native_chart_smoke(tmp_path):
    deck = tmp_path / "ppt-master-complex.pptx"
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    outer = slide.shapes.add_group_shape()
    outer.left, outer.top, outer.width, outer.height = Inches(1), Inches(1), Inches(5), Inches(3)
    inner = outer.shapes.add_group_shape()
    inner.left, inner.top, inner.width, inner.height = Inches(0.2), Inches(0.2), Inches(4), Inches(2)
    card = inner.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.1), Inches(0.1), Inches(3), Inches(1))
    card._element.find(qn("p:style")).find(qn("a:effectRef")).set("idx", "0")
    sp_pr = card._element.find(qn("p:spPr"))
    effect_list = etree.SubElement(sp_pr, qn("a:effectLst"))
    shadow = etree.SubElement(effect_list, qn("a:outerShdw"), blurRad="63500", dist="19050", dir="2700000", algn="ctr", rotWithShape="0")
    color = etree.SubElement(shadow, qn("a:srgbClr"), val="000000")
    etree.SubElement(color, qn("a:alpha"), val="10000")
    effect_list.append(shadow)
    text = inner.shapes.add_textbox(Inches(0.2), Inches(1.2), Inches(3), Inches(0.6))
    run = text.text_frame.paragraphs[0].add_run()
    run.text = "Nested group label"
    run.font.size = Pt(18)

    formula = slide.shapes.add_textbox(Inches(7), Inches(1), Inches(3), Inches(0.7))
    math_run = formula.text_frame.paragraphs[0].add_run()
    math_run.text = "x"
    paragraph_xml = formula.text_frame.paragraphs[0]._p
    math = paragraph_xml.makeelement("{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath")
    paragraph_xml.remove(math_run._r)
    math.append(math_run._r)
    paragraph_xml.append(math)

    chart_data = CategoryChartData()
    chart_data.categories = ["A", "B"]
    chart_data.add_series("Values", [2, 3])
    slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(7), Inches(2), Inches(4), Inches(3), chart_data)
    _add_footer(slide, "Golden smoke — ppt-master route")
    prs.save(deck)

    p0, _ = lint_pptx(deck, profile="ppt-master")
    assert not p0


def test_academic_defense_kpi_table_ooxml_citations_and_references_smoke(tmp_path):
    assert ROLE_FONT_SPECS["kpi_hero"] == (40.0, 34.0, 52.0)
    deck = tmp_path / "academic-defense.pptx"
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    hero = prs.slides.add_slide(prs.slide_layouts[6])
    number_box = hero.shapes.add_textbox(Inches(1), Inches(1), Inches(5), Inches(1.2))
    add_rich_runs(number_box.text_frame.paragraphs[0], "42%", role="kpi_hero", bold=True)
    title_box = hero.shapes.add_textbox(Inches(1), Inches(2.4), Inches(10), Inches(0.7))
    add_rich_runs(title_box.text_frame.paragraphs[0], "The electrolyte retains high ionic conductivity", role="title")
    _add_footer(hero, "Measured at 25 °C")

    evidence = prs.slides.add_slide(prs.slide_layouts[6])
    title = evidence.shapes.add_textbox(Inches(0.8), Inches(0.5), Inches(10), Inches(0.5))
    add_rich_runs(title.text_frame.paragraphs[0], "Transport properties and composition", role="title")
    formula_box = evidence.shapes.add_textbox(Inches(0.8), Inches(1.2), Inches(5), Inches(0.6))
    add_rich_runs(formula_box.text_frame.paragraphs[0], "Li_{6}PS_{5}Cl shows stable transport [1][2].")
    table = evidence.shapes.add_table(2, 2, Inches(0.8), Inches(2), Inches(8), Inches(1.3)).table
    table.cell(0, 0).text = "Composition"
    table.cell(0, 1).text = "Conductivity"
    table.cell(1, 0).text = "Li6PS5Cl"
    table.cell(1, 1).text = "3.2 mS/cm"
    style_academic_table(table)
    _add_footer(evidence, "Values are measured data")

    references = prs.slides.add_slide(prs.slide_layouts[6])
    reference_text = references.shapes.add_textbox(Inches(0.8), Inches(0.8), Inches(10), Inches(1))
    add_rich_runs(reference_text.text_frame.paragraphs[0], "References\n[1] Example source one\n[2] Example source two")
    _add_footer(references, "References")
    prs.save(deck)

    p0, p1 = lint_pptx(deck)
    assert not p0
    assert not any("CITATION_MISMATCH" in item for item in p1)


def test_yu_apple_16_9_high_resolution_pdf_footer_and_image_smoke(tmp_path):
    image_path = tmp_path / "high-dpi.png"
    Image.new("RGB", (1920, 1080), (235, 238, 242)).save(image_path)
    pdf_path = tmp_path / "yu-apple-export.pdf"
    with pymupdf.open() as document:
        page = document.new_page(width=960, height=540)
        page.insert_text((40, 90), "High resolution reading page", fontsize=20)
        page.insert_image(pymupdf.Rect(80, 130, 880, 470), filename=str(image_path))
        page.insert_text((40, 525), "Page 1", fontsize=8)
        document.save(pdf_path)

    p0, p1 = lint_pdf(pdf_path, profile="yu-apple")
    assert not p0
    assert not any("LOW_RES_IMAGE" in item or "PDF_ASPECT_RATIO" in item for item in p1)
