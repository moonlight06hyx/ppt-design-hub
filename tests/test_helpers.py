import sys
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn

sys.path.insert(0, str(Path(__file__).parents[1] / "scripts"))
from pptx_helpers import _set_run_font, add_rich_runs, strip_shadow


def test_set_run_font_keeps_rpr_order_with_hyperlink():
    prs = Presentation()
    run = prs.slides.add_slide(prs.slide_layouts[6]).shapes.add_textbox(0, 0, 100, 100).text_frame.paragraphs[0].add_run()
    run.text = "text"
    rpr = run._r.get_or_add_rPr()
    etree.SubElement(rpr, qn("a:hlinkClick"))
    _set_run_font(run, "Microsoft YaHei", 15, (0, 0, 0))
    tags = [child.tag for child in rpr]
    assert tags.index(qn("a:latin")) < tags.index(qn("a:hlinkClick"))
    assert tags.index(qn("a:ea")) < tags.index(qn("a:hlinkClick"))
    assert tags.index(qn("a:cs")) < tags.index(qn("a:hlinkClick"))


def test_strip_shadow_inserts_effect_before_3d_and_extensions():
    prs = Presentation()
    shape = prs.slides.add_slide(prs.slide_layouts[6]).shapes.add_shape(1, 0, 0, 100, 100)
    sppr = shape._element.find(qn("p:spPr"))
    etree.SubElement(sppr, qn("a:scene3d"))
    etree.SubElement(sppr, qn("a:sp3d"))
    etree.SubElement(sppr, qn("a:extLst"))
    strip_shadow(shape)
    tags = [child.tag for child in sppr]
    assert tags.index(qn("a:effectLst")) < tags.index(qn("a:scene3d"))


def test_add_rich_runs_emits_baseline_sub_and_sup_runs():
    prs = Presentation()
    paragraph = prs.slides.add_slide(prs.slide_layouts[6]).shapes.add_textbox(0, 0, 100, 100).text_frame.paragraphs[0]
    add_rich_runs(paragraph, "v_{max} and x^{2}")
    baselines = [run._r.get_or_add_rPr().get("baseline") for run in paragraph.runs]
    assert "-25000" in baselines
    assert "30000" in baselines

