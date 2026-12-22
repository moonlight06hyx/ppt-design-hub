import sys
from pathlib import Path

from lxml import etree
import pytest
from pptx import Presentation
from pptx.oxml.ns import qn

sys.path.insert(0, str(Path(__file__).parents[1] / "scripts"))
from pptx_helpers import _set_run_font, add_rich_runs, apply_mpl_theme, audit_and_save_fig, render_formula_png, strip_shadow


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


def test_audit_and_save_fig_writes_chart_metadata(tmp_path):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    fig, ax = plt.subplots()
    ax.bar([0, 1], [1, 2])
    output = tmp_path / "intermediate" / "charts" / "demo.png"
    warnings = audit_and_save_fig(fig, output, meta={"metric": "accuracy", "source": "measured"})
    plt.close(fig)
    assert output.exists()
    assert (output.parent / "demo.meta.json").exists()
    assert isinstance(warnings, list)


def test_mpl_theme_and_formula_fallback(tmp_path):
    apply_mpl_theme()
    with pytest.raises(RuntimeError, match="Formula rendering failed"):
        render_formula_png(r"\\begin{cases}x\\end{cases}", tmp_path / "formula.png")


def test_audit_horizontal_bar_numeric_axis_and_false_bar_override(tmp_path):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt

    fig, ax = plt.subplots()
    ax.barh(["a", "b"], [2, 3])
    ax.set_xlim(1, 4)
    with pytest.warns(RuntimeWarning, match="CHART_ZERO_BASELINE"):
        horizontal_warnings = audit_and_save_fig(fig, tmp_path / "horizontal.png")
    assert any("CHART_ZERO_BASELINE" in item for item in horizontal_warnings)
    false_override_warnings = audit_and_save_fig(fig, tmp_path / "not-bar.png", is_bar=False)
    assert not any("CHART_ZERO_BASELINE" in item for item in false_override_warnings)
    plt.close(fig)


def test_chart_metadata_defaults_to_intermediate_charts(tmp_path):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt

    fig, ax = plt.subplots()
    ax.plot([1, 2], [2, 3])
    output = tmp_path / "exports" / "plot.png"
    with pytest.warns(RuntimeWarning):
        audit_and_save_fig(fig, output, meta={"metric": "score", "max": 3})
    plt.close(fig)
    assert (tmp_path / "intermediate" / "charts" / "plot.meta.json").exists()

