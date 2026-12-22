import json
import sys
from pathlib import Path

import pytest
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

sys.path.insert(0, str(Path(__file__).parents[1] / "scripts"))
import lint_deck


def make_pptx(path: Path, text: str = "TODO"):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(5), Inches(1))
    run = box.text_frame.paragraphs[0].add_run()
    run.text = text
    run.font.size = Pt(18)
    run.font.color.rgb = RGBColor(20, 20, 20)
    prs.save(path)


def test_json_profile_and_result_hash(monkeypatch, tmp_path, capsys):
    deck = tmp_path / "deck.pptx"
    make_pptx(deck)
    monkeypatch.setattr(lint_deck.sys, "argv", ["lint_deck.py", str(deck), "--json", "--profile", "ppt-master"])
    assert lint_deck.main() == 1
    payload = json.loads(capsys.readouterr().out)
    assert payload["tool_version"] == lint_deck.TOOL_VERSION
    assert len(payload["sha256"]) == 8
    assert payload["issues"][0]["rule"] == "PLACEHOLDER"


def test_p0_ignore_is_rejected(monkeypatch, tmp_path, capsys):
    deck = tmp_path / "deck.pptx"
    make_pptx(deck)
    monkeypatch.setattr(lint_deck.sys, "argv", ["lint_deck.py", str(deck), "--ignore", "PLACEHOLDER"])
    assert lint_deck.main() == 2
    assert "P0 rules cannot be ignored" in capsys.readouterr().err


def test_p0_only_max_issues_and_toml_p1_config(monkeypatch, tmp_path, capsys):
    deck = tmp_path / "deck.pptx"
    make_pptx(deck, "TODO TBD " + "A " * 200)
    config = tmp_path / "lint.toml"
    config.write_text("[thresholds]\nwall_of_text = 20\n", encoding="utf-8")
    monkeypatch.setattr(lint_deck.sys, "argv", ["lint_deck.py", str(deck), "--config", str(config), "--p0-only", "--max-issues", "1"])
    assert lint_deck.main() == 1
    output = capsys.readouterr().out
    assert "P0 PLACEHOLDER" in output
    assert "WALL_OF_TEXT" not in output
    assert "additional issues hidden" in output


def test_p1_ignore_is_allowed(monkeypatch, tmp_path, capsys):
    deck = tmp_path / "deck.pptx"
    make_pptx(deck, "A " * 200)
    monkeypatch.setattr(lint_deck.sys, "argv", ["lint_deck.py", str(deck), "--ignore", "WALL_OF_TEXT"])
    assert lint_deck.main() == 0
    assert "WALL_OF_TEXT" not in capsys.readouterr().out


def test_plan_parse_error_and_wall_of_text(tmp_path):
    deck = tmp_path / "deck.pptx"
    prs = Presentation()
    prs.slides.add_slide(prs.slide_layouts[6])
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(5), Inches(3))
    run = box.text_frame.paragraphs[0].add_run()
    run.text = "A " * 200
    run.font.size = Pt(18)
    prs.save(deck)
    bad_plan = tmp_path / "bad.md"
    bad_plan.write_text("| slide | title |\n| --- | --- |\n", encoding="utf-8")
    p0, p1 = lint_deck.lint_pptx(deck, plan=bad_plan)
    assert any("PLAN_PARSE_ERROR" in item for item in p0)
    assert any("WALL_OF_TEXT" in item for item in p1)


def test_citation_and_chart_metadata_conflicts(tmp_path):
    deck = tmp_path / "citations.pptx"
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    body = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(5), Inches(1))
    body.text = "Measured accuracy is 70% [1][2] [111]"
    ref = prs.slides.add_slide(prs.slide_layouts[6])
    ref_box = ref.shapes.add_textbox(Inches(1), Inches(1), Inches(5), Inches(1))
    ref_box.text = "References\n[1] Source one"
    prs.save(deck)
    meta = tmp_path / "charts"
    meta.mkdir()
    (meta / "accuracy.meta.json").write_text('{"metric":"accuracy","max":95}', encoding="utf-8")
    _, p1 = lint_deck.lint_pptx(deck, charts_meta_dir=meta)
    assert any("CITATION_MISMATCH" in item for item in p1)
    assert any("CHART_DATA_CONFLICT" in item for item in p1)


def test_fix_default_shadow_preserves_geometry(tmp_path):
    deck = tmp_path / "deck.pptx"
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1), Inches(1), Inches(3), Inches(1))
    shape._element.find(qn("p:style")).find(qn("a:effectRef")).set("idx", "2")
    prs.save(deck)
    monkeypatch = pytest.MonkeyPatch()
    monkeypatch.setattr(lint_deck.sys, "argv", ["lint_deck.py", str(deck), "--fix"])
    try:
        assert lint_deck.main() == 0
    finally:
        monkeypatch.undo()
    fixed = tmp_path / "deck_fixed.pptx"
    assert fixed.exists()
    reopened = Presentation(fixed)
    assert reopened.slides[0].shapes[0].width == shape.width


def test_fix_unicode_font_slots_and_notes(tmp_path):
    deck = tmp_path / "unicode.pptx"
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(5), Inches(1))
    paragraph = box.text_frame.paragraphs[0]
    run = paragraph.add_run()
    run.text = "A⁻B"
    run.font.size = Pt(18)
    run.font.name = "Noto Sans CJK SC"
    rpr = run._r.get_or_add_rPr()
    rpr.find(qn("a:latin")).set("typeface", "Noto Sans CJK SC")
    from lxml import etree
    etree.SubElement(rpr, qn("a:hlinkClick"))
    slide.notes_slide.notes_text_frame.text = "remove this note"
    prs.save(deck)
    output, p0, _ = lint_deck._fix_pptx(deck, allow_notes=False, in_place=False)
    assert output.exists()
    assert not p0
    fixed = Presentation(output)
    fixed_run = fixed.slides[0].shapes[0].text_frame.paragraphs[0].runs[0]
    fixed_rpr = fixed_run._r.get_or_add_rPr()
    assert fixed.slides[0].notes_slide.notes_text_frame.text.strip() == ""
    assert all(fixed_rpr.find(qn(tag)) is not None for tag in ("a:latin", "a:ea", "a:cs"))
    assert any(run._r.get_or_add_rPr().get("baseline") for run in fixed.slides[0].shapes[0].text_frame.paragraphs[0].runs)


def test_fix_unicode_merges_segments_preserves_spaces_and_maps_full_block():
    prs = Presentation()
    paragraph = prs.slides.add_slide(prs.slide_layouts[6]).shapes.add_textbox(0, 0, 100, 100).text_frame.paragraphs[0]
    paragraph.add_run().text = " leadⁱⁿₐₑₒₕₖₗₘₚₛₜ¹²³ tail "
    assert lint_deck._fix_unicode_in_paragraph(paragraph)
    runs = paragraph._p.findall(qn("a:r"))
    assert len(runs) == 5
    assert [run.find(qn("a:t")).text for run in runs] == [" lead", "in", "aeohklmpst", "123", " tail "]
    assert runs[0].find(qn("a:t")).get("{http://www.w3.org/XML/1998/namespace}space") == "preserve"
    assert runs[-1].find(qn("a:t")).get("{http://www.w3.org/XML/1998/namespace}space") == "preserve"
    assert runs[1].find(qn("a:rPr")).get("baseline") == "30000"
    assert runs[2].find(qn("a:rPr")).get("baseline") == "-25000"


def test_fix_json_uses_fixed_output_hash_and_forwards_lint_options(monkeypatch, tmp_path, capsys):
    deck = tmp_path / "deck.pptx"
    make_pptx(deck, "AⁱB")
    plan = tmp_path / "plan.md"
    plan.write_text(
        "| slide | role | title | layout_pattern | visual_carrier |\n"
        "| --- | --- | --- | --- | --- |\n"
        "| 1 | body | Title | evidence | text |\n",
        encoding="utf-8",
    )
    charts = tmp_path / "charts"
    charts.mkdir()
    config = tmp_path / "lint.toml"
    config.write_text("[thresholds]\nwall_of_text = 50\n", encoding="utf-8")
    seen = {}
    original = lint_deck.lint_pptx

    def capture(path, **kwargs):
        seen.update(kwargs)
        return original(path, **kwargs)

    monkeypatch.setattr(lint_deck, "lint_pptx", capture)
    monkeypatch.setattr(lint_deck.sys, "argv", ["lint_deck.py", str(deck), "--fix", "--json", "--profile", "relaxed", "--plan", str(plan), "--charts-meta-dir", str(charts), "--config", str(config)])
    assert lint_deck.main() == 0
    output = capsys.readouterr().out
    payload = json.loads(output)
    fixed = tmp_path / "deck_fixed.pptx"
    import hashlib
    assert payload["deck"] == str(fixed)
    assert payload["sha256"] == hashlib.sha256(fixed.read_bytes()).hexdigest()[:8]
    assert "Fixed deck written" not in output
    assert seen == {"allow_notes": False, "profile": "relaxed", "plan": plan, "charts_meta_dir": charts, "config": {"thresholds": {"wall_of_text": 50}}}


def test_wall_of_text_uses_single_paragraph_and_citation_tokens_are_strict():
    assert not lint_deck._wall_of_text_issues([(2, "one\ntwo\nthree\nfour")], threshold=20)
    assert lint_deck._citation_numbers("[1-3] [Figure 1] [1.5, 2.5] [-1, 1, 0] [111] [1, 4]") == {1, 2, 3, 4}


def test_html_wall_of_text_is_per_slide_and_excludes_ui_and_tables(tmp_path):
    html = tmp_path / "slides.html"
    html.write_text(
        '<nav>navigation long text ' + "N " * 300 + '</nav>'
        '<section class="slide"><h1>One</h1><p>short</p><table><tr><td>' + "table " * 200 + '</td></tr></table><div class="foot">' + "footer " * 100 + '</div></section>'
        '<div class="slide active"><p>another slide</p></div>',
        encoding="utf-8",
    )
    _, p1 = lint_deck.lint_html(html)
    assert not any("WALL_OF_TEXT" in item for item in p1)


def test_pdf_dependency_is_p0_and_never_filtered(monkeypatch):
    item = "[P0 PDF_DEPENDENCY] missing"
    assert "PDF_DEPENDENCY" in lint_deck.P0_RULES
    assert lint_deck._filter_issues([item], {"PDF_DEPENDENCY"}) == [item]


def test_ppt_master_relaxes_bookend_and_washed_body_only(tmp_path):
    deck = tmp_path / "bookends.pptx"
    prs = Presentation()
    for index in range(4):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = RGBColor(0, 0, 0) if index in (0, 3) else RGBColor(255, 255, 255)
        if index == 1:
            box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(5), Inches(1))
            run = box.text_frame.paragraphs[0].add_run()
            run.text = "Muted body prose is intentionally long enough to exceed the caption exception."
            run.font.size = Pt(18)
            run.font.color.rgb = RGBColor(100, 100, 100)
    prs.save(deck)
    _, academic = lint_deck.lint_pptx(deck)
    _, master = lint_deck.lint_pptx(deck, profile="ppt-master")
    assert any("BOOKEND_BG_SPLIT" in item for item in academic)
    assert any("WASHED_OUT_BODY" in item for item in academic)
    assert not any("BOOKEND_BG_SPLIT" in item or "WASHED_OUT_BODY" in item for item in master)


def test_fix_table_cell_and_default_paragraph_font_slots(tmp_path):
    deck = tmp_path / "table.pptx"
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    table = slide.shapes.add_table(1, 1, Inches(1), Inches(1), Inches(4), Inches(1)).table
    paragraph = table.cell(0, 0).text_frame.paragraphs[0]
    paragraph.text = "Cellⁱ text"
    ppr = paragraph._p.get_or_add_pPr()
    default_rpr = ppr.get_or_add_defRPr()
    etree.SubElement(default_rpr, qn("a:latin")).set("typeface", "Noto Sans CJK SC")
    etree.SubElement(default_rpr, qn("a:hlinkClick"))
    prs.save(deck)
    output, _, _ = lint_deck._fix_pptx(deck, allow_notes=True, in_place=False)
    fixed = Presentation(output)
    cell_para = fixed.slides[0].shapes[0].table.cell(0, 0).text_frame.paragraphs[0]
    assert [run.text for run in cell_para.runs] == ["Cell", "i", " text"]
    fixed_default = cell_para._p.find(qn("a:pPr")).find(qn("a:defRPr"))
    assert [child.tag for child in fixed_default][:3] == [qn("a:latin"), qn("a:ea"), qn("a:cs")]
    assert all(fixed_default.find(qn(tag)).get("typeface") == "Microsoft YaHei" for tag in ("a:latin", "a:ea", "a:cs"))
    assert fixed_default.find(qn("a:hlinkClick")) is not None


def test_chart_metadata_is_auto_detected_from_deck_directory(tmp_path):
    deck = tmp_path / "auto.pptx"
    make_pptx(deck, "Accuracy measured at 72%.")
    metadata = tmp_path / "intermediate" / "charts"
    metadata.mkdir(parents=True)
    (metadata / "accuracy.meta.json").write_text('{"metric":"accuracy","max":95}', encoding="utf-8")
    _, p1 = lint_deck.lint_pptx(deck)
    assert any("CHART_DATA_CONFLICT" in item for item in p1)


def test_plan_uses_first_table_resets_layout_after_cover_and_reads_page_receipt(tmp_path):
    plan = tmp_path / "deck_plan.md"
    plan.write_text(
        "| slide | role | title | layout_pattern | visual_carrier |\n"
        "| --- | --- | --- | --- | --- |\n"
        "| 1 | cover | Opening | hero | image |\n"
        "| 2 | body | First | hero | chart |\n"
        "| 3 | body | Second | hero | chart |\n\n"
        "| unrelated | table | ignored | section |\n"
        "| --- | --- | --- | --- |\n"
        "| 1 | invalid | ignored | row |\n",
        encoding="utf-8",
    )
    _, issues = lint_deck._parse_deck_plan(plan)
    assert len(issues) == 0
    plan_issues = lint_deck._plan_issues(plan, total_slides=3)
    assert sum("PLAN_LAYOUT_REPEAT" in item for item in plan_issues) == 1
    assert lint_deck._issue_record("[P1 LOW_RES_IMAGE] Page 12: low DPI")["slide"] == 12

