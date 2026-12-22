import json
import sys
from pathlib import Path

import pytest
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
    assert payload["tool_version"] == "0.2.0"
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

