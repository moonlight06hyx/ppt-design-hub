import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parents[1] / "scripts"))
from lint_deck import lint_html


def test_html_units_media_and_svg_are_handled(tmp_path):
    html = tmp_path / "deck.html"
    html.write_text(
        """<style>
        @media screen { .body { font-size: 1rem; } }
        .caption { font-size: 12pt; }
        </style>
        <h1>Why does this matter?</h1>
        <svg><text>TODO _x</text></svg>
        <p>不是终点，而是起点</p>
        """,
        encoding="utf-8",
    )
    p0, p1 = lint_html(html)
    assert any("TINY_FONT" in item for item in p0)
    assert not any("PLACEHOLDER" in item for item in p0)
    assert any("QUESTION_TITLE" in item for item in p1)


def test_html_clamp_minimum_is_checked(tmp_path):
    html = tmp_path / "deck.html"
    html.write_text('<style>.body{font-size:clamp(12px,2vw,24px)}</style><p>Body</p>', encoding="utf-8")
    p0, _ = lint_html(html)
    assert any("TINY_FONT" in item for item in p0)


def test_html_print_media_is_skipped_and_shared_p1_rules_match(tmp_path):
    html = tmp_path / "shared.html"
    html.write_text(
        """<style>@media print { .body { font-size: 8px; } }
        @media screen { .body { font-size: 1rem; } }</style>
        <h1>Why does this matter?</h1>
        <p>不是终点，而是起点</p>
        <p>遗憾的是，存在一定局限，不能据此下结论。</p>
        <p>· · · · · · · · · · · · · · · · · · · · · ·</p>""",
        encoding="utf-8",
    )
    p0, p1 = lint_html(html)
    assert not any("8.0px" in item for item in p0)
    assert any("QUESTION_TITLE" in item for item in p1)
    assert any("AI_PROSE_PATTERN" in item for item in p1)
    assert any("DEFENSIVE_HEDGING" in item for item in p1)
    assert any("DOT_SPAM" in item for item in p1)


def test_html_question_titles_and_css_exempt_vars(tmp_path):
    html = tmp_path / "selectors.html"
    html.write_text(
        """<style>
        --caption-size: 8px;
        @import url('print.css'); @media print { .body { font-size: 8px; } }
        .caption { font-size: var(--caption-size) !important; }
        .body { font-size: 8px !important; }
        </style>
        <div class="body">Why is this body text?</div>
        <div class="heading">How does this work?</div>
        <h2>FAQ?</h2>""",
        encoding="utf-8",
    )
    p0, p1 = lint_html(html)
    assert any("8.0px" in item and "body" in item for item in p0)
    assert not any("caption" in item for item in p0)
    assert sum("QUESTION_TITLE" in item for item in p1) == 1

