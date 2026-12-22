"""Semantic typography, 3-line academic tables, palette-matched matplotlib,
shadow-stripping, and math helpers for python-pptx.

Import these helpers in deck build scripts instead of scattering raw Pt(...) calls.
Font-size floors and caption/footer character limits are enforced with runtime
assertions so tiny text cannot sneak in under layout pressure.
"""

from __future__ import annotations

import re
import json
import warnings
from pathlib import Path
from typing import Iterable, Optional, Tuple

from lxml import etree
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Pt

# Role -> (default_pt, min_pt, max_pt)
ROLE_FONT_SPECS = {
    "kpi_hero": (40.0, 34.0, 52.0),
    "title": (24.0, 22.0, 34.0),
    "cover_title": (34.0, 28.0, 48.0),
    "section_header": (17.0, 15.5, 22.0),
    "body": (15.0, 13.5, 20.0),
    "equation": (15.5, 14.0, 24.0),
    "table": (13.0, 12.0, 16.0),
    "caption": (12.5, 12.0, 14.5),
    "footer": (10.0, 9.5, 11.5),
}

CAPTION_MAX_CHARS = 55
FOOTER_MAX_CHARS = 80

_RICH_TOKEN_RE = re.compile(r"(_\{[^}]+\}|\^\{[^}]+\})")


def _validate_size(role: str, size_pt: Optional[float]) -> float:
    if role not in ROLE_FONT_SPECS:
        raise ValueError(f"Unknown typography role: {role!r}. Valid: {list(ROLE_FONT_SPECS)}")
    default_pt, min_pt, max_pt = ROLE_FONT_SPECS[role]
    pt = float(default_pt if size_pt is None else size_pt)
    if pt < min_pt or pt > max_pt:
        raise AssertionError(
            f"[FONT FLOOR BLOCK] Role {role!r} requires {min_pt}-{max_pt} pt, got {pt} pt. "
            "Never shrink font size to fit! Tighten phrasing directly or split the slide."
        )
    return pt


def _set_run_font(
    run,
    font_name: str,
    size_pt: float,
    color_rgb: Tuple[int, int, int],
    bold: bool = False,
    italic: bool = False,
) -> None:
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = RGBColor(*color_rgb)
    rPr = run._r.get_or_add_rPr()
    # CT_TextCharacterProperties places latin/ea/cs before hyperlinks, rtl,
    # and extLst. Reinsert all three slots instead of appending after an
    # existing hlinkClick or extension node.
    font_tags = ("a:latin", "a:ea", "a:cs")
    existing = []
    for tag in font_tags:
        el = rPr.find(qn(tag))
        if el is not None:
            rPr.remove(el)
        else:
            el = etree.Element(qn(tag))
        el.set("typeface", font_name)
        existing.append(el)
    after_tags = {qn(tag) for tag in ("a:sym", "a:hlinkClick", "a:hlinkMouseOver", "a:rtl", "a:extLst")}
    insert_idx = len(rPr)
    for i, child in enumerate(rPr):
        if child.tag in after_tags:
            insert_idx = i
            break
    for el in existing:
        rPr.insert(insert_idx, el)
        insert_idx += 1


def add_rich_runs(
    paragraph,
    text: str,
    role: str = "body",
    font_name: str = "Microsoft YaHei",
    size_pt: Optional[float] = None,
    color_rgb: Tuple[int, int, int] = (23, 26, 28),
    bold: bool = False,
    italic: bool = False,
    align: Optional[PP_ALIGN] = None,
) -> None:
    """Append text supporting inline _{sub} and ^{sup} OOXML baseline runs.

    Example: add_rich_runs(p, "Wall shear τ_{w} and velocity v^{2}", role="body")
    """
    pt = _validate_size(role, size_pt)
    visible_len = len(re.sub(r"[_^]\{([^}]+)\}", r"\1", text).strip())
    if role == "caption" and visible_len > CAPTION_MAX_CHARS:
        raise AssertionError(
            f"[CAPTION STUFFING BLOCK] Caption has {visible_len} visible chars (max {CAPTION_MAX_CHARS}). "
            "Use role='body' (>= 13.5 pt) for explanatory text or trim to a concise figure/source label."
        )
    if role == "footer" and visible_len > FOOTER_MAX_CHARS:
        raise AssertionError(
            f"[FOOTER STUFFING BLOCK] Footer text has {visible_len} visible chars (max {FOOTER_MAX_CHARS}). "
            "Do not smuggle body copy into footer size."
        )
    if align is not None:
        paragraph.alignment = align

    parts = _RICH_TOKEN_RE.split(text)
    for part in parts:
        if not part:
            continue
        run = paragraph.add_run()
        if part.startswith("_{") and part.endswith("}"):
            run.text = part[2:-1]
            _set_run_font(run, font_name, pt, color_rgb, bold=bold, italic=italic)
            run._r.get_or_add_rPr().set("baseline", "-25000")
        elif part.startswith("^{") and part.endswith("}"):
            run.text = part[2:-1]
            _set_run_font(run, font_name, pt, color_rgb, bold=bold, italic=italic)
            run._r.get_or_add_rPr().set("baseline", "30000")
        else:
            run.text = part
            _set_run_font(run, font_name, pt, color_rgb, bold=bold, italic=italic)


def add_title(paragraph, text: str, **kwargs) -> None:
    kwargs.setdefault("bold", True)
    add_rich_runs(paragraph, text, role="title", **kwargs)


def add_cover_title(paragraph, text: str, **kwargs) -> None:
    kwargs.setdefault("bold", True)
    add_rich_runs(paragraph, text, role="cover_title", **kwargs)


def add_section_header(paragraph, text: str, **kwargs) -> None:
    kwargs.setdefault("bold", True)
    add_rich_runs(paragraph, text, role="section_header", **kwargs)


def add_body(paragraph, text: str, **kwargs) -> None:
    add_rich_runs(paragraph, text, role="body", **kwargs)


def add_table_cell(paragraph, text: str, **kwargs) -> None:
    add_rich_runs(paragraph, text, role="table", **kwargs)


def add_caption(paragraph, text: str, **kwargs) -> None:
    add_rich_runs(paragraph, text, role="caption", **kwargs)


def add_footer(paragraph, text: str, **kwargs) -> None:
    add_rich_runs(paragraph, text, role="footer", **kwargs)


def strip_shadow(shape) -> None:
    """Remove default PowerPoint/LibreOffice theme drop shadows on flat shapes."""
    sp = shape._element
    spPr = sp.find(qn("p:spPr"))
    if spPr is not None:
        effectLst = spPr.find(qn("a:effectLst"))
        if effectLst is not None:
            spPr.remove(effectLst)
        effectLst = etree.Element(qn("a:effectLst"))
        after_tags = {qn(tag) for tag in ("a:scene3d", "a:sp3d", "a:extLst")}
        insert_idx = len(spPr)
        for i, child in enumerate(spPr):
            if child.tag in after_tags:
                insert_idx = i
                break
        spPr.insert(insert_idx, effectLst)

    style = sp.find(qn("p:style"))
    if style is not None:
        effectRef = style.find(qn("a:effectRef"))
        if effectRef is not None:
            effectRef.set("idx", "0")


def _set_cell_border(cell, side: str, hex_color: Optional[str], width_pt: float = 1.0) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tag = qn(f"a:ln{side}")
    old = tcPr.find(tag)
    if old is not None:
        tcPr.remove(old)
    ln = etree.Element(tag)
    if hex_color is None:
        etree.SubElement(ln, qn("a:noFill"))
    else:
        ln.set("w", str(int(width_pt * 12700)))
        solid = etree.SubElement(ln, qn("a:solidFill"))
        srgb = etree.SubElement(solid, qn("a:srgbClr"))
        srgb.set("val", hex_color.lstrip("#").upper())

    # ECMA-376 CT_TableCellProperties requires lnL/lnR/lnT/lnB BEFORE fill/diagonal/3D children
    after_tags = {
        qn("a:lnTlToBr"),
        qn("a:lnBlToTr"),
        qn("a:cell3D"),
        qn("a:noFill"),
        qn("a:solidFill"),
        qn("a:gradFill"),
        qn("a:blipFill"),
        qn("a:pattFill"),
        qn("a:grpFill"),
        qn("a:headers"),
        qn("a:extLst"),
    }
    insert_idx = len(tcPr)
    for i, child in enumerate(tcPr):
        if child.tag in after_tags:
            insert_idx = i
            break
    tcPr.insert(insert_idx, ln)


def style_academic_table(
    table,
    accent_rgb: Tuple[int, int, int] = (155, 29, 32),
    tint_rgb: Tuple[int, int, int] = (251, 243, 243),
    highlight_rows: Iterable[int] = (),
    font_name: str = "Microsoft YaHei",
    size_pt: float = 13.0,
) -> None:
    """Apply clean publication-grade 3-line academic/consulting table styling.

    Removes vertical gridlines, draws crisp top/bottom accent rules, tints the
    header and optional highlight rows, and enforces >= 12.0 pt typography.
    """
    _validate_size("table", size_pt)
    accent_hex = "{:02X}{:02X}{:02X}".format(*accent_rgb)
    rule_gray = "D8DCE2"
    hl_set = set(highlight_rows)
    n_rows = len(table.rows)

    for r_idx, row in enumerate(table.rows):
        is_header = r_idx == 0
        is_last = r_idx == n_rows - 1
        is_hl = r_idx in hl_set
        for c_idx, cell in enumerate(row.cells):
            _set_cell_border(cell, "L", None)
            _set_cell_border(cell, "R", None)
            _set_cell_border(cell, "T", accent_hex if is_header else None, width_pt=1.5)
            if is_header:
                _set_cell_border(cell, "B", accent_hex, width_pt=1.0)
            elif is_last:
                _set_cell_border(cell, "B", accent_hex, width_pt=1.5)
            else:
                _set_cell_border(cell, "B", rule_gray, width_pt=0.5)

            cell.fill.solid()
            if is_header or is_hl:
                cell.fill.fore_color.rgb = RGBColor(*tint_rgb)
            else:
                cell.fill.fore_color.rgb = RGBColor(255, 255, 255)

            from pptx.enum.text import MSO_ANCHOR
            from pptx.util import Inches
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.08)
            cell.margin_right = Inches(0.08)
            cell.margin_top = Inches(0.05)
            cell.margin_bottom = Inches(0.05)

            for p in cell.text_frame.paragraphs:
                p.alignment = PP_ALIGN.LEFT if c_idx == 0 else PP_ALIGN.CENTER
                for run in p.runs:
                    has_explicit_rgb = False
                    try:
                        from pptx.enum.dml import MSO_COLOR_TYPE
                        has_explicit_rgb = bool(
                            run.font.color
                            and run.font.color.type == MSO_COLOR_TYPE.RGB
                            and run.font.color.rgb is not None
                        )
                    except Exception:
                        has_explicit_rgb = False
                    fg = (
                        (run.font.color.rgb[0], run.font.color.rgb[1], run.font.color.rgb[2])
                        if (has_explicit_rgb and not is_header and not is_hl)
                        else (accent_rgb if (is_header or is_hl) else (30, 34, 38))
                    )
                    keep_bold = bool(run.font.bold) or is_header or is_hl
                    _set_run_font(run, font_name, size_pt, fg, bold=keep_bold, italic=bool(run.font.italic))


def apply_mpl_theme(
    accent_hex: str = "#9B1D20",
    secondary_hex: str = "#2B5B84",
    muted_hex: str = "#7A828C",
    font_families: Tuple[str, ...] = ("Microsoft YaHei", "SimHei", "DejaVu Sans"),
) -> None:
    """Configure matplotlib so charts inherit the deck palette and clean editorial spines."""
    import matplotlib as mpl
    from matplotlib import font_manager
    from cycler import cycler
    import sys

    if sys.platform == "darwin":
        font_families = ("PingFang SC", "Hiragino Sans GB", "Noto Sans CJK SC", "Source Han Sans SC", "WenQuanYi Micro Hei", "DengXian") + font_families
    elif sys.platform.startswith("linux"):
        font_families = ("Noto Sans CJK SC", "Source Han Sans SC", "WenQuanYi Micro Hei", "DengXian") + font_families
    detected = []
    for candidate in font_families:
        try:
            resolved = font_manager.findfont(candidate, fallback_to_default=False)
        except Exception:
            continue
        if resolved and Path(resolved).exists():
            detected.append(candidate)
    if detected:
        font_families = tuple(dict.fromkeys(detected + list(font_families)))

    mpl.rcParams.update(
        {
            "font.sans-serif": list(font_families),
            "axes.unicode_minus": False,
            "axes.edgecolor": "#C8CDD4",
            "axes.linewidth": 0.9,
            "axes.spines.top": False,
            "axes.spines.right": False,
            "axes.grid": True,
            "axes.axisbelow": True,
            "grid.color": "#EAECEF",
            "grid.linewidth": 0.7,
            "axes.prop_cycle": cycler(color=[accent_hex, secondary_hex, muted_hex, "#D97706", "#0F766E"]),
            "figure.facecolor": "none",
            "axes.facecolor": "none",
            "savefig.transparent": True,
        }
    )


def render_formula_png(
    latex_expr: str,
    out_path: str | Path,
    color: str = "#171A1C",
    fontsize: int = 22,
    dpi: int = 300,
) -> Path:
    """Render a transparent high-DPI mathtext PNG via matplotlib.

    Pass latex_expr without outer '$' signs (or wrapped in '$...$').
    """
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt

    expr = latex_expr.strip()
    if not (expr.startswith("$") and expr.endswith("$")):
        expr = f"${expr}$"

    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)

    fig = None
    fig2 = None
    try:
        fig = plt.figure(figsize=(0.01, 0.01), dpi=dpi)
        fig.patch.set_alpha(0.0)
        text = fig.text(0, 0, expr, fontsize=fontsize, color=color)
        fig.canvas.draw()
        bbox = text.get_window_extent(renderer=fig.canvas.get_renderer())
        width_in = max(bbox.width / fig.dpi, 0.2) * 1.08
        height_in = max(bbox.height / fig.dpi, 0.2) * 1.25
        plt.close(fig)
        fig = None

        fig2 = plt.figure(figsize=(width_in, height_in), dpi=dpi)
        fig2.patch.set_alpha(0.0)
        fig2.text(0.5, 0.5, expr, fontsize=fontsize, color=color, ha="center", va="center")
        fig2.savefig(out, transparent=True, dpi=dpi, bbox_inches="tight", pad_inches=0.04)
        return out
    except Exception as exc:
        raise RuntimeError(f"Formula rendering failed for {latex_expr!r}. Use a supported matplotlib mathtext expression or insert a pre-rendered formula image.") from exc
    finally:
        if fig is not None:
            plt.close(fig)
        if fig2 is not None:
            plt.close(fig2)


def audit_and_save_fig(
    fig,
    out_path: str | Path,
    allow_broken_axis: bool = False,
    is_bar: Optional[bool] = None,
    meta: Optional[dict] = None,
) -> list[str]:
    """Audit a matplotlib figure, save it, and write optional chart metadata."""
    warnings_found: list[str] = []
    axes = list(getattr(fig, "axes", []))
    for ax in axes:
        containers = list(getattr(ax, "containers", []))
        bar_containers = [container for container in containers if container.__class__.__name__ == "BarContainer"]
        if is_bar is True:
            bar_containers = containers
        elif is_bar is False:
            bar_containers = []
        if bar_containers and not allow_broken_axis and ax.get_xscale() != "log" and ax.get_yscale() != "log":
            horizontal = any(getattr(container, "orientation", None) == "horizontal" for container in bar_containers)
            lower, upper = ax.get_xlim() if horizontal else ax.get_ylim()
            if lower > 0 or upper < 0:
                warnings_found.append("[P1 CHART_ZERO_BASELINE] Bar chart axis does not include zero.")
    try:
        fig.canvas.draw()
        renderer = fig.canvas.get_renderer()
        width, height = fig.canvas.get_width_height()
        texts = [text for ax in axes for text in [ax.title, ax.xaxis.label, ax.yaxis.label, *ax.get_xticklabels(), *ax.get_yticklabels(), *ax.texts] if text.get_visible() and text.get_text().strip()]
        for ax in axes:
            legend = ax.get_legend()
            if legend:
                texts.extend(text for text in legend.get_texts() if text.get_visible() and text.get_text().strip())
        if getattr(fig, "_suptitle", None) is not None:
            texts.append(fig._suptitle)
        for index, first in enumerate(texts):
            first_box = first.get_window_extent(renderer=renderer)
            if first_box.x0 < 0 or first_box.y0 < 0 or first_box.x1 > width or first_box.y1 > height:
                warnings_found.append("[P1 CHART_TEXT_OUT_OF_BOUNDS] Chart text exceeds the canvas.")
            for second in texts[index + 1:]:
                second_box = second.get_window_extent(renderer=renderer)
                overlap = max(0, min(first_box.x1, second_box.x1) - max(first_box.x0, second_box.x0)) * max(0, min(first_box.y1, second_box.y1) - max(first_box.y0, second_box.y0))
                smaller = max(1.0, min(first_box.width * first_box.height, second_box.width * second_box.height))
                if overlap / smaller > 0.10:
                    warnings_found.append("[P1 CHART_TEXT_COLLISION] Chart text boxes overlap.")
    except Exception as exc:
        warnings_found.append(f"[P1 CHART_AUDIT_ERROR] {exc}")
    from matplotlib import font_manager
    for text in texts:
        if any("\u4e00" <= char <= "\u9fff" for char in text.get_text()):
            try:
                resolved = font_manager.findfont(text.get_fontproperties(), fallback_to_default=False)
            except Exception:
                resolved = "DejaVuSans.ttf"
            if "dejavu" in Path(resolved).name.lower():
                warnings_found.append("[P1 CJK_FONT_FALLBACK] Chinese chart text resolved to DejaVu Sans.")
                break
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(out, transparent=True, dpi=fig.dpi if hasattr(fig, "dpi") else 300, bbox_inches="tight")
    metadata = meta or {}
    if metadata:
        meta_dir = out.parent if out.parent.name == "charts" and out.parent.parent.name == "intermediate" else out.parent.parent / "intermediate" / "charts"
        meta_path = meta_dir / f"{out.stem}.meta.json"
        meta_path.parent.mkdir(parents=True, exist_ok=True)
        meta_path.write_text(json.dumps(metadata, ensure_ascii=False, indent=2), encoding="utf-8")
    for warning in warnings_found:
        warnings.warn(warning, RuntimeWarning, stacklevel=2)
    return warnings_found
