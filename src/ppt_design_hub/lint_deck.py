#!/usr/bin/env python3
"""Deterministic P0/P1 linter for PPTX and HTML slide decks.

Exits with code 1 if ANY P0 blocking defect is detected, 0 if PASS.
Run before visual PNG inspection so objective rules (font size, shadows,
raw underscores, Unicode sub/sup tofu risk, Linux-only CJK fonts,
placeholders/template leaks, contrast, collisions, badge/box overflow,
page-number totals, title alignment drift, bullet consistency, bounds)
cannot be glossed over.
"""

from __future__ import annotations

import argparse
import copy
import hashlib
import io
import json
import math
import re
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

from lxml import etree

BODY_PT_FLOOR = 13.5
TABLE_PT_FLOOR = 12.0
CAPTION_PT_FLOOR = 12.0
CAPTION_MAX_CHARS = 55
CAPTION_MAX_LINES = 2
FOOTER_MAX_CHARS = 80
TOP_MARGIN_RATIO = 0.12     # top 12% strip (page numbers / tiny section tags)
FOOTER_ZONE_RATIO = 0.88    # bottom 12% strip (footer / page numbers)
OOB_TOLERANCE_IN = 0.08
MIN_CONTRAST_RATIO = 2.5    # catches severe dark-on-dark / light-on-light failures

HTML_BODY_PX_720 = 18.0
HTML_BODY_PX_1080 = 24.0    # yu-apple 1920x1080 logical canvas (deck-dna.md: 24-32 px body)

PLACEHOLDER_PATTERNS = [
    re.compile(r"\bTODO\b", re.IGNORECASE),
    re.compile(r"\bTBD\b", re.IGNORECASE),
    re.compile(r"\[Insert\b", re.IGNORECASE),
    re.compile(r"\bLorem ipsum\b", re.IGNORECASE),
    re.compile(r"\bXXX\b"),
    re.compile(r"GENERAL PRESENTATION TEMPLATE", re.IGNORECASE),
    re.compile(r"在新标签页中打开"),
    re.compile(r"点击此处添加"),
    re.compile(r"点击添加(?:标题|文本|内容)"),
    re.compile(r"点击输入"),
    re.compile(r"加入(?:你的)?文字(?:描述)?"),
    re.compile(r"在此录入"),
    re.compile(r"这里输入"),
    re.compile(r"\b202X\b"),
    re.compile(r"\bPART\s+FORE\b", re.IGNORECASE),
]

# Full identifier tokens containing underscore(s), so we can separate ML/code snake_case
# (e.g. val_p_mean, atomic_radius_min, load_dataset) from raw math/chemical subscripts
# (e.g. q_V, tau_w, v_max, TiₓSiᵧN_H).
UNDERSCORE_TOKEN_RE = re.compile(r"[A-Za-z\u0370-\u03FF0-9\u2070-\u209F]+(?:_[A-Za-z\u0370-\u03FF0-9]+)+")
MATH_SUB_RE = re.compile(r"^[A-Za-z\u0370-\u03FF]{1,3}_[A-Za-z\u0370-\u03FF0-9]{1,3}$")
CHEM_SUB_RE = re.compile(r"[\u2070-\u209F][A-Za-z]+_[HL0-9A-Za-z]{1,2}$")
CODE_SUFFIXES = (
    "_mean", "_min", "_max", "_std", "_dev", "_range", "_count", "_score",
    "_dataset", "_gap", "_id", "_no", "_key", "_rf", "_gb", "_elements",
)
URL_RE = re.compile(r"https?://\S+")
PAGE_NUM_RE = re.compile(r"^\s*(\d{1,3})\s*(?:/\s*(\d{1,3}))?\s*$")

# Raw Unicode superscript/subscript block (U+2070-U+209F: ⁰⁴⁻⁹⁺⁻₀₋₉ₓₙ etc.)
# Windows Microsoft YaHei / SimSun lack these glyphs and render tofu boxes (□□) in PowerPoint.
UNICODE_SUBSUP_RE = re.compile(r"[\u00B2\u00B3\u00B9\u2070-\u209F]")
# Decorative spaced middle-dot separators ("A · B") or leading dot bullets ("· item"); ignores unit dots like "mS·cm"
DECORATIVE_DOT_RE = re.compile(r"(?:\s·\s|^\s*·\s+)", re.MULTILINE)

# Deterministic AI-prose & rhetorical-question title checks (P1 warnings so legitimate academic exceptions never deadlock)
QUESTION_TITLE_RE = re.compile(r"(?:[？?]\s*$|(?:^|[：:，,—\-]\s*)(?:为何|为什么|如何|怎么))")
AI_PROSE_PATTERNS: List[Tuple[str, re.Pattern[str]]] = [
    ("contrast-cliche", re.compile(r"不是[^，。；;]{1,25}[，,]?而是|不仅是[^，。；;]{1,25}[，,]?更是|只是起点[；;，,][^。；;]{1,25}才是")),
    ("from-to-slogan", re.compile(r"从[“\"「][^”\"」]{1,16}[”\"」]\s*到\s*[“\"「][^”\"」]{1,16}[”\"」]")),
    ("ai-metaphor", re.compile(r"(?:补[上齐]|最后)?一块拼图|课程收束|底层逻辑|闭环赋能|全链路|核心抓手")),
    ("translationese", re.compile(r"为[^，。；;]{2,24}提供[^，。；;]{0,12}(?:支持|支撑|保障|思路)")),
]
DEFENSIVE_HEDGE_RE = re.compile(
    r"(?:读图边界|结论边界|不能单独证明|不能据此|不外推为|≠[^。；;]{0,16}绝对证明|不等于[^。；;]{0,12}(?:实测|室温平衡)|遗憾的是|仍有明显不足|存在一定局限|效果有限)"
)

# Linux-only CJK fonts not pre-installed on Windows PowerPoint (cause fallback + tofu/metric drift)
NON_WINDOWS_FONTS = (
    "noto sans cjk",
    "noto serif cjk",
    "wenquanyi",
    "ar pl ",
    "droid sans fallback",
    "source han sans",
    "source han serif",
)

TOOL_VERSION = "1.1.0"
SUPPORTED_PROFILES = ("academic", "business", "en", "relaxed", "yu-apple", "ppt-master")
P0_RULES = {
    "OUT_OF_BOUNDS", "DEFAULT_SHADOW", "PLACEHOLDER", "RAW_UNDERSCORE", "UNICODE_SUBSUP",
    "NON_WINDOWS_FONT", "TINY_FONT", "LOW_CONTRAST", "TEXT_COLLISION", "SPEAKER_NOTES",
    "PAGE_NUM_MISMATCH", "FOOTER_STUFFING", "BADGE_ORPHAN_WRAP", "IMAGE_DISTORTION",
    "PLAN_PARSE_ERROR", "PDF_DEPENDENCY", "PDF_BLANK_PAGE", "PDF_ASPECT_RATIO",
}


def _strip_urls(text: str) -> str:
    return URL_RE.sub("", text)


def _load_toml_config(path: Optional[Path]) -> Dict[str, Any]:
    if path is None:
        return {}
    try:
        try:
            import tomllib
        except ModuleNotFoundError:
            import tomli as tomllib  # type: ignore
        with path.open("rb") as handle:
            return tomllib.load(handle)
    except Exception as exc:
        raise ValueError(f"CONFIG_PARSE_ERROR: {exc}") from exc


def _parse_ignore_rules(raw: Optional[str], config: Dict[str, Any]) -> Set[str]:
    values: List[str] = []
    if raw:
        values.extend(raw.split(","))
    configured = config.get("ignore", [])
    if isinstance(configured, str):
        values.extend(configured.split(","))
    elif isinstance(configured, list):
        values.extend(str(value) for value in configured)
    rules = {value.strip().upper().removeprefix("P0 ").removeprefix("P1 ") for value in values if value.strip()}
    forbidden = sorted(rule for rule in rules if rule in P0_RULES)
    if forbidden:
        raise ValueError(f"P0 rules cannot be ignored: {', '.join(forbidden)}")
    return rules


def _issue_record(item: str) -> Dict[str, Any]:
    match = re.match(r"\[(P[01])\s+([^\]]+)\]\s*(.*)", item)
    severity = match.group(1) if match else "P1"
    rule = match.group(2) if match else "UNKNOWN"
    message = match.group(3) if match else item
    slide_match = re.search(r"\b(?:Slide|Page)\s+(\d+)", message, re.IGNORECASE)
    shape_match = re.search(r"shape ['\"]([^'\"]+)['\"]", message)
    return {
        "severity": severity,
        "rule": rule,
        "slide": int(slide_match.group(1)) if slide_match else None,
        "shape_name": shape_match.group(1) if shape_match else None,
        "shape_id": None,
        "message": message,
        "suggested_action": message.split(". ", 1)[1] if ". " in message else "Review the reported object.",
    }


def _filter_issues(items: List[str], ignored: Set[str]) -> List[str]:
    filtered = []
    for item in items:
        record = _issue_record(item)
        if record["severity"] == "P0" or record["rule"].upper() not in ignored:
            filtered.append(item)
    return filtered


def _find_placeholders(text: str) -> List[str]:
    hits = []
    for pat in PLACEHOLDER_PATTERNS:
        m = pat.search(text)
        if m:
            hits.append(m.group(0))
    return hits


def _find_raw_underscores(text: str) -> List[str]:
    cleaned = _strip_urls(text)
    hits = []
    for m in UNDERSCORE_TOKEN_RE.finditer(cleaned):
        token = m.group(0)
        low = token.lower()
        # Skip multi-segment snake_case code/ML feature names (e.g. val_p_mean, matbench_expt_gap)
        prefix = token.split("_", 1)[0]
        if token.count("_") >= 2 or (len(prefix) >= 2 and low.endswith(CODE_SUFFIXES)):
            continue
        if MATH_SUB_RE.match(token) or CHEM_SUB_RE.search(token):
            hits.append(token)
    return hits


def _find_unicode_subsup(text: str) -> List[str]:
    chars = sorted(set(UNICODE_SUBSUP_RE.findall(text)))
    return chars


def _is_non_windows_font(font_name: Optional[str]) -> bool:
    if not font_name:
        return False
    low = font_name.strip().lower()
    return any(bad in low for bad in NON_WINDOWS_FONTS)


def _effective_pt(run, paragraph) -> Optional[float]:
    if run.font.size is not None:
        return run.font.size.pt
    if paragraph.font.size is not None:
        return paragraph.font.size.pt
    # python-pptx does not expose inherited OOXML defaults consistently. Read
    # the run/paragraph XML as a final fallback so master-level typography is
    # still checked deterministically.
    try:
        from pptx.oxml.ns import qn

        def _size(el) -> Optional[float]:
            if el is None:
                return None
            raw = el.get("sz")
            if raw and raw.isdigit():
                return int(raw) / 100.0
            return None

        r_pr = run._r.find(qn("a:rPr"))
        pt = _size(r_pr)
        if pt is not None:
            return pt
        # <a:fld> is a peer of <a:r> under <a:p>, so it is not necessarily
        # represented by run._r.getparent(). Inspect field-local rPr/pPr too.
        parent = run._r.getparent()
        field_nodes = []
        if parent is not None and parent.tag == qn("a:fld"):
            field_nodes.append(parent)
        field_nodes.extend(paragraph._p.findall(qn("a:fld")))
        for field in field_nodes:
            pt = _size(field.find(qn("a:rPr")))
            if pt is not None:
                return pt
            field_ppr = field.find(qn("a:pPr"))
            if field_ppr is not None:
                pt = _size(field_ppr.find(qn("a:defRPr")))
                if pt is not None:
                    return pt
        p_pr = paragraph._p.find(qn("a:pPr"))
        if p_pr is not None:
            pt = _size(p_pr.find(qn("a:defRPr")))
        if pt is not None:
            return pt
    except Exception:
        pass
    return None


def _effective_font_names(run, paragraph) -> List[str]:
    """Return all explicit typeface names (Latin, East Asian <a:ea>, Complex <a:cs>)."""
    from pptx.oxml.ns import qn

    names: List[str] = []
    for owner in (run.font, paragraph.font):
        if owner.name:
            names.append(owner.name)
    for xml_el in (run._r,):
        rPr = xml_el.find(qn("a:rPr"))
        if rPr is None:
            continue
        for tag in ("a:latin", "a:ea", "a:cs"):
            el = rPr.find(qn(tag))
            if el is not None:
                tf = el.get("typeface")
                if tf and not tf.startswith("+"):
                    names.append(tf)
    pPr = paragraph._p.find(qn("a:pPr"))
    if pPr is not None:
        defRPr = pPr.find(qn("a:defRPr"))
        if defRPr is not None:
            for tag in ("a:latin", "a:ea", "a:cs"):
                el = defRPr.find(qn(tag))
                if el is not None:
                    tf = el.get("typeface")
                    if tf and not tf.startswith("+"):
                        names.append(tf)
    # Deduplicate while preserving order
    return list(dict.fromkeys(names))


def _is_short_caption(full_text: str, para_count: int) -> bool:
    lines = [ln for ln in full_text.splitlines() if ln.strip()]
    return len(full_text) <= CAPTION_MAX_CHARS and len(lines) <= CAPTION_MAX_LINES and para_count <= CAPTION_MAX_LINES


def _rel_luminance(rgb: Tuple[int, int, int]) -> float:
    def ch(c: int) -> float:
        s = c / 255.0
        return s / 12.92 if s <= 0.03928 else ((s + 0.055) / 1.055) ** 2.4
    r, g, b = rgb
    return 0.2126 * ch(r) + 0.7152 * ch(g) + 0.0722 * ch(b)


def _contrast_ratio(rgb1: Tuple[int, int, int], rgb2: Tuple[int, int, int]) -> float:
    l1, l2 = _rel_luminance(rgb1), _rel_luminance(rgb2)
    hi, lo = max(l1, l2), min(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


def _get_solid_rgb(fill) -> Optional[Tuple[int, int, int]]:
    try:
        from pptx.enum.dml import MSO_FILL
        if fill.type == MSO_FILL.SOLID and fill.fore_color and fill.fore_color.rgb:
            c = fill.fore_color.rgb
            return (c[0], c[1], c[2])
    except Exception:
        pass
    return None


def _get_slide_bg_rgb(slide, slide_w: float = 0.0, slide_h: float = 0.0) -> Optional[Tuple[int, int, int]]:
    try:
        bg = _get_solid_rgb(slide.background.fill)
        if bg is not None:
            return bg
    except Exception:
        pass
    # Fallback: detect a full-bleed background rectangle covering >= 90% of the slide
    if slide_w > 0 and slide_h > 0:
        slide_area = slide_w * slide_h
        for shape in slide.shapes:
            try:
                if shape.has_text_frame and shape.text_frame.text.strip():
                    continue
                if shape.has_table:
                    continue
                if all(v is not None for v in (shape.left, shape.top, shape.width, shape.height)):
                    area = shape.width.inches * shape.height.inches
                    if area >= slide_area * 0.90:
                        fg = _get_solid_rgb(shape.fill)
                        if fg is not None:
                            return fg
            except Exception:
                continue
    return None


def _estimate_text_metrics(shape, default_pt: float = 14.0) -> Tuple[float, float, bool]:
    """Return (est_max_line_width_in, est_total_height_in, badge_wrap)."""
    if not shape.has_text_frame or shape.width is None:
        return 0.0, 0.0, False
    tf = shape.text_frame
    margin_lr = ((tf.margin_left or 0) + (tf.margin_right or 0)) / 914400.0
    margin_tb = ((tf.margin_top or 0) + (tf.margin_bottom or 0)) / 914400.0
    avail_w = max(shape.width.inches - margin_lr, 0.12)

    total_h = margin_tb
    max_line_w = 0.0
    badge_wrap = False
    full_text = tf.text.strip()

    for p in tf.paragraphs:
        txt = p.text.strip()
        if not txt:
            continue
        pts = [r.font.size.pt for r in p.runs if r.text.strip() and r.font.size is not None]
        pt = max(pts) if pts else (p.font.size.pt if p.font.size is not None else default_pt)
        cjk = sum(1 for c in txt if "\u4e00" <= c <= "\u9fff" or "\u3000" <= c <= "\u303f")
        other = len(txt) - cjk
        est_w = (cjk * 1.02 + other * 0.58) * (pt / 72.0)
        max_line_w = max(max_line_w, min(est_w, avail_w) + margin_lr)
        lines = max(1, math.ceil(est_w / avail_w))
        if len(full_text) <= 8 and lines >= 2 and avail_w < 1.05:
            badge_wrap = True
        total_h += lines * (pt / 72.0) * 1.28

    return max_line_w, total_h, badge_wrap


def _box_overlap_area(a: Tuple[float, float, float, float], b: Tuple[float, float, float, float]) -> float:
    x1 = max(a[0], b[0])
    y1 = max(a[1], b[1])
    x2 = min(a[2], b[2])
    y2 = min(a[3], b[3])
    if x2 <= x1 or y2 <= y1:
        return 0.0
    return (x2 - x1) * (y2 - y1)


def _rotation_is_protective(raw: Optional[str]) -> bool:
    """Return whether an OOXML rotation needs collision protection."""
    try:
        degrees = (int(raw or "0") / 60000.0) % 360.0
    except (TypeError, ValueError):
        return False
    return min(abs(degrees), abs(degrees - 360.0), abs(degrees - 180.0)) > 2.0


def _group_transform(shape, x_origin: float, y_origin: float, x_scale: float, y_scale: float):
    """Compose a group's off/ext/chOff/chExt affine transform in inches."""
    from pptx.oxml.ns import qn

    try:
        xfrm = shape._element.find(qn("p:grpSpPr"))
        xfrm = xfrm.find(qn("a:xfrm")) if xfrm is not None else None
        if xfrm is None:
            return x_origin, y_origin, x_scale, y_scale, False
        off = xfrm.find(qn("a:off"))
        ch_off = xfrm.find(qn("a:chOff"))
        ext = xfrm.find(qn("a:ext"))
        ch_ext = xfrm.find(qn("a:chExt"))
        if any(el is None for el in (off, ch_off, ext, ch_ext)):
            return x_origin, y_origin, x_scale, y_scale, _rotation_is_protective(xfrm.get("rot"))
        off_x = int(off.get("x", "0")) / 914400.0
        off_y = int(off.get("y", "0")) / 914400.0
        child_x = int(ch_off.get("x", "0")) / 914400.0
        child_y = int(ch_off.get("y", "0")) / 914400.0
        ext_x = int(ext.get("cx", "0"))
        ext_y = int(ext.get("cy", "0"))
        child_ext_x = int(ch_ext.get("cx", "0"))
        child_ext_y = int(ch_ext.get("cy", "0"))
        sx = ext_x / child_ext_x if child_ext_x and ext_x else 1.0
        sy = ext_y / child_ext_y if child_ext_y and ext_y else 1.0
        return (
            x_origin + (off_x - child_x * sx) * x_scale,
            y_origin + (off_y - child_y * sy) * y_scale,
            x_scale * sx,
            y_scale * sy,
            _rotation_is_protective(xfrm.get("rot")),
        )
    except (TypeError, ValueError, ZeroDivisionError):
        return x_origin, y_origin, x_scale, y_scale, False


def _shape_box(shape, x_origin: float, y_origin: float, x_scale: float, y_scale: float):
    has_coords = all(v is not None for v in (shape.left, shape.top, shape.width, shape.height))
    if not has_coords:
        return False, (0.0, 0.0, 0.0, 0.0)
    left = x_origin + shape.left.inches * x_scale
    top = y_origin + shape.top.inches * y_scale
    right = left + shape.width.inches * x_scale
    bottom = top + shape.height.inches * y_scale
    return True, (left, top, right, bottom)


def _is_omath_run(run) -> bool:
    try:
        from pptx.oxml.ns import qn

        return any(parent.tag == qn("m:oMath") for parent in run._r.iterancestors())
    except Exception:
        return False


def _solid_fill_info(fill):
    """Return (kind, RGB) where kind is opaque, translucent, or unknown."""
    from pptx.enum.dml import MSO_FILL
    from pptx.oxml.ns import qn

    try:
        if fill.type != MSO_FILL.SOLID:
            return "unknown", None
        rgb = _get_solid_rgb(fill)
        if rgb is None:
            return "unknown", None
        solid = fill._xPr.find(qn("a:solidFill"))
        color = next(iter(solid), None) if solid is not None else None
        alpha_el = color.find(qn("a:alpha")) if color is not None else None
        alpha = int(alpha_el.get("val", "100000")) if alpha_el is not None else 100000
        return ("translucent" if alpha < 85000 else "opaque"), rgb
    except Exception:
        return "unknown", None


def _image_is_vector(shape) -> bool:
    try:
        ext = str(getattr(shape.image, "ext", "")).lower()
        blob = shape.image.blob
        svg_probe = blob.lstrip(b"\xef\xbb\xbf \t\r\n")[:16].lower()
        is_emf = len(blob) >= 44 and blob[40:44] == b" EMF"
        return ext in {"svg", "emf", "wmf"} or svg_probe.startswith((b"<?xml", b"<svg")) or is_emf or blob.startswith(b"\xd7\xcd\xc6\x9a")
    except Exception:
        return False


def _lint_picture(shape, idx: int, box, p0: List[str], p1: List[str]) -> None:
    """Check raster image geometry and effective DPI with crop awareness."""
    if _image_is_vector(shape):
        return
    try:
        from PIL import Image, ImageOps

        with Image.open(io.BytesIO(shape.image.blob)) as opened:
            image = ImageOps.exif_transpose(opened).copy()
        px_w, px_h = image.size
        left = float(getattr(shape, "crop_left", 0.0) or 0.0)
        right = float(getattr(shape, "crop_right", 0.0) or 0.0)
        top = float(getattr(shape, "crop_top", 0.0) or 0.0)
        bottom = float(getattr(shape, "crop_bottom", 0.0) or 0.0)
        vis_w = 1.0 - left - right
        vis_h = 1.0 - top - bottom
        if vis_w <= 0 or vis_h <= 0 or px_w <= 0 or px_h <= 0:
            return
        l, t, r, b = box
        box_w = r - l
        box_h = b - t
        if box_w <= 0 or box_h <= 0:
            return
        source_ratio = (px_w * vis_w) / (px_h * vis_h)
        placed_ratio = box_w / box_h
        deviation = abs(source_ratio / placed_ratio - 1.0)
        if deviation > 0.10:
            p0.append(f"[P0 IMAGE_DISTORTION] Slide {idx}: picture '{shape.name}' aspect deviation {deviation:.1%} after crop.")
        elif deviation >= 0.05:
            p1.append(f"[P1 IMAGE_DISTORTION] Slide {idx}: picture '{shape.name}' aspect deviation {deviation:.1%} after crop.")
        dpi = min((px_w * vis_w) / box_w, (px_h * vis_h) / box_h) if box_w and box_h else 0
        if dpi < 120:
            p1.append(f"[P1 LOW_RES_IMAGE] Slide {idx}: picture '{shape.name}' effective DPI {dpi:.1f} < 120.")
    except Exception:
        # Unsupported or malformed image streams must not crash the linter.
        return


def _lint_shape(
    shape,
    idx: int,
    total_slides: int,
    slide_w: float,
    slide_h: float,
    slide_bg_rgb: Optional[Tuple[int, int, int]],
    p0: List[str],
    p1: List[str],
    text_boxes: List[
        Tuple[
            str,
            str,
            Tuple[float, float, float, float],
            Tuple[float, float, float, float],
            Tuple[float, float, float, float],
            bool,
        ]
    ],
    logo_boxes: List[Tuple[str, Tuple[float, float, float, float]]],
    title_y_candidates: List[float],
    bad_fonts_seen: Set[str],
    background_candidates: Optional[List[Tuple[int, Tuple[float, float, float, float], str, Optional[Tuple[int, int, int]]]]] = None,
    order_counter: Optional[List[int]] = None,
    x_origin: float = 0.0,
    y_origin: float = 0.0,
    x_scale: float = 1.0,
    y_scale: float = 1.0,
    rotation_protected: bool = False,
) -> None:
    from pptx.enum.dml import MSO_FILL
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    from pptx.oxml.ns import qn

    # Recurse into grouped shapes and compose the full affine transform. Group
    # rotations protect all descendants from AABB collision heuristics.
    if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
        child_x_origin, child_y_origin, child_x_scale, child_y_scale, group_rotated = _group_transform(
            shape, x_origin, y_origin, x_scale, y_scale
        )
        child_rotated = rotation_protected or group_rotated
        for child in shape.shapes:
            _lint_shape(
                child, idx, total_slides, slide_w, slide_h, slide_bg_rgb,
                p0, p1, text_boxes, logo_boxes, title_y_candidates, bad_fonts_seen,
                background_candidates, order_counter,
                x_origin=child_x_origin, y_origin=child_y_origin,
                x_scale=child_x_scale, y_scale=child_y_scale,
                rotation_protected=child_rotated,
            )
        return

    has_coords, (l_in, t_in, r_in, b_in) = _shape_box(shape, x_origin, y_origin, x_scale, y_scale)
    sp = shape._element
    shape_rotation_protected = rotation_protected
    try:
        shape_xfrm = sp.find(qn("p:spPr"))
        shape_xfrm = shape_xfrm.find(qn("a:xfrm")) if shape_xfrm is not None else None
        shape_rotation_protected = shape_rotation_protected or _rotation_is_protective(
            shape_xfrm.get("rot") if shape_xfrm is not None else None
        )
    except Exception:
        pass
    rotation_protected = shape_rotation_protected
    if order_counter is not None:
        order_counter[0] += 1
        current_order = order_counter[0]
    else:
        current_order = 0

    has_visible_text = shape.has_text_frame and bool(shape.text_frame.text.strip())
    is_content_shape = has_visible_text or shape.has_table or bool(getattr(shape, "has_chart", False))

    # Track top-right logo pictures for header collision checks
    if has_coords and shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
        if t_in < slide_h * 0.18 and l_in > slide_w * 0.65:
            logo_boxes.append((shape.name, (l_in, t_in, r_in, b_in)))
        _lint_picture(shape, idx, (l_in, t_in, r_in, b_in), p0, p1)

    # 1. Out-of-bounds check (only for content-bearing shapes; ignore decorative edge-bleed shapes)
    if has_coords and is_content_shape:
        if (
            l_in < -OOB_TOLERANCE_IN
            or t_in < -OOB_TOLERANCE_IN
            or r_in > slide_w + OOB_TOLERANCE_IN
            or b_in > slide_h + OOB_TOLERANCE_IN
        ):
            p0.append(
                f"[P0 OUT_OF_BOUNDS] Slide {idx}: content shape '{shape.name}' extends outside canvas "
                f"({l_in:.2f}, {t_in:.2f})->({r_in:.2f}, {b_in:.2f}) vs ({slide_w:.2f}x{slide_h:.2f} in)."
            )

    # 2. Default theme shadow check on flat shapes
    style_el = sp.find(qn("p:style"))
    if style_el is not None:
        eff_ref = style_el.find(qn("a:effectRef"))
        if eff_ref is not None and eff_ref.get("idx", "0") not in ("0", ""):
            p0.append(
                f"[P0 DEFAULT_SHADOW] Slide {idx}: shape '{shape.name}' has "
                f"<a:effectRef idx=\"{eff_ref.get('idx')}\">. Call strip_shadow(shape)."
            )
    sp_pr = sp.find(qn("p:spPr"))
    if sp_pr is not None:
        effect_lst = sp_pr.find(qn("a:effectLst"))
        if effect_lst is not None:
            for shadow in effect_lst.findall(qn("a:outerShdw")):
                alpha_values = [int(a.get("val", "100000")) for a in shadow.iter(qn("a:alpha")) if a.get("val", "").isdigit()]
                if not alpha_values or min(alpha_values) > 15000:
                    p0.append(
                        f"[P0 DEFAULT_SHADOW] Slide {idx}: shape '{shape.name}' has an opaque explicit outer shadow. "
                        "Use strip_shadow(shape) or a soft shadow with alpha <= 15000."
                    )

    in_footer_zone = t_in >= slide_h * FOOTER_ZONE_RATIO
    in_top_margin = b_in <= slide_h * TOP_MARGIN_RATIO

    # 3. Tables
    if shape.has_table:
        for row in shape.table.rows:
            for cell in row.cells:
                if getattr(cell, "is_spanned", False):
                    continue
                text = cell.text.strip()
                if not text:
                    continue
                for ph in _find_placeholders(text):
                    p0.append(f"[P0 PLACEHOLDER] Slide {idx} table: found '{ph}' in '{text[:40]}'")
                for us in _find_raw_underscores(text):
                    p0.append(f"[P0 RAW_UNDERSCORE] Slide {idx} table: raw '{us}' in '{text[:40]}'")
                if re.search(r"\n[ \t]{2,}", cell.text):
                    p1.append(
                        f"[P1 TABLE_INDENT] Slide {idx} table: cell '{text[:30]}' has leading spaces after manual newline. Strip extra indent spaces."
                    )
                uni_ss = _find_unicode_subsup(text)
                if uni_ss:
                    p0.append(
                        f"[P0 UNICODE_SUBSUP] Slide {idx} table: raw Unicode sub/sup {''.join(uni_ss)} in '{text[:35]}'. "
                        "Use add_rich_runs('_{sub}'/'^{sup}') OOXML baseline so Windows PowerPoint never renders tofu boxes."
                    )
                for p in cell.text_frame.paragraphs:
                    for r in p.runs:
                        rt = r.text.strip()
                        if not rt:
                            continue
                        for fname in _effective_font_names(r, p):
                            if _is_non_windows_font(fname) and fname not in bad_fonts_seen:
                                bad_fonts_seen.add(fname)
                                p0.append(
                                    f"[P0 NON_WINDOWS_FONT] Slide {idx} table: Linux-only CJK font '{fname}' is not pre-installed on Windows PowerPoint. "
                                    "Use 'Microsoft YaHei' / 'DengXian' / 'SimHei' / 'Arial'."
                                )
                        pt = _effective_pt(r, p)
                        if pt is not None and pt < TABLE_PT_FLOOR:
                            p0.append(
                                f"[P0 TINY_FONT] Slide {idx} table: {pt:.1f} pt < {TABLE_PT_FLOOR} pt "
                                f"on '{rt[:35]}'. Split columns/slides; never shrink font."
                            )
        return

    # Native chart labels and axes are managed by Office and do not represent
    # ordinary text boxes for this linter's prose/typography rules.
    if bool(getattr(shape, "has_chart", False)):
        return

    # Office Math is rendered by PowerPoint's OMML engine. If a text shape is
    # made entirely of <m:oMath> runs, leave it to that engine instead of
    # applying ordinary prose, font, or underscore rules.
    if has_visible_text and sp.find(".//" + qn("m:oMath")) is not None:
        non_math = []
        for paragraph in shape.text_frame.paragraphs:
            for run in paragraph.runs:
                if not _is_omath_run(run):
                    non_math.append(run.text or "")
        if not "".join(non_math).strip():
            return

    # 4. Text frames
    if not has_visible_text:
        return

    full_text = shape.text_frame.text.strip()
    is_page_num = bool(PAGE_NUM_RE.match(full_text))

    # 4a. Check X / Y page-number total mismatch (only inside top/bottom margin zones)
    m_pg = PAGE_NUM_RE.match(full_text)
    if (in_footer_zone or in_top_margin) and m_pg and m_pg.group(2):
        claimed_total = int(m_pg.group(2))
        if claimed_total != total_slides:
            p0.append(
                f"[P0 PAGE_NUM_MISMATCH] Slide {idx}: page indicator '{full_text}' claims {claimed_total} slides, "
                f"actual deck has {total_slides} slides."
            )

    if in_footer_zone and len(full_text) > FOOTER_MAX_CHARS:
        p0.append(
            f"[P0 FOOTER_STUFFING] Slide {idx}: footer-zone shape '{shape.name}' holds {len(full_text)} chars "
            f"(max {FOOTER_MAX_CHARS}). Move content into body or split slide."
        )

    for ph in _find_placeholders(full_text):
        p0.append(f"[P0 PLACEHOLDER] Slide {idx}: found '{ph}' in '{full_text[:45]}'")

    for us in _find_raw_underscores(full_text):
        p0.append(
            f"[P0 RAW_UNDERSCORE] Slide {idx}: raw '{us}' in '{full_text[:45]}'. "
            "Use add_rich_runs('_{sub}') or render_formula_png()."
        )

    uni_ss = _find_unicode_subsup(full_text)
    if uni_ss:
        p0.append(
            f"[P0 UNICODE_SUBSUP] Slide {idx}: raw Unicode sub/sup {''.join(uni_ss)} in '{full_text[:40]}'. "
            "Use add_rich_runs('_{sub}'/'^{sup}') OOXML baseline so Windows PowerPoint never renders tofu boxes."
        )

    # Check mixed bullet styles (· vs • vs ➤) inside the same text box
    lead_markers = set()
    for p in shape.text_frame.paragraphs:
        st = p.text.lstrip()
        if st and st[0] in ("·", "•", "▪", "➤", "▸"):
            lead_markers.add(st[0])
    if len(lead_markers) >= 2:
        p1.append(
            f"[P1 BULLET_MIX] Slide {idx}: shape '{shape.name}' mixes bullet markers {sorted(lead_markers)}."
        )

    # Track likely content-slide title Y position (top 25%, >= 20 pt)
    max_pt = 0.0
    for p in shape.text_frame.paragraphs:
        for r in p.runs:
            pt = _effective_pt(r, p)
            if pt:
                max_pt = max(max_pt, pt)
    if has_coords and 0.1 < t_in < slide_h * 0.26 and max_pt >= 20.0 and len(full_text) <= 45:
        title_y_candidates.append(t_in)

    # Check rhetorical-question titles (cover & slide headings >= 20 pt in upper 60% of slide)
    one_line_title = re.sub(r"\s+", " ", full_text).strip()
    effective_t_in = t_in
    if (
        max_pt >= 20.0
        and effective_t_in < slide_h * 0.60
        and len(one_line_title) <= 45
        and not re.search(r"\b(Q\s*&\s*A|FAQ)\b", one_line_title, re.IGNORECASE)
        and QUESTION_TITLE_RE.search(one_line_title)
    ):
        p1.append(
            f"[P1 QUESTION_TITLE] Slide {idx}: title '{one_line_title}' uses a rhetorical question hook. "
            "Prefer a crisp declarative statement or plain noun phrase; place real research questions inside body copy."
        )

    # Check classic AI-prose clichés / translation-ese in visible text (skip footers/sources)
    if not in_footer_zone:
        cleaned_prose = _strip_urls(full_text)
        for label, pat in AI_PROSE_PATTERNS:
            m_ai = pat.search(cleaned_prose)
            if m_ai:
                p1.append(
                    f"[P1 AI_PROSE_PATTERN] Slide {idx} ({label}): '{m_ai.group(0)}' sounds templated/AI-like. "
                    "Tighten with natural phrasing (humanizer-zh / stop-slop) while keeping technical facts intact."
                )

    # 4b. Contrast, font portability, and font-size check
    bg_rgb = None
    contrast_unverifiable = False
    try:
        if hasattr(shape, "fill"):
            fill_kind, fill_rgb = _solid_fill_info(shape.fill)
            fill_type = getattr(shape.fill, "type", None)
            if fill_kind == "opaque":
                bg_rgb = fill_rgb
            elif fill_kind == "translucent":
                contrast_unverifiable = True
            elif fill_type not in (None, MSO_FILL.BACKGROUND):
                # A gradient, picture, pattern, or scheme color without a
                # static RGB must never be guessed as slide background.
                contrast_unverifiable = True
            else:
                # Resolve the topmost lower z-order candidate that covers at
                # least 80% of this text box. A translucent or non-static
                # surface is reported as P1 instead of guessing its blend.
                box = (l_in, t_in, r_in, b_in)
                box_area = max((r_in - l_in) * (b_in - t_in), 0.0)
                if background_candidates and box_area:
                    for cand_order, cand_box, cand_kind, cand_rgb in reversed(background_candidates):
                        if cand_order >= current_order:
                            continue
                        overlap = _box_overlap_area(box, cand_box)
                        if overlap / box_area >= 0.80:
                            if cand_kind == "opaque":
                                bg_rgb = cand_rgb
                            else:
                                contrast_unverifiable = True
                            break
                if bg_rgb is None and not contrast_unverifiable:
                    bg_rgb = slide_bg_rgb
    except Exception:
        bg_rgb = slide_bg_rgb

    short_caption = _is_short_caption(full_text, len(shape.text_frame.paragraphs))
    min_allowed = CAPTION_PT_FLOOR if short_caption else BODY_PT_FLOOR
    exempt_margin_meta = (in_footer_zone and len(full_text) <= FOOTER_MAX_CHARS) or (
        in_top_margin and (is_page_num or len(full_text) <= 18)
    )

    if contrast_unverifiable:
        p1.append(
            f"[P1 CONTRAST_UNVERIFIABLE] Slide {idx}: shape '{shape.name}' sits on a translucent or non-static surface."
        )

    for p in shape.text_frame.paragraphs:
        if p.runs:
            washed_out_flagged = False
            contrast_failed = contrast_unverifiable
            for r in p.runs:
                rt = r.text.strip()
                if not rt:
                    continue
                for fname in _effective_font_names(r, p):
                    if _is_non_windows_font(fname) and fname not in bad_fonts_seen:
                        bad_fonts_seen.add(fname)
                        p0.append(
                            f"[P0 NON_WINDOWS_FONT] Slide {idx}: Linux-only CJK font '{fname}' is not pre-installed on Windows PowerPoint. "
                            "Use 'Microsoft YaHei' / 'DengXian' / 'SimHei' / 'Arial'."
                        )
                if (
                    not washed_out_flagged
                    and not exempt_margin_meta
                    and not short_caption
                    and len(full_text) >= 25
                    and not r.font.bold
                ):
                    try:
                        effective_bg = bg_rgb if bg_rgb is not None else slide_bg_rgb
                        surface_is_light = (effective_bg is None) or (_rel_luminance(effective_bg) > 0.72)
                        if surface_is_light and r.font.color and r.font.color.rgb:
                            fg = (r.font.color.rgb[0], r.font.color.rgb[1], r.font.color.rgb[2])
                            # Threshold 42 catches documented slate grays like #64748B (spread=39)
                            if min(fg) >= 82 and max(fg) <= 155 and (max(fg) - min(fg)) <= 42:
                                p1.append(
                                    f"[P1 WASHED_OUT_BODY] Slide {idx}: body text '{rt[:30]}' uses muted AI-gray RGB({fg[0]},{fg[1]},{fg[2]}). "
                                    "Use crisp primary dark ink (e.g. #1A222C-#2D3748) for body prose; reserve gray for footers/sources."
                                )
                                washed_out_flagged = True
                    except Exception:
                        pass
                if bg_rgb is not None and not contrast_failed:
                    try:
                        if r.font.color and r.font.color.rgb:
                            fg = (r.font.color.rgb[0], r.font.color.rgb[1], r.font.color.rgb[2])
                            ratio = _contrast_ratio(fg, bg_rgb)
                            if ratio < MIN_CONTRAST_RATIO:
                                p0.append(
                                    f"[P0 LOW_CONTRAST] Slide {idx}: shape '{shape.name}' text '{rt[:30]}' "
                                    f"has contrast {ratio:.2f}:1 (< {MIN_CONTRAST_RATIO}:1) against background."
                                )
                                contrast_failed = True
                    except Exception:
                        pass
                pt = _effective_pt(r, p)
                if pt is None or exempt_margin_meta:
                    continue
                if pt < min_allowed:
                    p0.append(
                        f"[P0 TINY_FONT] Slide {idx}: {pt:.1f} pt < {min_allowed} pt on '{rt[:40]}'. "
                        "Do NOT shrink font size! Tighten phrasing directly or split this slide."
                    )
        elif p.text.strip():
            # Always check NON_WINDOWS_FONT on paragraph defRPr even in margin meta
            p_fonts: List[str] = []
            if p.font.name:
                p_fonts.append(p.font.name)
            pPr = p._p.find(qn("a:pPr"))
            if pPr is not None:
                defRPr = pPr.find(qn("a:defRPr"))
                if defRPr is not None:
                    for tag in ("a:latin", "a:ea", "a:cs"):
                        el = defRPr.find(qn(tag))
                        if el is not None:
                            tf = el.get("typeface")
                            if tf and not tf.startswith("+"):
                                p_fonts.append(tf)
            for fname in dict.fromkeys(p_fonts):
                if _is_non_windows_font(fname) and fname not in bad_fonts_seen:
                    bad_fonts_seen.add(fname)
                    p0.append(
                        f"[P0 NON_WINDOWS_FONT] Slide {idx}: Linux-only CJK font '{fname}' is not pre-installed on Windows PowerPoint."
                    )
            if not exempt_margin_meta and p.font.size is not None:
                pt = p.font.size.pt
                if pt < min_allowed:
                    p0.append(
                        f"[P0 TINY_FONT] Slide {idx}: {pt:.1f} pt < {min_allowed} pt on '{p.text.strip()[:40]}'. "
                        "Do NOT shrink font size! Tighten phrasing directly or split this slide."
                    )

    # 4c. Narrow-box badge wrap (including top-margin 01/02 header badges) & vertical overflow check
    if has_coords:
        est_w, est_h, badge_wrap = _estimate_text_metrics(shape)
        box_width = max(r_in - l_in, 0.0)
        box_height = max(b_in - t_in, 0.0)
        if badge_wrap and not in_footer_zone:
            p0.append(
                f"[P0 BADGE_ORPHAN_WRAP] Slide {idx}: narrow badge/tag '{full_text}' in '{shape.name}' "
                f"(width={shape.width.inches:.2f} in) wraps awkwardly. Widen the badge or shorten label."
            )
        elif not exempt_margin_meta and box_height > 0.15 and est_h > box_height * 1.35 and len(full_text) > 12:
            p1.append(
                f"[P1 TEXT_OVERFLOW_RISK] Slide {idx}: '{shape.name}' ('{full_text[:28]}...') "
                f"estimated text height {est_h:.2f} in > box height {box_height:.2f} in."
            )

        area = box_width * box_height
        if not exempt_margin_meta and area < (slide_w * slide_h * 0.45):
            ink_box = (l_in, t_in, min(r_in, l_in + est_w), min(b_in, t_in + max(est_h, 0.3)))
            # Uncapped vertical ink box catches wrapped KPI/title text spilling into shapes below
            spill_box = (l_in, t_in, min(r_in, l_in + max(est_w, 0.3)), max(b_in, t_in + est_h))
            text_boxes.append((shape.name, full_text[:25], (l_in, t_in, r_in, b_in), ink_box, spill_box, rotation_protected))


def _collect_background_candidates(slide):
    """Flatten slide z-order into static surfaces for transparent text boxes."""
    from pptx.enum.dml import MSO_FILL
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    candidates = []
    counter = [0]

    def visit(shape, x_origin=0.0, y_origin=0.0, x_scale=1.0, y_scale=1.0):
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            nx, ny, nsx, nsy, _ = _group_transform(shape, x_origin, y_origin, x_scale, y_scale)
            for child in shape.shapes:
                visit(child, nx, ny, nsx, nsy)
            return
        counter[0] += 1
        has_coords, box = _shape_box(shape, x_origin, y_origin, x_scale, y_scale)
        if not has_coords:
            return
        kind, rgb = _solid_fill_info(shape.fill) if hasattr(shape, "fill") else ("unknown", None)
        if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
            kind, rgb = "unknown", None
        fill_type = getattr(shape.fill, "type", None) if hasattr(shape, "fill") else None
        if kind != "unknown" or shape.shape_type == MSO_SHAPE_TYPE.PICTURE or fill_type not in (None, MSO_FILL.BACKGROUND):
            candidates.append((counter[0], box, kind, rgb))

    for shape in slide.shapes:
        visit(shape)
    return candidates


PLAN_COLUMNS = ("slide", "role", "title", "layout_pattern", "visual_carrier")


def _parse_deck_plan(path: Path) -> Tuple[List[Dict[str, str]], List[str]]:
    table_lines: List[str] = []
    in_table = False
    for line in path.read_text(encoding="utf-8").splitlines():
        stripped = line.strip()
        if stripped.startswith("|"):
            table_lines.append(stripped)
            in_table = True
        elif in_table:
            break
    if len(table_lines) < 2:
        return [], ["[P0 PLAN_PARSE_ERROR] deck_plan.md must contain a Markdown table with five required columns."]
    header = [cell.strip().lower() for cell in table_lines[0].strip("|").split("|")]
    if tuple(header) != PLAN_COLUMNS:
        return [], [f"[P0 PLAN_PARSE_ERROR] Required columns are {', '.join(PLAN_COLUMNS)}."]
    if not all(re.fullmatch(r":?-{3,}:?", cell.strip()) for cell in table_lines[1].strip("|").split("|")):
        return [], ["[P0 PLAN_PARSE_ERROR] The second table row must be the Markdown separator row."]
    rows: List[Dict[str, str]] = []
    for line in table_lines[2:]:
        values = [cell.strip() for cell in line.strip("|").split("|")]
        if len(values) != len(PLAN_COLUMNS) or any(not value for value in values):
            return [], ["[P0 PLAN_PARSE_ERROR] Every plan row must provide all five columns."]
        rows.append(dict(zip(PLAN_COLUMNS, values)))
    return rows, []


def _plan_issues(path: Path, total_slides: int) -> List[str]:
    rows, errors = _parse_deck_plan(path)
    if errors:
        return errors
    issues: List[str] = []
    if len(rows) != total_slides:
        issues.append(f"[P1 PLAN_PAGE_COUNT] deck_plan.md contains {len(rows)} rows but the deck has {total_slides} slides.")
    previous_layout = None
    for row in rows:
        if row["role"].lower() == "cover":
            previous_layout = None
            if QUESTION_TITLE_RE.search(row["title"]):
                issues.append(f"[P1 PLAN_QUESTION_TITLE] Slide {row['slide']}: plan title '{row['title']}' is phrased as a question.")
            continue
        if previous_layout and row["layout_pattern"] == previous_layout and row["role"].lower() not in {"cover", "closing"}:
            issues.append(
                f"[P1 PLAN_LAYOUT_REPEAT] Slide {row['slide']}: adjacent content pages repeat layout_pattern '{row['layout_pattern']}'."
            )
        previous_layout = row["layout_pattern"]
        if QUESTION_TITLE_RE.search(row["title"]):
            issues.append(f"[P1 PLAN_QUESTION_TITLE] Slide {row['slide']}: plan title '{row['title']}' is phrased as a question.")
    return issues


def _wall_of_text_issues(texts: List[Tuple[Any, ...]], threshold: int = 140) -> List[str]:
    issues: List[str] = []
    for item in texts:
        slide, text = item[:2]
        width_pt = item[2] if len(item) > 2 else None
        font_pt = item[3] if len(item) > 3 else None
        paragraphs = [re.sub(r"\s+", "", paragraph) for paragraph in text.splitlines() if paragraph.strip()]
        for paragraph in paragraphs:
            estimated_lines = math.ceil(len(paragraph) * font_pt * 0.52 / width_pt) if width_pt and font_pt else 0
            if len(paragraph) > threshold or estimated_lines >= 4:
                issues.append(f"[P1 WALL_OF_TEXT] Slide {slide}:单段正文密度 {len(paragraph)} 字符，估算 {estimated_lines or '—'} 行，请拆分内容。")
                break
    return issues


def _citation_numbers(text: str) -> Set[int]:
    code_free = re.sub(r"```.*?```", "", text, flags=re.DOTALL)
    found: Set[int] = set()
    for match in re.finditer(r"\[([^\]]+)\]", code_free):
        token = match.group(1).strip()
        if re.search(r"^(图|表)\s*\d+$", token, re.IGNORECASE):
            continue
        if re.fullmatch(r"\d{3,}", token):
            continue
        if not re.fullmatch(r"\d+(?:\s*(?:,|[-–])\s*\d+)*", token):
            continue
        if "." in token or token.startswith("0"):
            continue
        for part in re.split(r"\s*,\s*", token):
            bounds = re.split(r"\s*[-–]\s*", part)
            if len(bounds) == 1:
                found.add(int(bounds[0]))
            elif len(bounds) == 2 and int(bounds[1]) - int(bounds[0]) <= 50:
                found.update(range(int(bounds[0]), int(bounds[1]) + 1))
    return found


def _citation_issues(slide_texts: List[Tuple[int, str]]) -> List[str]:
    reference_numbers: Set[int] = set()
    body_numbers: Set[int] = set()
    for _, text in slide_texts:
        if re.search(r"参考文献|references", text, re.IGNORECASE):
            reference_numbers.update(_citation_numbers(text))
        else:
            body_numbers.update(_citation_numbers(text))
    missing = sorted(body_numbers - reference_numbers) if reference_numbers else []
    return [f"[P1 CITATION_MISMATCH] Missing reference entries for citation numbers {missing}." for _ in [0] if missing]


def _chart_data_issues(slide_texts: List[Tuple[int, str]], meta_dir: Optional[Path]) -> List[str]:
    if meta_dir is None or not meta_dir.exists():
        return []
    issues: List[str] = []
    for meta_path in sorted(meta_dir.glob("*.meta.json")):
        try:
            data = json.loads(meta_path.read_text(encoding="utf-8"))
        except Exception:
            continue
        metric = data.get("metric") or data.get("name")
        expected = data.get("max", data.get("maximum", data.get("value")))
        if not isinstance(metric, str) or not isinstance(expected, (int, float)):
            continue
        for slide, text in slide_texts:
            if metric.lower() not in text.lower():
                continue
            numbers = [float(value) for value in re.findall(r"(?<![A-Za-z])[+-]?\d+(?:\.\d+)?", text)]
            if numbers and all(abs(number - float(expected)) > max(1.0, abs(float(expected)) * 0.05) for number in numbers):
                issues.append(f"[P1 CHART_DATA_CONFLICT] Slide {slide}: metric '{metric}' conflicts with chart metadata value {expected}.")
    return issues


def _html_slide_texts(content: str, include_tables: bool = True) -> List[Tuple[int, str]]:
    containers = []
    opening = re.compile(r"<(section|div)\b(?=[^>]*\bclass\s*=\s*(['\"])[^'\"]*\bslide\b[^'\"]*\2)[^>]*>", re.IGNORECASE)
    for match in opening.finditer(content):
        tag = match.group(1).lower()
        token_re = re.compile(rf"</?{tag}\b[^>]*>", re.IGNORECASE)
        depth = 1
        end = len(content)
        for token in token_re.finditer(content, match.end()):
            if token.group(0).startswith("</"):
                depth -= 1
                if depth == 0:
                    end = token.end()
                    break
            elif not token.group(0).endswith("/>"):
                depth += 1
        containers.append(content[match.start():end])
    if not containers:
        containers = [content]

    result = []
    for index, html in enumerate(containers, start=1):
        html = re.sub(r"<nav\b[^>]*>.*?</nav\s*>", " ", html, flags=re.IGNORECASE | re.DOTALL)
        html = re.sub(r"<(?:div|section|span)\b(?=[^>]*(?:data-deck-ui|class\s*=\s*['\"][^'\"]*(?:foot|page-number)))[^>]*>.*?</(?:div|section|span)\s*>", " ", html, flags=re.IGNORECASE | re.DOTALL)
        if not include_tables:
            html = re.sub(r"<table\b[^>]*>.*?</table\s*>", " ", html, flags=re.IGNORECASE | re.DOTALL)
        html = re.sub(r"<(script|style|svg)[^>]*>.*?</\1>", " ", html, flags=re.IGNORECASE | re.DOTALL)
        html = re.sub(r"</(?:p|div|li|h[1-6]|tr|section)\s*>", "\n", html, flags=re.IGNORECASE)
        visible = re.sub(r"<[^>]+>", " ", html)
        result.append((index, visible))
    return result


def _slide_texts(prs, include_tables: bool = True) -> List[Tuple[int, str]]:
    from pptx.oxml.ns import qn

    result = []
    for index, slide in enumerate(prs.slides, start=1):
        parts = []
        def collect(shapes, x_origin=0.0, y_origin=0.0, x_scale=1.0, y_scale=1.0):
            from pptx.enum.shapes import MSO_SHAPE_TYPE
            for shape in shapes:
                if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
                    nx, ny, nsx, nsy, _ = _group_transform(shape, x_origin, y_origin, x_scale, y_scale)
                    collect(shape.shapes, nx, ny, nsx, nsy)
                elif getattr(shape, "has_chart", False):
                    continue
                elif shape.has_table:
                    if include_tables:
                        parts.extend(cell.text for row in shape.table.rows for cell in row.cells)
                elif shape.has_text_frame and shape._element.find(".//" + qn("m:oMath")) is None:
                    text = shape.text_frame.text
                    _, box = _shape_box(shape, x_origin, y_origin, x_scale, y_scale)
                    in_header = box[3] <= prs.slide_height * TOP_MARGIN_RATIO and len(text) <= 18
                    in_footer = box[1] >= prs.slide_height * FOOTER_ZONE_RATIO and len(text) <= FOOTER_MAX_CHARS
                    if include_tables or not (in_header or in_footer or PAGE_NUM_RE.fullmatch(text)):
                        parts.append(text)
        collect(slide.shapes)
        result.append((index, "\n".join(parts)))
    return result


def _slide_wall_texts(prs) -> List[Tuple[int, str, float, float]]:
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    from pptx.oxml.ns import qn

    result = []
    for slide_number, slide in enumerate(prs.slides, start=1):
        def collect(shapes, x_origin=0.0, y_origin=0.0, x_scale=1.0, y_scale=1.0):
            for shape in shapes:
                if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
                    nx, ny, nsx, nsy, _ = _group_transform(shape, x_origin, y_origin, x_scale, y_scale)
                    collect(shape.shapes, nx, ny, nsx, nsy)
                    continue
                if shape.has_table or not shape.has_text_frame or shape._element.find(".//" + qn("m:oMath")) is not None:
                    continue
                _, box = _shape_box(shape, x_origin, y_origin, x_scale, y_scale)
                text = shape.text_frame.text
                in_header = box[3] <= prs.slide_height * TOP_MARGIN_RATIO and len(text) <= 18
                in_footer = box[1] >= prs.slide_height * FOOTER_ZONE_RATIO and len(text) <= FOOTER_MAX_CHARS
                if in_header or in_footer or PAGE_NUM_RE.fullmatch(text):
                    continue
                width_pt = max(1.0, shape.width.inches * x_scale * 72.0)
                for paragraph in shape.text_frame.paragraphs:
                    paragraph_text = paragraph.text
                    if not paragraph_text.strip():
                        continue
                    font_sizes = [run.font.size.pt for run in paragraph.runs if run.font.size is not None]
                    if paragraph.font.size is not None:
                        font_sizes.append(paragraph.font.size.pt)
                    font_pt = max(font_sizes, default=18.0)
                    result.append((slide_number, paragraph_text, width_pt, font_pt))
        collect(slide.shapes)
    return result


def _fix_unicode_in_paragraph(paragraph) -> bool:
    from pptx.oxml.ns import qn
    superscript = {
        "⁰": "0", "¹": "1", "²": "2", "³": "3", "⁴": "4", "⁵": "5", "⁶": "6", "⁷": "7", "⁸": "8", "⁹": "9",
        "⁺": "+", "⁻": "-", "⁼": "=", "⁽": "(", "⁾": ")", "ⁿ": "n", "ⁱ": "i",
    }
    subscript = {
        "₀": "0", "₁": "1", "₂": "2", "₃": "3", "₄": "4", "₅": "5", "₆": "6", "₇": "7", "₈": "8", "₉": "9",
        "₊": "+", "₋": "-", "₌": "=", "₍": "(", "₎": ")", "ₐ": "a", "ₑ": "e", "ₒ": "o", "ₓ": "x", "ₔ": "e",
        "ₕ": "h", "ₖ": "k", "ₗ": "l", "ₘ": "m", "ₙ": "n", "ₚ": "p", "ₛ": "s", "ₜ": "t",
    }
    mapping = {**superscript, **subscript}
    changed = False
    for run in list(paragraph._p.findall(qn("a:r"))):
        text_node = run.find(qn("a:t"))
        if text_node is None or not _find_unicode_subsup(text_node.text or ""):
            continue
        text = text_node.text or ""
        index = paragraph._p.index(run)
        paragraph._p.remove(run)
        segments = []
        for char in text:
            kind = "sup" if char in superscript else "sub" if char in subscript else "normal"
            if segments and segments[-1][0] == kind:
                segments[-1][1] += mapping.get(char, char)
            else:
                segments.append([kind, mapping.get(char, char)])
        for kind, value in segments:
            new_run = etree.Element(qn("a:r"))
            rpr = run.find(qn("a:rPr"))
            if rpr is not None:
                new_run.append(copy.deepcopy(rpr))
            if kind != "normal":
                new_rpr = new_run.find(qn("a:rPr"))
                if new_rpr is None:
                    new_rpr = etree.Element(qn("a:rPr"))
                    new_run.insert(0, new_rpr)
                new_rpr.set("baseline", "30000" if kind == "sup" else "-25000")
            new_t = etree.SubElement(new_run, qn("a:t"))
            new_t.text = value
            if value[:1].isspace() or value[-1:].isspace():
                new_t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            paragraph._p.insert(index, new_run)
            index += 1
        changed = True
    return changed


_last_fix_affected: List[str] = []


def _fix_pptx(
    path: Path,
    allow_notes: bool,
    in_place: bool,
    profile: str = "academic",
    plan: Optional[Path] = None,
    charts_meta_dir: Optional[Path] = None,
    config: Optional[Dict[str, Any]] = None,
) -> Tuple[Path, List[str], List[str]]:
    from pptx import Presentation
    from pptx.oxml.ns import qn

    prs = Presentation(str(path))
    affected: List[str] = []

    def visit(shape):
        from pptx.enum.shapes import MSO_SHAPE_TYPE
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            for child in shape.shapes:
                visit(child)
            return
        element = shape._element
        style = element.find(qn("p:style"))
        if style is not None:
            effect_ref = style.find(qn("a:effectRef"))
            if effect_ref is not None and effect_ref.get("idx", "0") not in {"0", ""}:
                effect_ref.set("idx", "0")
                affected.append(f"{shape.name}: DEFAULT_SHADOW")
        sp_pr = element.find(qn("p:spPr"))
        if sp_pr is not None:
            effect_lst = sp_pr.find(qn("a:effectLst"))
            if effect_lst is not None:
                for shadow in list(effect_lst.findall(qn("a:outerShdw"))):
                    alphas = [int(a.get("val", "100000")) for a in shadow.iter(qn("a:alpha")) if a.get("val", "").isdigit()]
                    if not alphas or min(alphas) > 15000:
                        effect_lst.remove(shadow)
                        affected.append(f"{shape.name}: outerShdw")
        paragraphs = list(shape.text_frame.paragraphs) if shape.has_text_frame else []
        if getattr(shape, "has_table", False):
            paragraphs.extend(paragraph for row in shape.table.rows for cell in row.cells for paragraph in cell.text_frame.paragraphs)
        for paragraph in paragraphs:
            ppr = paragraph._p.find(qn("a:pPr"))
            default_rpr = ppr.find(qn("a:defRPr")) if ppr is not None else None
            default_fonts = []
            if default_rpr is not None:
                default_fonts = [default_rpr.find(qn(tag)) for tag in ("a:latin", "a:ea", "a:cs")]
            if any(node is not None and _is_non_windows_font(node.get("typeface")) for node in default_fonts):
                after_tags = {qn(name) for name in ("a:sym", "a:hlinkClick", "a:hlinkMouseOver", "a:rtl", "a:extLst")}
                for tag in ("a:latin", "a:ea", "a:cs"):
                    node = default_rpr.find(qn(tag))
                    if node is not None:
                        default_rpr.remove(node)
                    else:
                        node = etree.Element(qn(tag))
                    node.set("typeface", "Microsoft YaHei")
                    insert_at = next((i for i, child in enumerate(default_rpr) if child.tag in after_tags), len(default_rpr))
                    default_rpr.insert(insert_at, node)
                affected.append(f"{shape.name}: NON_WINDOWS_FONT")
            if _fix_unicode_in_paragraph(paragraph):
                affected.append(f"{shape.name}: UNICODE_SUBSUP")
            for run in paragraph.runs:
                replace_font = any(_is_non_windows_font(owner.name) for owner in (run.font, paragraph.font))
                for owner in (run.font, paragraph.font):
                    if _is_non_windows_font(owner.name):
                        owner.name = "Microsoft YaHei"
                        affected.append(f"{shape.name}: NON_WINDOWS_FONT")
                rpr = run._r.get_or_add_rPr()
                nodes = [rpr.find(qn(tag)) for tag in ("a:latin", "a:ea", "a:cs")]
                replace_font = replace_font or any(node is not None and _is_non_windows_font(node.get("typeface")) for node in nodes)
                if replace_font:
                    after_tags = {qn(name) for name in ("a:sym", "a:hlinkClick", "a:hlinkMouseOver", "a:rtl", "a:extLst")}
                    for tag in ("a:latin", "a:ea", "a:cs"):
                        node = rpr.find(qn(tag))
                        if node is not None:
                            rpr.remove(node)
                        else:
                            node = etree.Element(qn(tag))
                        node.set("typeface", "Microsoft YaHei")
                        insert_at = next((i for i, child in enumerate(rpr) if child.tag in after_tags), len(rpr))
                        rpr.insert(insert_at, node)
                    affected.append(f"{shape.name}: NON_WINDOWS_FONT")

    for index, slide in enumerate(prs.slides, start=1):
        if not allow_notes and slide.has_notes_slide:
            try:
                slide.notes_slide.notes_text_frame.clear()
                affected.append(f"Slide {index}: SPEAKER_NOTES")
            except Exception:
                pass
        slide_affected_start = len(affected)
        for shape in slide.shapes:
            visit(shape)
        if any("NON_WINDOWS_FONT" in item for item in affected[slide_affected_start:]):
            affected.append(f"Slide {index}: NON_WINDOWS_FONT_REPLACED")
    output = path if in_place else path.with_name(f"{path.stem}_fixed{path.suffix}")
    prs.save(str(output))
    global _last_fix_affected
    _last_fix_affected = affected
    p0, p1 = lint_pptx(output, allow_notes=allow_notes, profile=profile, plan=plan, charts_meta_dir=charts_meta_dir, config=config)
    return output, p0, p1


def lint_pptx(
    path: Path,
    allow_notes: bool = False,
    profile: str = "academic",
    plan: Optional[Path] = None,
    charts_meta_dir: Optional[Path] = None,
    config: Optional[Dict[str, Any]] = None,
) -> Tuple[List[str], List[str]]:
    from pptx import Presentation

    prs = Presentation(str(path))
    if charts_meta_dir is None:
        candidate = path.parent / "intermediate" / "charts"
        charts_meta_dir = candidate if candidate.exists() else None
    slide_w = prs.slide_width.inches
    slide_h = prs.slide_height.inches
    total_slides = len(prs.slides)

    p0: List[str] = []
    p1: List[str] = []
    deck_title_ys: List[Tuple[int, float]] = []
    decorative_dot_count = 0
    slide_bg_lums: List[Tuple[int, float]] = []

    for idx, slide in enumerate(prs.slides, start=1):
        slide_bg_rgb = _get_slide_bg_rgb(slide, slide_w, slide_h)
        slide_bg_lums.append((idx, _rel_luminance(slide_bg_rgb) if slide_bg_rgb is not None else 1.0))

        # Check unwanted Speaker Notes (banned by default unless --allow-notes is explicitly passed)
        if not allow_notes and slide.has_notes_slide:
            try:
                nt = slide.notes_slide.notes_text_frame.text.strip()
                if nt:
                    p0.append(
                        f"[P0 SPEAKER_NOTES] Slide {idx}: Speaker Notes populated ('{nt[:35]}...'). "
                        "Leave Speaker Notes empty by default unless explicitly requested (or pass --allow-notes)."
                    )
            except Exception:
                pass
        text_boxes: List[
            Tuple[
                str,
                str,
                Tuple[float, float, float, float],
                Tuple[float, float, float, float],
                Tuple[float, float, float, float],
                bool,
            ]
        ] = []
        logo_boxes: List[Tuple[str, Tuple[float, float, float, float]]] = []
        title_y_candidates: List[float] = []
        bad_fonts_seen: Set[str] = set()
        background_candidates = _collect_background_candidates(slide)
        order_counter = [0]

        for shape in slide.shapes:
            if shape.has_text_frame:
                decorative_dot_count += len(DECORATIVE_DOT_RE.findall(shape.text_frame.text))
            _lint_shape(
                shape, idx, total_slides, slide_w, slide_h, slide_bg_rgb,
                p0, p1, text_boxes, logo_boxes, title_y_candidates, bad_fonts_seen,
                background_candidates, order_counter,
            )

        if idx > 1 and idx < total_slides and title_y_candidates:
            deck_title_ys.append((idx, min(title_y_candidates)))

        # Check actual ink extent of title/header against top-right logos
        for tname, ttxt, tbox, ink_box, _, rotated in text_boxes:
            if rotated:
                continue
            if tbox[1] < slide_h * 0.18:
                for lname, lbox in logo_boxes:
                    ov = _box_overlap_area(ink_box, lbox)
                    if ov > 0.05:
                        p0.append(
                            f"[P0 TEXT_COLLISION] Slide {idx}: header '{ttxt}' overlaps logo '{lname}'."
                        )

        # Check severe pairwise text-box overlap (both static boxes and wrapped vertical spill)
        for i in range(len(text_boxes)):
            n1, t1, b1, _, sp1, rot1 = text_boxes[i]
            a1 = max((b1[2] - b1[0]) * (b1[3] - b1[1]), 0.05)
            sp1_overflowed = sp1[3] > b1[3] + 0.08
            for j in range(i + 1, len(text_boxes)):
                n2, t2, b2, _, sp2, rot2 = text_boxes[j]
                if rot1 or rot2:
                    continue
                a2 = max((b2[2] - b2[0]) * (b2[3] - b2[1]), 0.05)
                sp2_overflowed = sp2[3] > b2[3] + 0.08

                ov_static = _box_overlap_area(b1, b2)
                ov_spill = _box_overlap_area(sp1, sp2)
                min_a = min(a1, a2)

                if (sp1_overflowed or sp2_overflowed) and ov_spill > ov_static + 0.05 and ov_spill / min_a > 0.15:
                    p0.append(
                        f"[P0 TEXT_COLLISION] Slide {idx}: wrapped text in '{t1}' ({n1}) spills vertically into '{t2}' ({n2}). "
                        "Widen box, shorten KPI/title string, or increase vertical gap."
                    )
                elif max(a1, a2) / min_a <= 4.0 and ov_static / min_a > 0.28 and ov_static > 0.12:
                    p1.append(
                        f"[P1 TEXT_COLLISION] Slide {idx}: '{t1}' ({n1}) overlaps '{t2}' ({n2}). Verify visually."
                    )

    # Check title Y-anchor consistency across content slides (McKinsey/BCG flip-test)
    if len(deck_title_ys) >= 4:
        ys = sorted(y for _, y in deck_title_ys)
        median_y = ys[len(ys) // 2]
        drifted = [s for s, y in deck_title_ys if abs(y - median_y) > 0.35]
        if drifted:
            p1.append(
                f"[P1 TITLE_DRIFT] Content-slide title Y position drifts >0.35 in from median ({median_y:.2f} in) on slides {drifted}."
            )

    # Check abrupt dark-cover / dark-closing bookend split against light body slides
    if len(slide_bg_lums) >= 4 and profile != "ppt-master":
        body_lums = [lum for s, lum in slide_bg_lums[1:-1]]
        light_body_ratio = sum(1 for lum in body_lums if lum > 0.72) / max(len(body_lums), 1)
        first_dark = slide_bg_lums[0][1] < 0.15
        last_dark = slide_bg_lums[-1][1] < 0.15
        if light_body_ratio >= 0.75 and (first_dark or last_dark):
            p1.append(
                "[P1 BOOKEND_BG_SPLIT] Cover/Closing uses a pitch-dark background while interior slides are light. "
                "Keep cover, body, and closing on the same cohesive surface tone unless dark bookends were explicitly requested."
            )

    if decorative_dot_count >= 10:
        p1.append(
            f"[P1 DOT_SPAM] Deck uses {decorative_dot_count} decorative ' · ' separators/bullets. "
            "Reserve '·' for scientific compound units (e.g. mS·cm^-1); use whitespace or clean layout alignment instead."
        )

    # Count defensive disclaimer / hedging phrases across all slides (including grouped shapes)
    def _count_hedges(shapes_iter) -> int:
        total = 0
        from pptx.enum.shapes import MSO_SHAPE_TYPE
        for sh in shapes_iter:
            if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
                total += _count_hedges(sh.shapes)
            elif sh.has_text_frame:
                total += len(DEFENSIVE_HEDGE_RE.findall(sh.text_frame.text))
        return total

    hedge_count = sum(_count_hedges(s.shapes) for s in prs.slides)
    if hedge_count >= 3:
        p1.append(
            f"[P1 DEFENSIVE_HEDGING] Deck contains {hedge_count} stacked defensive disclaimer/boundary phrases. "
            "Trim repetitive disclaimers and state only necessary experimental conditions plainly (anti-defensive-writing / humanizer-zh)."
        )

    slide_texts = _slide_texts(prs)
    wall_slide_texts = _slide_wall_texts(prs)
    thresholds = (config or {}).get("thresholds", {})
    wall_threshold = int(thresholds.get("wall_of_text", 260 if profile in {"relaxed", "yu-apple"} else 140))
    wall_texts = [
        (slide, text, width_pt, font_pt) for slide, text, width_pt, font_pt in wall_slide_texts
        if slide > 1 and not re.search(r"参考文献|references|目录|contents", text, re.IGNORECASE) and text.strip()
    ]
    if profile != "ppt-master":
        p1.extend(_wall_of_text_issues(wall_texts, wall_threshold))
    p1 = [item for item in p1 if profile != "ppt-master" or _issue_record(item)["rule"] != "WASHED_OUT_BODY"]
    p1.extend(_citation_issues(slide_texts))
    p1.extend(_chart_data_issues(slide_texts, charts_meta_dir))
    if plan is not None:
        plan_p = _plan_issues(plan, total_slides)
        p0.extend(item for item in plan_p if item.startswith("[P0"))
        p1.extend(item for item in plan_p if item.startswith("[P1"))
    return p0, p1


def _detect_html_floor(content: str) -> Tuple[float, str]:
    """Detect 1920x1080 (yu-apple) vs 1280x720 HTML logical canvas."""
    if re.search(r"(width\s*:\s*1920px|1920\s*[x×]\s*1080|viewBox\s*=\s*['\"]0\s+0\s+1920\s+1080['\"])", content, re.IGNORECASE):
        return HTML_BODY_PX_1080, "1920x1080"
    return HTML_BODY_PX_720, "1280x720"


def _flatten_css_blocks(style_text: str) -> List[Tuple[str, str]]:
    """Parse simple CSS blocks while retaining rules nested under @media."""
    style_text = re.sub(r"/\*.*?\*/", "", style_text, flags=re.DOTALL)
    blocks: List[Tuple[str, str]] = []
    i = 0
    n = len(style_text)
    while i < n:
        open_idx = style_text.find("{", i)
        if open_idx < 0:
            break
        selector = style_text[i:open_idx].strip()
        selector = selector.rsplit(";", 1)[-1].strip()
        depth = 1
        j = open_idx + 1
        while j < n and depth:
            if style_text[j] == "{":
                depth += 1
            elif style_text[j] == "}":
                depth -= 1
            j += 1
        if depth:
            break
        body = style_text[open_idx + 1 : j - 1]
        if selector.lower().startswith("@media"):
            if "print" not in selector.lower():
                blocks.extend(_flatten_css_blocks(body))
        elif selector.lower().startswith("@supports") or selector.lower().startswith("@layer"):
            blocks.extend(_flatten_css_blocks(body))
        else:
            blocks.append((selector.strip().lower(), body))
        i = j
    return blocks


def _css_px(value: str, css_vars: Dict[str, float]) -> Optional[float]:
    value = re.sub(r"\s*!important\s*$", "", value.strip(), flags=re.IGNORECASE).lower()
    if value.startswith("var("):
        m = re.match(r"var\(\s*(--[\w-]+)(?:\s*,\s*([^)]*))?\)", value)
        if not m:
            return None
        if m.group(1) in css_vars:
            return css_vars[m.group(1)]
        return _css_px(m.group(2), css_vars) if m.group(2) else None
    if value.startswith("clamp("):
        args = value[6:-1].split(",")
        return _css_px(args[0], css_vars) if args else None
    m = re.match(r"^([0-9]+(?:\.[0-9]+)?)\s*(px|pt|rem|em)?$", value)
    if not m:
        return None
    number = float(m.group(1))
    unit = m.group(2) or "px"
    return number * (96.0 / 72.0) if unit == "pt" else number * 16.0 if unit in ("rem", "em") else number


def lint_html(
    path: Path,
    profile: str = "academic",
    charts_meta_dir: Optional[Path] = None,
    config: Optional[Dict[str, Any]] = None,
) -> Tuple[List[str], List[str]]:
    content = path.read_text(encoding="utf-8", errors="ignore")
    if charts_meta_dir is None:
        candidate = path.parent / "intermediate" / "charts"
        charts_meta_dir = candidate if candidate.exists() else None
    p0: List[str] = []
    p1: List[str] = []

    body_floor, canvas_label = _detect_html_floor(content)

    css_vars: Dict[str, float] = {}
    for m in re.finditer(r"(--[a-zA-Z0-9_-]+)\s*:\s*([0-9]+(?:\.[0-9]+)?)\s*px", content):
        css_vars[m.group(1).lower()] = float(m.group(2))

    exempt_kw = (
        "footer", "page-num", "pagenum", "source", "note-meta", "caption", "badge", "meta",
        "deck-nav", "data-deck-ui", "eyebrow", "small-label",
    )
    exempt_token_re = re.compile(r"(?<![a-z0-9-])(foot|nav)(?![a-z0-9-])", re.IGNORECASE)

    css_blocks: List[Tuple[str, str]] = []
    # Extract <style>...</style> rule blocks so multi-line selectors are accurately matched
    for sm in re.finditer(r"<style[^>]*>(.*?)</style>", content, flags=re.IGNORECASE | re.DOTALL):
        css_blocks.extend(_flatten_css_blocks(sm.group(1)))
    table_floor = 22.0 if canvas_label == "1920x1080" else 15.0
    table_re = re.compile(r"\b(table|thead|tbody|tr|td|th)\b", re.IGNORECASE)

    # Also scan inline style="..." attributes (support inner quotes via backreference; confine tag_ctx to current tag)
    for im in re.finditer(r'style\s*=\s*(["\'])(.*?)\1', content, flags=re.IGNORECASE | re.DOTALL):
        tag_start = content.rfind("<", 0, im.start())
        tag_ctx = content[max(0, tag_start):im.start()].lower() if tag_start != -1 else ""
        css_blocks.append((tag_ctx, im.group(2)))

    for selector_ctx, decls in css_blocks:
        selector_ctx = selector_ctx.rsplit(";", 1)[-1].strip()
        if any(k in selector_ctx for k in exempt_kw) or exempt_token_re.search(selector_ctx):
            continue
        active_floor = table_floor if table_re.search(selector_ctx) else body_floor
        for m in re.finditer(r"font-size\s*:\s*([^;]+)", decls, re.IGNORECASE):
            raw_value = m.group(1).strip()
            var_match = re.match(r"var\(\s*(--[a-zA-Z0-9_-]+)", raw_value, re.IGNORECASE)
            if var_match and any(k in var_match.group(1).lower() for k in exempt_kw):
                continue
            px = _css_px(m.group(1), css_vars)
            if px is None:
                continue
            if px < active_floor:
                short_sel = re.sub(r"\s+", " ", selector_ctx)[-50:].strip()
                p0.append(
                    f"[P0 TINY_FONT] HTML ({canvas_label}) font-size: {px:.1f}px < {active_floor:.0f}px near '{short_sel}'. "
                    "Do NOT shrink font size! Trim copy or add another slide."
                )

    visible = re.sub(r"<(script|style|svg)[^>]*>.*?</\1>", " ", content, flags=re.IGNORECASE | re.DOTALL)
    visible = re.sub(r"<[^>]+>", " ", visible)
    for ph in _find_placeholders(visible):
        p0.append(f"[P0 PLACEHOLDER] HTML visible text contains '{ph}'.")
    for us in _find_raw_underscores(visible):
        p0.append(f"[P0 RAW_UNDERSCORE] HTML visible text contains raw '{us}'. Use <sub>/<sup> or KaTeX/SVG.")

    # QUESTION_TITLE is limited to h1-h3 and elements carrying a heading class.
    title_texts: List[str] = []
    heading_re = re.compile(r"<h[1-3]\b[^>]*>(.*?)</h[1-3]>", re.IGNORECASE | re.DOTALL)
    class_heading_re = re.compile(
        r"<[^>]*class\s*=\s*['\"][^'\"]*\bheading\b[^'\"]*['\"][^>]*>(.*?)</[^>]+>",
        re.IGNORECASE | re.DOTALL,
    )
    for match in list(heading_re.finditer(content)) + list(class_heading_re.finditer(content)):
        title_texts.append(re.sub(r"<[^>]+>", " ", match.group(1)))
    for line in title_texts:
        line = re.sub(r"\s+", " ", line).strip()
        if QUESTION_TITLE_RE.search(line) and len(line) <= 80 and not re.search(r"\b(Q\s*&\s*A|FAQ)\b", line, re.IGNORECASE):
            p1.append(f"[P1 QUESTION_TITLE] HTML title '{line[:60]}' uses a rhetorical question hook.")

    # Reuse the same deterministic prose checks as PPTX text frames.
    normalized_lines = [re.sub(r"\s+", " ", line).strip() for line in visible.splitlines() if line.strip()]
    for line in normalized_lines:
        for label, pat in AI_PROSE_PATTERNS:
            match = pat.search(_strip_urls(line))
            if match:
                p1.append(f"[P1 AI_PROSE_PATTERN] HTML ({label}): '{match.group(0)}' sounds templated/AI-like.")
                break
    hedge_count = len(DEFENSIVE_HEDGE_RE.findall(visible))
    if hedge_count >= 3:
        p1.append(f"[P1 DEFENSIVE_HEDGING] HTML contains {hedge_count} defensive boundary phrases.")
    decorative_dots = len(DECORATIVE_DOT_RE.findall(visible))
    if decorative_dots >= 10:
        p1.append(f"[P1 DOT_SPAM] HTML uses {decorative_dots} decorative middle-dot separators.")

    thresholds = (config or {}).get("thresholds", {})
    wall_threshold = int(thresholds.get("wall_of_text", 260 if profile in {"relaxed", "yu-apple"} else 140))
    html_wall_texts = _html_slide_texts(content, include_tables=False)
    html_slide_texts = _html_slide_texts(content, include_tables=True)
    if profile != "ppt-master":
        p1.extend(_wall_of_text_issues(html_wall_texts, wall_threshold))
    p1.extend(_citation_issues(html_slide_texts))
    p1.extend(_chart_data_issues(html_slide_texts, charts_meta_dir))

    return p0, p1


def lint_pdf(
    path: Path,
    plan: Optional[Path] = None,
    profile: str = "academic",
    config: Optional[Dict[str, Any]] = None,
) -> Tuple[List[str], List[str]]:
    try:
        try:
            import pymupdf as fitz  # type: ignore
        except ImportError:
            import fitz  # type: ignore
    except ImportError:
        return ["[P0 PDF_DEPENDENCY] PyMuPDF is required for PDF linting. Install pymupdf."], []

    p0: List[str] = []
    p1: List[str] = []
    file_size = path.stat().st_size
    with fitz.open(str(path)) as doc:
        page_count = len(doc)
        if plan is not None:
            plan_p = _plan_issues(plan, len(doc))
            p0.extend(item for item in plan_p if item.startswith("[P0"))
            p1.extend(item for item in plan_p if item.startswith("[P1"))
        total_images = 0
        for index, page in enumerate(doc, start=1):
            width, height = float(page.rect.width), float(page.rect.height)
            ratio = width / height if height else 0.0
            if abs(ratio / (16 / 9) - 1.0) > 0.02:
                p0.append(f"[P0 PDF_ASPECT_RATIO] Page {index}: aspect ratio {ratio:.4f} is outside the 16:9 tolerance.")
            text = page.get_text("text").strip()
            images = page.get_images(full=True)
            drawings = page.get_drawings()
            total_images += len(images)
            if len(text) < 4 and len(images) == 0 and len(drawings) == 0:
                p0.append(f"[P0 PDF_BLANK_PAGE] Page {index}: page contains almost no text or drawing objects.")
            if not text and len(images) == 1:
                rects = page.get_image_rects(images[0][0])
                if rects and max((rect.get_area() for rect in rects), default=0) >= page.rect.get_area() * 0.90:
                    p1.append(f"[P1 PDF_RASTERIZED_PAGE] Page {index}: full-page raster image has no extractable text.")
            try:
                blocks = page.get_text("dict").get("blocks", [])
                for block in blocks:
                    for line in block.get("lines", []):
                        for span in line.get("spans", []):
                            span_text = span.get("text", "").strip()
                            if not span_text:
                                continue
                            x0, y0, x1, y1 = span.get("bbox", (0, 0, 0, 0))
                            in_footer = y0 >= height * FOOTER_ZONE_RATIO and len(span_text) <= FOOTER_MAX_CHARS
                            in_header = y1 <= height * TOP_MARGIN_RATIO and len(span_text) <= 18
                            norm_pt = float(span.get("size", 0.0)) * (540.0 / height) if height else 0.0
                            if norm_pt < BODY_PT_FLOOR and not (in_footer or in_header):
                                p0.append(f"[P0 TINY_FONT] PDF page {index}: normalized font size {norm_pt:.1f} pt is below {BODY_PT_FLOOR} pt.")
            except Exception:
                pass
            for image in images:
                try:
                    xref = image[0]
                    extracted = doc.extract_image(xref)
                    pixel_w, pixel_h = extracted.get("width", 0), extracted.get("height", 0)
                    rects = page.get_image_rects(xref)
                    for rect in rects:
                        dpi = min(pixel_w / (rect.width / 72.0), pixel_h / (rect.height / 72.0)) if rect.width and rect.height else 0
                        if dpi < 120:
                            p1.append(f"[P1 LOW_RES_IMAGE] PDF page {index}: effective image DPI {dpi:.1f} < 120.")
                except Exception:
                    continue
            try:
                for font in page.get_fonts(full=True):
                    font_xref = int(font[0])
                    descriptor_objects = [font_xref]
                    descendants = doc.xref_get_key(font_xref, "DescendantFonts")[1]
                    descriptor_objects.extend(int(value) for value in re.findall(r"(\d+)\s+0\s+R", descendants or ""))
                    embedded = False
                    for object_xref in descriptor_objects:
                        descriptor_ref = doc.xref_get_key(object_xref, "FontDescriptor")[1]
                        descriptor_match = re.search(r"(\d+)\s+0\s+R", descriptor_ref or "")
                        descriptor_xref = int(descriptor_match.group(1)) if descriptor_match else object_xref
                        descriptor = doc.xref_object(descriptor_xref, compressed=False)
                        embedded = embedded or bool(re.search(r"/FontFile(?:2|3)?\b", descriptor))
                    if not embedded:
                        p1.append(f"[P1 PDF_FONT_NOT_EMBEDDED] Page {index}: font '{font[3]}' has no embedded font stream.")
            except Exception:
                pass
    thresholds = (config or {}).get("thresholds", {})
    max_bytes = int(thresholds.get("pdf_bloat_bytes", 30 * 1024 * 1024))
    average_page_bytes = file_size / max(page_count, 1)
    if file_size > max_bytes or average_page_bytes > 3 * 1024 * 1024:
        p1.append(f"[P1 PDF_BLOAT] PDF size {file_size} bytes or average page size {average_page_bytes:.0f} bytes exceeds the configured limit.")
    if profile == "yu-apple":
        p1 = [item for item in p1 if not ("PDF_FONT_NOT_EMBEDDED" in item and re.search(r"PingFang SC|Noto Sans CJK SC", item, re.IGNORECASE))]
    return p0, p1


def main() -> int:
    parser = argparse.ArgumentParser(description="Deterministic P0/P1 linter for PPTX/HTML slide decks.")
    parser.add_argument("deck", type=Path, help="Path to .pptx, .html, or .pdf file")
    parser.add_argument("--allow-notes", action="store_true", help="Allow Speaker Notes when explicitly requested")
    parser.add_argument("--json", action="store_true", help="Emit structured JSON issues")
    parser.add_argument("--p0-only", action="store_true", help="Display only P0 issues")
    parser.add_argument("--max-issues", type=int, help="Display at most N issues")
    parser.add_argument("--profile", choices=SUPPORTED_PROFILES, default="academic")
    parser.add_argument("--config", type=Path, help="Optional lint.toml configuration")
    parser.add_argument("--ignore", help="Comma-separated P1 rule names to suppress")
    parser.add_argument("--plan", type=Path, help="deck_plan.md path")
    parser.add_argument("--charts-meta-dir", type=Path, help="Chart metadata directory")
    parser.add_argument("--fix", action="store_true", help="Apply the four low-side-effect PPTX repairs")
    parser.add_argument("--in-place", action="store_true", help="With --fix, overwrite the input PPTX")
    args = parser.parse_args()

    if not args.deck.exists():
        print(f"[ERROR] File not found: {args.deck}", file=sys.stderr)
        return 2

    try:
        config = _load_toml_config(args.config)
        ignored = _parse_ignore_rules(args.ignore, config)
    except ValueError as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 2

    suffix = args.deck.suffix.lower()
    if args.in_place and not args.fix:
        print("[ERROR] --in-place requires --fix", file=sys.stderr)
        return 2
    if args.fix:
        if suffix != ".pptx":
            print("[ERROR] --fix is supported only for .pptx", file=sys.stderr)
            return 2
        output_path, p0, p1 = _fix_pptx(
            args.deck, args.allow_notes, args.in_place, args.profile, args.plan, args.charts_meta_dir, config
        )
        if not args.json:
            print(f"Fixed deck written to: {output_path}")
            fixed_pages = sorted({int(match.group(1)) for item in _last_fix_affected if "NON_WINDOWS_FONT_REPLACED" in item for match in [re.search(r"Slide (\d+)", item)] if match})
            if fixed_pages:
                print(f"NON_WINDOWS_FONT 替换页码：{fixed_pages}。字体替换可能改变换行，请复核这些页面。")
    elif suffix == ".pptx":
        p0, p1 = lint_pptx(
            args.deck,
            allow_notes=args.allow_notes,
            profile=args.profile,
            plan=args.plan,
            charts_meta_dir=args.charts_meta_dir,
            config=config,
        )
    elif suffix in (".html", ".htm"):
        p0, p1 = lint_html(args.deck, profile=args.profile, charts_meta_dir=args.charts_meta_dir, config=config)
    elif suffix == ".pdf":
        p0, p1 = lint_pdf(args.deck, plan=args.plan, profile=args.profile, config=config)
    else:
        print(f"[ERROR] Unsupported format: {suffix}. Expected .pptx, .html, or .pdf", file=sys.stderr)
        return 2

    p0 = _filter_issues(p0, ignored)
    p1 = _filter_issues(p1, ignored)
    display = p0 if args.p0_only else p0 + p1
    hidden_count = 0
    if args.max_issues is not None:
        if args.max_issues < 0:
            print("[ERROR] --max-issues must be non-negative", file=sys.stderr)
            return 2
        hidden_count = max(0, len(display) - args.max_issues)
        display = display[:args.max_issues]

    receipt_path = output_path if args.fix else args.deck
    sha = hashlib.sha256(receipt_path.read_bytes()).hexdigest()[:8]
    result = "FAIL" if p0 else "PASS"
    if args.json:
        payload = {
            "tool_version": TOOL_VERSION,
            "deck": str(receipt_path),
            "sha256": sha,
            "issues": [_issue_record(item) for item in display],
            "p0_count": len(p0),
            "p1_count": len(p1),
            "hidden_count": hidden_count,
            "result": result,
        }
        print(json.dumps(payload, ensure_ascii=False, indent=2))
    else:
        print(f"=== LINT REPORT: {args.deck.name} ===")
        for item in display:
            print(item)
        if hidden_count:
            print(f"[INFO] {hidden_count} additional issues hidden by --max-issues.")

    if p0:
        if not args.json:
            print(f"\nRESULT: FAIL ({TOOL_VERSION}, sha256={sha}, {len(p0)} P0, {len(p1)} P1)")
        return 1

    if not args.json:
        print(f"\nRESULT: PASS ({TOOL_VERSION}, sha256={sha}, 0 P0, {len(p1)} P1)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
