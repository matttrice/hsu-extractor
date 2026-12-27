"""Self-contained 960x540 interactive HTML/SVG preview renderer for MBS JSON and DeckDocument."""

from __future__ import annotations

import base64
import html
import json
import math
import mimetypes
import re
from collections.abc import Mapping, Sequence
from html.parser import HTMLParser
from pathlib import Path
from typing import TYPE_CHECKING, Any

from hsu_extractor.formats.mbs_json import serialize_mbs_json

if TYPE_CHECKING:
    from hsu_extractor.domain.document import SlideNode
    from hsu_extractor.service.ports import ExtractResult

CANVAS_WIDTH = 960
CANVAS_HEIGHT = 540

_DEFAULT_SLIDE_BG = "#F4F4F4"
_DEFAULT_TEXT_COLOR = "#000000"
_SCRIPTURE_SCALE_FONT_SIZES: dict[str, float] = {
    "sm": 16.0,
    "md": 20.0,
    "lg": 24.0,
}
_DEFAULT_SCRIPTURE_FONT_SIZE = 20.0
_ALLOWED_INLINE_TAGS = frozenset({"strong", "b", "em", "i", "u", "sup", "sub"})
_SKIP_CONTENT_TAGS = frozenset({"script", "style"})
_DEFAULT_SLIDE_FONTS = frozenset({"arial", "helvetica", "+mj-lt", "+mn-lt", "+mj-ea", "+mn-ea"})
_INLINE_FLOW_TAG_RE = re.compile(r"<(?:br|strong|b|em|i|u|sup|sub)\b", re.IGNORECASE)
_SAFE_CSS_VALUE_RE = re.compile(r"^[#a-zA-Z0-9(),.%\s_-]+$")


class _InlineHtmlSanitizer(HTMLParser):
    """Allow-list sanitizer keeping only safe inline typography markup."""

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self._parts: list[str] = []
        self._skip_depth = 0

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        lower = tag.lower()
        if lower in _SKIP_CONTENT_TAGS:
            self._skip_depth += 1
            return
        if self._skip_depth > 0:
            return
        if lower == "br":
            self._parts.append("<br>")
        elif lower in _ALLOWED_INLINE_TAGS:
            self._parts.append(f"<{lower}>")

    def handle_startendtag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        if self._skip_depth > 0:
            return
        if tag.lower() == "br":
            self._parts.append("<br>")

    def handle_endtag(self, tag: str) -> None:
        lower = tag.lower()
        if lower in _SKIP_CONTENT_TAGS:
            if self._skip_depth > 0:
                self._skip_depth -= 1
            return
        if self._skip_depth > 0:
            return
        if lower in _ALLOWED_INLINE_TAGS:
            self._parts.append(f"</{lower}>")

    def handle_data(self, data: str) -> None:
        if self._skip_depth > 0:
            return
        self._parts.append(html.escape(data, quote=False))

    def get_html(self) -> str:
        return "".join(self._parts)


def _sanitize_inline_html(raw_html: str) -> str:
    """Sanitize extracted slide text, retaining only safe inline HTML tags."""
    if not raw_html:
        return ""
    parser = _InlineHtmlSanitizer()
    parser.feed(raw_html)
    parser.close()
    return parser.get_html()


def _safe_css_color(value: Any, fallback: str = "") -> str:
    """Validate and return a CSS color string safe for inline style attributes."""
    if not isinstance(value, str):
        return fallback
    cleaned = value.strip()
    if not cleaned or not _SAFE_CSS_VALUE_RE.match(cleaned):
        return fallback
    return cleaned


def _resolve_font_family(font_name: str | None) -> tuple[str | None, bool]:
    """Map PowerPoint font names to preview font-family CSS and single-weight display flag."""
    if not font_name:
        return None, False
    cleaned = font_name.strip()
    lower = cleaned.lower()
    if not cleaned or lower in _DEFAULT_SLIDE_FONTS:
        return None, False
    if lower in {"arial black", "archivo black"}:
        return "'Archivo Black', 'Arial Black', Impact, sans-serif", True
    safe = cleaned.replace("'", "").replace('"', "").replace(";", "")
    return f"'{safe}', var(--font-slide)", False


def _json_for_script(data: Any) -> str:
    """Serialize JSON safely for embedding inside an HTML ``<script>`` block."""
    raw = json.dumps(data, ensure_ascii=False, separators=(",", ":"))
    return (
        raw.replace("</", "<\\/")
        .replace("<!--", "<\\!--")
        .replace("\u2028", "\\u2028")
        .replace("\u2029", "\\u2029")
    )


def _numeric_key_sort(item: tuple[str, Any]) -> tuple[int, int | str]:
    key = item[0]
    if key.isdigit():
        return (0, int(key))
    return (1, key)


def _as_mapping(value: Any) -> Mapping[str, Any]:
    """Return ``value`` as a mapping, or an empty mapping if it is not one."""
    return value if isinstance(value, Mapping) else {}


def _as_float(value: Any, default: float = 0.0) -> float:
    if isinstance(value, bool):
        return default
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, str):
        try:
            return float(value)
        except ValueError:
            return default
    return default


def _dash_array(dash: str | None, width: float) -> str | None:
    """Map PowerPoint/MBS dash style names to SVG ``stroke-dasharray`` values."""
    if not dash or dash == "solid":
        return None
    w = max(1.0, width)
    if dash in ("dot", "sysDot"):
        return f"{w:.1f} {w * 1.6:.1f}"
    if dash in ("dash", "sysDash"):
        return f"{w * 3:.1f} {w * 1.5:.1f}"
    if dash in ("lgDash", "longDash"):
        return f"{w * 5:.1f} {w * 2:.1f}"
    if dash in ("dashDot", "sysDashDot", "lgDashDot"):
        return f"{w * 3:.1f} {w * 1.5:.1f} {w:.1f} {w * 1.5:.1f}"
    if dash in ("dashDotDot", "sysDashDotDot"):
        return f"{w * 3:.1f} {w * 1.5:.1f} {w:.1f} {w * 1.2:.1f} {w:.1f} {w * 1.5:.1f}"
    return f"{w * 2.5:.1f} {w * 1.5:.1f}"


def _css_border_style(dash: str | None) -> str:
    """Map stroke dash name to a CSS border-style value."""
    if not dash or dash == "solid":
        return "solid"
    if dash in ("dot", "sysDot"):
        return "dotted"
    return "dashed"


def _compute_quad_control_point(
    x1: float,
    y1: float,
    x2: float,
    y2: float,
    curve: float,
    shift: float = 0.0,
) -> tuple[float, float]:
    """Compute quadratic Bezier control point matching MBS ``computeQuadControlPoint``."""
    mid_x = (x1 + x2) / 2.0
    mid_y = (y1 + y2) / 2.0
    dx = x2 - x1
    dy = y2 - y1
    length = math.hypot(dx, dy)
    perp_x = -dy / length if length > 0 else -1.0
    perp_y = dx / length if length > 0 else 0.0
    par_x = dx / length if length > 0 else 0.0
    par_y = dy / length if length > 0 else 1.0
    return (
        mid_x + perp_x * curve + par_x * shift,
        mid_y + perp_y * curve + par_y * shift,
    )


def _compute_elliptical_arc_params(
    x1: float,
    y1: float,
    x2: float,
    y2: float,
    raw_rx: float,
    raw_ry: float,
    large_arc_flag: int,
    sweep_flag: int,
) -> tuple[float, float, float, float, float, float]:
    """Convert SVG endpoint elliptical arc to center parameters (W3C SVG F.6.5/F.6.6)."""
    x1p = (x1 - x2) / 2.0
    y1p = (y1 - y2) / 2.0
    rx = abs(raw_rx)
    ry = abs(raw_ry)
    if rx == 0.0 or ry == 0.0 or (x1p == 0.0 and y1p == 0.0):
        return rx, ry, (x1 + x2) / 2.0, (y1 + y2) / 2.0, 0.0, 0.0

    lam = (x1p * x1p) / (rx * rx) + (y1p * y1p) / (ry * ry)
    if lam > 1.0:
        scale = math.sqrt(lam)
        rx *= scale
        ry *= scale

    rx2 = rx * rx
    ry2 = ry * ry
    x1p2 = x1p * x1p
    y1p2 = y1p * y1p
    num = rx2 * ry2 - rx2 * y1p2 - ry2 * x1p2
    den = rx2 * y1p2 + ry2 * x1p2
    if den == 0.0:
        return rx, ry, (x1 + x2) / 2.0, (y1 + y2) / 2.0, 0.0, 0.0

    root = math.sqrt(max(0.0, num / den))
    if large_arc_flag == sweep_flag:
        root = -root

    cxp = (root * rx * y1p) / ry
    cyp = (-root * ry * x1p) / rx
    cx = cxp + (x1 + x2) / 2.0
    cy = cyp + (y1 + y2) / 2.0

    theta1 = math.atan2((y1p - cyp) / ry, (x1p - cxp) / rx)
    theta2 = math.atan2((-y1p - cyp) / ry, (-x1p - cxp) / rx)
    dtheta = theta2 - theta1
    two_pi = math.pi * 2.0
    if sweep_flag == 0 and dtheta > 0.0:
        dtheta -= two_pi
    if sweep_flag == 1 and dtheta < 0.0:
        dtheta += two_pi
    return rx, ry, cx, cy, theta1, dtheta


def _arrowhead_svg(
    tip_x: float,
    tip_y: float,
    angle: float,
    stroke_width: float,
    end_type: str,
    color: str,
    head_size: float | None = None,
) -> tuple[str, float]:
    """Return ``(svg_markup, shaft_pullback_px)`` for a connector or arc arrowhead."""
    scale = float(head_size) if head_size is not None else 3.0
    head_len = max(8.0, stroke_width * min(max(scale, 1.5), 3.5))
    head_half_w = head_len * 0.52

    if end_type == "arrow":
        spread = math.pi / 6.0
        p1x = tip_x - head_len * math.cos(angle - spread)
        p1y = tip_y - head_len * math.sin(angle - spread)
        p2x = tip_x - head_len * math.cos(angle + spread)
        p2y = tip_y - head_len * math.sin(angle + spread)
        d = f"M {p1x:.2f},{p1y:.2f} L {tip_x:.2f},{tip_y:.2f} L {p2x:.2f},{p2y:.2f}"
        return (
            f'<path d="{d}" fill="none" stroke="{color}" stroke-width="{stroke_width:.2f}" '
            f'stroke-linecap="round" stroke-linejoin="round" />',
            0.0,
        )

    if end_type == "oval":
        radius = max(3.5, stroke_width * 0.9)
        return (
            f'<circle cx="{tip_x:.2f}" cy="{tip_y:.2f}" r="{radius:.2f}" fill="{color}" />',
            0.0,
        )

    cos_a = math.cos(angle)
    sin_a = math.sin(angle)
    base_x = tip_x - head_len * cos_a
    base_y = tip_y - head_len * sin_a
    left_x = base_x + head_half_w * sin_a
    left_y = base_y - head_half_w * cos_a
    right_x = base_x - head_half_w * sin_a
    right_y = base_y + head_half_w * cos_a

    if end_type == "stealth":
        notch_x = tip_x - head_len * 0.72 * cos_a
        notch_y = tip_y - head_len * 0.72 * sin_a
        pts = (
            f"{tip_x:.2f},{tip_y:.2f} {left_x:.2f},{left_y:.2f} "
            f"{notch_x:.2f},{notch_y:.2f} {right_x:.2f},{right_y:.2f}"
        )
        return f'<polygon points="{pts}" fill="{color}" />', head_len * 0.68

    if end_type == "diamond":
        mid_x = tip_x - head_len * 0.5 * cos_a
        mid_y = tip_y - head_len * 0.5 * sin_a
        back_x = tip_x - head_len * cos_a
        back_y = tip_y - head_len * sin_a
        lx = mid_x + head_half_w * sin_a
        ly = mid_y - head_half_w * cos_a
        rx = mid_x - head_half_w * sin_a
        ry = mid_y + head_half_w * cos_a
        pts = (
            f"{tip_x:.2f},{tip_y:.2f} {lx:.2f},{ly:.2f} "
            f"{back_x:.2f},{back_y:.2f} {rx:.2f},{ry:.2f}"
        )
        return f'<polygon points="{pts}" fill="{color}" />', head_len * 0.5

    pts = f"{tip_x:.2f},{tip_y:.2f} {left_x:.2f},{left_y:.2f} {right_x:.2f},{right_y:.2f}"
    return f'<polygon points="{pts}" fill="{color}" />', head_len * 0.8


def _circle_marker_svg(
    cx: float,
    cy: float,
    marker: dict[str, Any] | None,
    fallback_color: str,
) -> str:
    """Render an optional endpoint ``start_marker`` or ``end_marker`` circle."""
    if not isinstance(marker, dict):
        return ""
    radius = max(1.0, _as_float(marker.get("radius"), 3.0))
    fill = _safe_css_color(marker.get("fill"), fallback_color) or fallback_color
    return f'<circle cx="{cx:.2f}" cy="{cy:.2f}" r="{radius:.2f}" fill="{fill}" />'


def _build_media_data_uris(
    media_by_filename: Mapping[str, tuple[bytes, str]] | None,
) -> dict[str, str]:
    """Encode raw media blobs into data URIs indexed by exact filename and basename."""
    if not media_by_filename:
        return {}
    uris: dict[str, str] = {}
    for filename, (raw_bytes, mime_type) in media_by_filename.items():
        resolved_mime = mime_type or mimetypes.guess_type(filename)[0] or "application/octet-stream"
        encoded = base64.b64encode(raw_bytes).decode("ascii")
        uri = f"data:{resolved_mime};base64,{encoded}"
        uris[filename] = uri
        base = Path(filename).name
        if base and base not in uris:
            uris[base] = uri
    return uris


def _resolve_media_uri(image_name: str, media_uris: Mapping[str, str]) -> str | None:
    if image_name in media_uris:
        return media_uris[image_name]
    base = Path(image_name).name
    return media_uris.get(base)


def _resolve_slide_background_color(deck: Mapping[str, Any], slide: Mapping[str, Any]) -> str:
    bg = slide.get("background")
    if isinstance(bg, Mapping) and bg.get("fill"):
        color = _safe_css_color(bg.get("fill"))
        if color:
            return color
    theme = deck.get("theme_colors")
    if isinstance(theme, Mapping):
        for key in ("BACKGROUND_1 (14)", "BACKGROUND_2 (16)"):
            candidate = _safe_css_color(theme.get(key))
            if candidate:
                return candidate
    return _DEFAULT_SLIDE_BG


def _normalize_shape_id(raw_id: Any) -> str | None:
    if raw_id is None:
        return None
    text = str(raw_id).strip()
    return text or None


def _is_exit_entry(entry: Mapping[str, Any]) -> bool:
    if entry.get("kind") == "exit":
        return True
    return (
        entry.get("exit_effect") is not None
        and entry.get("layout") is None
        and entry.get("table") is None
        and entry.get("image") is None
    )


def _assign_click_steps(slide: Mapping[str, Any]) -> tuple[list[dict[str, Any]], int]:
    """Group animation entries into 1-indexed click steps and resolve exit targets.

    Matches exit events by ``shape_id`` first, falling back to ``shape_name`` only when
    ``shape_id`` is absent or unmatched.
    """
    elements: list[dict[str, Any]] = []
    by_shape_id: dict[str, list[dict[str, Any]]] = {}
    by_shape_name: dict[str, list[dict[str, Any]]] = {}
    uid = 0

    def _register(item: dict[str, Any]) -> None:
        sid = item["_shape_id"]
        if sid is not None:
            by_shape_id.setdefault(sid, []).append(item)
        sname = item.get("shape_name")
        if isinstance(sname, str) and sname:
            by_shape_name.setdefault(sname, []).append(item)

    bg = slide.get("background")
    if isinstance(bg, Mapping) and isinstance(bg.get("elements"), list):
        for idx, raw in enumerate(bg["elements"]):
            if not isinstance(raw, Mapping):
                continue
            item = dict(raw)
            item["_uid"] = uid
            item["_step"] = 0
            item["_exit_step"] = None
            item["_z"] = int(raw.get("z_index", 0) or 0)
            item["_order"] = idx
            item["_shape_id"] = _normalize_shape_id(raw.get("shape_id"))
            item["_is_bg"] = True
            elements.append(item)
            _register(item)
            uid += 1

    for idx, raw in enumerate(slide.get("static_content") or []):
        if not isinstance(raw, Mapping):
            continue
        item = dict(raw)
        item["_uid"] = uid
        item["_step"] = 0
        item["_exit_step"] = (
            int(math.floor(_as_float(raw.get("exit_step"))))
            if raw.get("exit_step") is not None
            else None
        )
        item["_z"] = int(raw.get("z_index", idx) if raw.get("z_index") is not None else idx)
        item["_order"] = 100 + idx
        item["_shape_id"] = _normalize_shape_id(raw.get("shape_id"))
        item["_is_bg"] = False
        elements.append(item)
        _register(item)
        uid += 1

    click_step = 0
    for idx, raw in enumerate(slide.get("animation_sequence") or []):
        if not isinstance(raw, Mapping):
            continue
        timing = str(raw.get("timing") or "click")
        if timing == "click" or click_step == 0:
            click_step += 1

        if _is_exit_entry(raw):
            target_id = _normalize_shape_id(raw.get("shape_id"))
            victim: dict[str, Any] | None = None

            if target_id is not None:
                id_candidates = [
                    c for c in by_shape_id.get(target_id, []) if c["_exit_step"] is None
                ]
                if id_candidates:
                    victim = max(id_candidates, key=lambda c: (c["_z"], c["_uid"]))

            if victim is None:
                target_name = raw.get("shape_name")
                if isinstance(target_name, str) and target_name:
                    name_candidates = [
                        c for c in by_shape_name.get(target_name, []) if c["_exit_step"] is None
                    ]
                    if name_candidates:
                        # Prefer animated entered shapes over static shapes when names collide.
                        animated_candidates = [c for c in name_candidates if c["_step"] > 0]
                        pool = animated_candidates or name_candidates
                        victim = max(pool, key=lambda c: (c["_z"], c["_uid"]))

            if victim is not None:
                victim["_exit_step"] = click_step
            continue

        item = dict(raw)
        item["_uid"] = uid
        item["_step"] = click_step
        item["_exit_step"] = (
            int(math.floor(_as_float(raw.get("exit_step"))))
            if raw.get("exit_step") is not None
            else None
        )
        item["_z"] = int(
            raw.get("z_index", 100 + idx) if raw.get("z_index") is not None else 100 + idx
        )
        item["_order"] = 1000 + idx
        item["_shape_id"] = _normalize_shape_id(raw.get("shape_id"))
        item["_is_bg"] = False
        elements.append(item)
        _register(item)
        uid += 1

    max_step = click_step
    for el in elements:
        ex = el.get("_exit_step")
        if isinstance(ex, int) and ex > max_step:
            max_step = ex
        kfs = el.get("keyframes")
        if isinstance(kfs, list):
            for kf in kfs:
                if isinstance(kf, Mapping) and kf.get("step") is not None:
                    kf_step = int(math.floor(_as_float(kf.get("step"))))
                    if kf_step > max_step:
                        max_step = kf_step

    elements.sort(key=lambda e: (e["_z"], e["_order"]))
    return elements, max_step


def _resolve_hyperlink_target(
    hyperlink: Mapping[str, Any] | None,
    *,
    custom_shows: Mapping[str, Mapping[str, Any]],
    available_slide_numbers: set[int],
) -> tuple[int | None, str | None, str | None]:
    """Resolve an element hyperlink into ``(target_slide, external_url, display_label)``."""
    if not isinstance(hyperlink, Mapping):
        return None, None, None

    h_type = str(hyperlink.get("type") or "")
    if h_type == "customshow":
        show_entry: Mapping[str, Any] | None = None
        if hyperlink.get("id") is not None:
            show_entry = custom_shows.get(str(hyperlink["id"]))
        if show_entry is None and hyperlink.get("name"):
            target_name = str(hyperlink["name"]).strip().lower()
            for candidate in custom_shows.values():
                if str(candidate.get("name") or "").strip().lower() == target_name:
                    show_entry = candidate
                    break
        label = str(
            hyperlink.get("name")
            or (show_entry.get("name") if show_entry else None)
            or f"Custom Show #{hyperlink.get('id', '?')}"
        )
        if show_entry is not None:
            nums = show_entry.get("slide_numbers") or []
            for num in nums:
                if isinstance(num, int) and num in available_slide_numbers:
                    return num, None, f"Show: {label} (Slide {num})"
        return None, None, f"Show: {label}"

    if h_type == "slide":
        slide_num = hyperlink.get("slide_number")
        if isinstance(slide_num, int):
            target = slide_num if slide_num in available_slide_numbers else None
            return target, None, f"Slide {slide_num}"

    if h_type == "url":
        raw_url = str(hyperlink.get("url") or "").strip()
        if raw_url.startswith(("https://", "http://")):
            return None, raw_url, raw_url

    action = hyperlink.get("action")
    if isinstance(action, str) and action:
        return None, None, f"Action: {action}"
    return None, None, None


def _build_scripture_badge_label(el: Mapping[str, Any]) -> str | None:
    """Build a concise scripture inspection badge summary when ``is_scripture`` is set."""
    if not el.get("is_scripture") and not el.get("scripture"):
        return None
    parts: list[str] = ["Scripture"]
    meta = el.get("scripture")
    if isinstance(meta, Mapping):
        title = meta.get("title")
        version = meta.get("version")
        scale = meta.get("scale")
        if title:
            title_part = str(title)
            if version:
                title_part += f" ({version})"
            parts.append(title_part)
        elif version:
            parts.append(str(version))
        if scale:
            parts.append(f"scale:{scale}")
        overlay = meta.get("overlay_hint")
        if isinstance(overlay, Mapping) and overlay.get("role"):
            parts.append(f"overlay:{overlay['role']}")
        pens = meta.get("pens")
        if isinstance(pens, list) and pens:
            parts.append(f"{len(pens)} pen{'s' if len(pens) != 1 else ''}")
    return " · ".join(parts)


def _build_element_data_attrs(
    el: Mapping[str, Any],
    *,
    custom_shows: Mapping[str, Mapping[str, Any]],
    available_slide_numbers: set[int],
) -> tuple[str, list[str], str | None]:
    """Build HTML ``data-*`` attributes, extra CSS classes, and scripture badge text."""
    uid = el["_uid"]
    step = el["_step"]
    exit_step = el["_exit_step"]
    shape_id = el.get("_shape_id")
    shape_name = str(el.get("shape_name") or "")
    shape_type = str(el.get("shape_type") or "")
    layout = _as_mapping(el.get("layout"))
    rot = _as_float(layout.get("rotation"), 0.0)

    attrs: list[str] = [
        f'data-uid="{uid}"',
        f'data-step="{step}"',
        f'data-shape-name="{html.escape(shape_name, quote=True)}"',
        f'data-shape-type="{html.escape(shape_type, quote=True)}"',
    ]
    if shape_id is not None:
        attrs.append(f'data-shape-id="{html.escape(shape_id, quote=True)}"')
    if exit_step is not None:
        attrs.append(f'data-exit-step="{exit_step}"')
    if rot:
        attrs.append(f'data-base-rotate="{rot:g}"')

    mp = el.get("motion_path")
    if isinstance(mp, Mapping):
        dx = _as_float(mp.get("dx"), 0.0)
        dy = _as_float(mp.get("dy"), 0.0)
        dur = int(_as_float(mp.get("duration"), 500.0))
        easing = str(mp.get("easing") or "ease-in-out")
        attrs.append(f'data-motion-step="{step}"')
        attrs.append(f'data-motion-dx="{dx:g}"')
        attrs.append(f'data-motion-dy="{dy:g}"')
        attrs.append(f'data-motion-duration="{dur}"')
        attrs.append(f'data-motion-easing="{html.escape(easing, quote=True)}"')

    classes: list[str] = []
    target_slide, ext_url, link_label = _resolve_hyperlink_target(
        el.get("hyperlink") if isinstance(el.get("hyperlink"), Mapping) else None,
        custom_shows=custom_shows,
        available_slide_numbers=available_slide_numbers,
    )
    if link_label is not None:
        classes.append("has-link")
        attrs.append(f'data-link-label="{html.escape(link_label, quote=True)}"')
    if target_slide is not None:
        classes.append("is-clickable-link")
        attrs.append(f'data-link-slide="{target_slide}"')
    if ext_url is not None:
        classes.append("is-clickable-link")
        attrs.append(f'data-link-url="{html.escape(ext_url, quote=True)}"')

    scripture_badge = _build_scripture_badge_label(el)
    if scripture_badge is not None:
        classes.append("is-scripture")
        attrs.append(f'data-scripture-badge="{html.escape(scripture_badge, quote=True)}"')

    tooltip_parts: list[str] = []
    if shape_id is not None:
        tooltip_parts.append(f"#{shape_id}")
    if shape_name:
        tooltip_parts.append(shape_name)
    if shape_type:
        tooltip_parts.append(f"({shape_type})")
    tooltip_parts.append(f"step {step}" if step > 0 else "static")
    if exit_step is not None:
        tooltip_parts.append(f"exit {exit_step}")
    if link_label:
        tooltip_parts.append(f"→ {link_label}")
    attrs.append(f'title="{html.escape(" ".join(tooltip_parts), quote=True)}"')

    return " ".join(attrs), classes, scripture_badge


def _render_paragraphs_html(
    paragraphs: Sequence[Mapping[str, Any]],
    block_font: Mapping[str, Any],
) -> str:
    """Render mixed-style ``paragraphs`` and inline ``runs`` with block-level font fallbacks."""
    block_align = str(block_font.get("align") or "center")
    block_size = block_font.get("font_size")
    block_font_name = block_font.get("font_name")
    block_bold = block_font.get("bold")
    block_italic = block_font.get("italic")
    block_underline = block_font.get("underline")
    block_color = _safe_css_color(block_font.get("color"), _DEFAULT_TEXT_COLOR)

    rendered_paras: list[str] = []
    for para in paragraphs:
        if not isinstance(para, Mapping):
            continue
        para_align = str(para.get("align") or block_align)
        if para_align not in ("left", "center", "right", "justify"):
            para_align = "center"
        runs = para.get("runs")
        if not isinstance(runs, list) or not runs:
            rendered_paras.append(f'<div class="para" style="text-align:{para_align};"><br></div>')
            continue

        run_parts: list[str] = []
        para_run_sizes: list[float] = []
        para_script_sizes: list[float] = []
        for run in runs:
            if not isinstance(run, Mapping):
                continue
            raw_text = str(run.get("text") or "")
            escaped = html.escape(raw_text, quote=False).replace("\n", "<br>")

            is_sup = run.get("superscript") is True
            is_sub = run.get("subscript") is True
            is_script = is_sup or is_sub

            run_styles: list[str] = []
            eff_size = run.get("font_size") if run.get("font_size") is not None else block_size
            if eff_size is not None:
                size_px = _as_float(eff_size)
                if is_script:
                    scaled_px = round(size_px * 0.65, 2)
                    run_styles.append(f"font-size:{scaled_px:g}px")
                    para_script_sizes.append(scaled_px)
                else:
                    run_styles.append(f"font-size:{size_px:g}px")
                    para_run_sizes.append(size_px)

            eff_font_name = (
                run.get("font_name") if run.get("font_name") is not None else block_font_name
            )
            family_css, single_weight = _resolve_font_family(
                str(eff_font_name) if eff_font_name is not None else None
            )
            if family_css:
                run_styles.append(f"font-family:{family_css}")

            eff_bold = run.get("bold") if run.get("bold") is not None else block_bold
            if single_weight:
                run_styles.append("font-weight:400")
            elif eff_bold is True:
                run_styles.append("font-weight:700")
            elif eff_bold is False:
                run_styles.append("font-weight:400")

            eff_italic = run.get("italic") if run.get("italic") is not None else block_italic
            if eff_italic is True:
                run_styles.append("font-style:italic")
            elif eff_italic is False:
                run_styles.append("font-style:normal")

            eff_underline = (
                run.get("underline") if run.get("underline") is not None else block_underline
            )
            if eff_underline is True:
                run_styles.append("text-decoration:underline")
            elif eff_underline is False:
                run_styles.append("text-decoration:none")

            eff_color = _safe_css_color(run.get("color"), block_color)
            if eff_color:
                run_styles.append(f"color:{eff_color}")

            style_attr = f' style="{";".join(run_styles)};"' if run_styles else ""
            if is_sup:
                tag = "sup"
            elif is_sub:
                tag = "sub"
            else:
                tag = "span"
            run_parts.append(f'<{tag} class="run"{style_attr}>{escaped}</{tag}>')

        para_styles = [f"text-align:{para_align}"]
        if para_run_sizes:
            para_styles.append(f"font-size:{max(para_run_sizes):g}px")
        elif para_script_sizes:
            para_styles.append(f"font-size:{max(para_script_sizes):g}px")
        elif block_size is not None:
            para_styles.append(f"font-size:{_as_float(block_size):g}px")
        rendered_paras.append(
            f'<div class="para" style="{";".join(para_styles)};">{"".join(run_parts)}</div>'
        )
    return "".join(rendered_paras)


def _render_arc_element(
    el: Mapping[str, Any],
    data_attrs: str,
    extra_classes: list[str],
    z: int,
) -> str:
    arc = el["arc_path"]
    x1 = _as_float(arc["from"].get("x"))
    y1 = _as_float(arc["from"].get("y"))
    x2 = _as_float(arc["to"].get("x"))
    y2 = _as_float(arc["to"].get("y"))
    curve = _as_float(arc.get("curve"), -50.0)
    shift = _as_float(arc.get("shift"), 0.0)
    large_arc = bool(arc.get("large_arc"))

    line_spec = _as_mapping(el.get("line"))
    line_color = _safe_css_color(line_spec.get("color"))
    fill_color = _safe_css_color(el.get("fill"))
    color = line_color or fill_color or _DEFAULT_TEXT_COLOR
    sw = max(1.0, _as_float(line_spec.get("width"), 3.0))
    dash = _dash_array(line_spec.get("dash"), sw)
    dash_attr = f' stroke-dasharray="{dash}"' if dash else ""
    linecap = str(line_spec.get("linecap") or "round")
    linejoin = str(line_spec.get("linejoin") or "round")

    chord = math.hypot(x2 - x1, y2 - y1)
    use_elliptical = False
    eff_rx = 0.0
    eff_ry = 0.0
    large_arc_flag = 0
    sweep_flag = 1 if curve >= 0.0 else 0

    if large_arc:
        raw_rx = arc.get("rx")
        raw_ry = arc.get("ry")
        if raw_rx is not None and raw_ry is not None:
            eff_rx, eff_ry = abs(_as_float(raw_rx)), abs(_as_float(raw_ry))
        elif raw_rx is not None:
            eff_rx = eff_ry = abs(_as_float(raw_rx))
        elif raw_ry is not None:
            eff_rx = eff_ry = abs(_as_float(raw_ry))
        else:
            h = abs(curve)
            eff_rx = eff_ry = (
                (chord * chord + 4.0 * h * h) / (8.0 * h) if h > 0.0 else chord / 2.0
            )
        large_arc_flag = (
            1
            if (raw_rx is not None or raw_ry is not None)
            else (1 if abs(curve) > chord / 2.0 else 0)
        )
        use_elliptical = eff_rx > 0.0 and eff_ry > 0.0

    if use_elliptical:
        rx, ry, _cx, _cy, theta1, dtheta = _compute_elliptical_arc_params(
            x1, y1, x2, y2, eff_rx, eff_ry, large_arc_flag, sweep_flag
        )
        path_d = (
            f"M {x1:.2f},{y1:.2f} A {eff_rx:.2f} {eff_ry:.2f} 0 "
            f"{large_arc_flag} {sweep_flag} {x2:.2f},{y2:.2f}"
        )
        end_theta = theta1 + dtheta
        etx, ety = -rx * math.sin(end_theta), ry * math.cos(end_theta)
        end_angle = math.atan2(-ety, -etx) if sweep_flag == 0 else math.atan2(ety, etx)
        stx, sty = -rx * math.sin(theta1), ry * math.cos(theta1)
        start_angle = math.atan2(sty, stx) if sweep_flag == 0 else math.atan2(-sty, -stx)
    else:
        cx, cy = _compute_quad_control_point(x1, y1, x2, y2, curve, shift)
        path_d = f"M {x1:.2f},{y1:.2f} Q {cx:.2f},{cy:.2f} {x2:.2f},{y2:.2f}"
        end_angle = math.atan2(y2 - cy, x2 - cx)
        start_angle = math.atan2(y1 - cy, x1 - cx)

    parts: list[str] = [
        f'<path d="{path_d}" fill="none" stroke="{color}" stroke-width="{sw:.2f}" '
        f'stroke-linecap="{linecap}" stroke-linejoin="{linejoin}"{dash_attr} />'
    ]
    arrow_ends = _as_mapping(el.get("arrow_ends"))
    head_size = (
        _as_float(arrow_ends.get("head_size")) if arrow_ends.get("head_size") is not None else None
    )
    tail_end = arrow_ends.get("tailEnd")
    head_end = arrow_ends.get("headEnd")
    if isinstance(tail_end, str) and tail_end and tail_end != "none":
        ah, _ = _arrowhead_svg(x2, y2, end_angle, sw, tail_end, color, head_size)
        parts.append(ah)
    if isinstance(head_end, str) and head_end and head_end != "none":
        ah, _ = _arrowhead_svg(x1, y1, start_angle, sw, head_end, color, head_size)
        parts.append(ah)

    start_marker = el.get("start_marker")
    if isinstance(start_marker, dict):
        parts.append(_circle_marker_svg(x1, y1, start_marker, color))
    end_marker = el.get("end_marker")
    if isinstance(end_marker, dict):
        parts.append(_circle_marker_svg(x2, y2, end_marker, color))

    cls = " ".join(["el", "el-svg", "el-arc", *extra_classes])
    return (
        f'<svg class="{cls}" {data_attrs} viewBox="0 0 {CANVAS_WIDTH} {CANVAS_HEIGHT}" '
        f'style="position:absolute;left:0;top:0;width:{CANVAS_WIDTH}px;'
        f'height:{CANVAS_HEIGHT}px;z-index:{z};overflow:visible;pointer-events:none;">'
        + "".join(parts)
        + "</svg>"
    )


def _render_line_element(
    el: Mapping[str, Any],
    data_attrs: str,
    extra_classes: list[str],
    z: int,
    w: float,
    h: float,
) -> str:
    ep = el["line_endpoints"]
    x1 = _as_float(ep["from"].get("x"))
    y1 = _as_float(ep["from"].get("y"))
    x2 = _as_float(ep["to"].get("x"))
    y2 = _as_float(ep["to"].get("y"))

    shape_type = str(el.get("shape_type") or "")
    preset = str(el.get("preset_geometry") or "")
    is_block_arrow = shape_type == "arrow" or preset.endswith("Arrow")

    line_spec = _as_mapping(el.get("line"))
    line_color = _safe_css_color(line_spec.get("color"))
    fill_color = _safe_css_color(el.get("fill"))
    color = line_color or fill_color or _DEFAULT_TEXT_COLOR
    if line_color and line_spec.get("width") is not None:
        sw = max(1.0, _as_float(line_spec.get("width"), 2.0))
    elif is_block_arrow:
        sw = max(6.0, min(max(w, 12.0), max(h, 12.0)) * 0.34)
    else:
        sw = max(1.0, _as_float(line_spec.get("width"), 2.0))

    linecap = str(line_spec.get("linecap") or "butt")
    linejoin = str(line_spec.get("linejoin") or "round")
    dx, dy = x2 - x1, y2 - y1
    length = math.hypot(dx, dy)
    angle = math.atan2(dy, dx) if length > 0.0 else 0.0
    ux, uy = (dx / length, dy / length) if length > 0.0 else (1.0, 0.0)

    arrow_ends = _as_mapping(el.get("arrow_ends"))
    head_size = (
        _as_float(arrow_ends.get("head_size")) if arrow_ends.get("head_size") is not None else None
    )
    tail_end = arrow_ends.get("tailEnd")
    head_end = arrow_ends.get("headEnd")

    pull_end = 0.0
    pull_start = 0.0
    parts: list[str] = []
    if isinstance(tail_end, str) and tail_end and tail_end != "none":
        ah, pull = _arrowhead_svg(x2, y2, angle, sw, tail_end, color, head_size)
        parts.append(ah)
        pull_end = min(pull, length * 0.75)
    if isinstance(head_end, str) and head_end and head_end != "none":
        ah, pull = _arrowhead_svg(x1, y1, angle + math.pi, sw, head_end, color, head_size)
        parts.append(ah)
        pull_start = min(pull, length * 0.75)

    sx1, sy1 = x1 + ux * pull_start, y1 + uy * pull_start
    sx2, sy2 = x2 - ux * pull_end, y2 - uy * pull_end
    dash = _dash_array(line_spec.get("dash"), sw)
    dash_attr = f' stroke-dasharray="{dash}"' if dash else ""
    shaft = (
        f'<line x1="{sx1:.2f}" y1="{sy1:.2f}" x2="{sx2:.2f}" y2="{sy2:.2f}" '
        f'stroke="{color}" stroke-width="{sw:.2f}" '
        f'stroke-linecap="{linecap}" stroke-linejoin="{linejoin}"{dash_attr} />'
    )

    markers: list[str] = []
    start_marker = el.get("start_marker")
    if isinstance(start_marker, dict):
        markers.append(_circle_marker_svg(x1, y1, start_marker, color))
    end_marker = el.get("end_marker")
    if isinstance(end_marker, dict):
        markers.append(_circle_marker_svg(x2, y2, end_marker, color))

    cls = " ".join(["el", "el-svg", "el-line", *extra_classes])
    return (
        f'<svg class="{cls}" {data_attrs} viewBox="0 0 {CANVAS_WIDTH} {CANVAS_HEIGHT}" '
        f'style="position:absolute;left:0;top:0;width:{CANVAS_WIDTH}px;'
        f'height:{CANVAS_HEIGHT}px;z-index:{z};overflow:visible;pointer-events:none;">'
        + shaft
        + "".join(parts)
        + "".join(markers)
        + "</svg>"
    )


def _render_table_element(
    el: Mapping[str, Any],
    data_attrs: str,
    extra_classes: list[str],
    x: float,
    y: float,
    w: float,
    h: float,
    rot: float,
    z: int,
) -> str:
    table = el["table"]
    col_widths = table.get("col_widths") or []
    row_heights = table.get("row_heights") or []
    cells = table.get("cells") or []

    colgroup_parts: list[str] = []
    for cw in col_widths:
        if cw is not None:
            colgroup_parts.append(f'<col style="width:{_as_float(cw):.2f}px;" />')
        else:
            colgroup_parts.append("<col />")
    colgroup_html = f"<colgroup>{''.join(colgroup_parts)}</colgroup>" if colgroup_parts else ""

    row_parts: list[str] = []
    for r_idx, row in enumerate(cells):
        if not isinstance(row, list):
            continue
        rh = row_heights[r_idx] if r_idx < len(row_heights) else None
        tr_style = f' style="height:{_as_float(rh):.2f}px;"' if rh is not None else ""
        td_parts: list[str] = []
        for cell in row:
            if not isinstance(cell, Mapping):
                continue
            if cell.get("h_merge") or cell.get("v_merge"):
                continue

            td_attrs: list[str] = []
            col_span = cell.get("col_span")
            row_span = cell.get("row_span")
            if isinstance(col_span, int) and col_span > 1:
                td_attrs.append(f'colspan="{col_span}"')
            if isinstance(row_span, int) and row_span > 1:
                td_attrs.append(f'rowspan="{row_span}"')

            td_styles: list[str] = ["padding:3px 5px", "box-sizing:border-box"]
            fill = _safe_css_color(cell.get("fill"))
            if fill:
                td_styles.append(f"background-color:{fill}")

            borders = cell.get("borders")
            if isinstance(borders, Mapping):
                for side in ("top", "right", "bottom", "left"):
                    spec = borders.get(side)
                    if isinstance(spec, Mapping):
                        b_color = _safe_css_color(spec.get("color"))
                        if b_color:
                            bw = max(1.0, _as_float(spec.get("width"), 1.0))
                            b_style = _css_border_style(spec.get("dash"))
                            td_styles.append(f"border-{side}:{bw:.2f}px {b_style} {b_color}")

            font = _as_mapping(cell.get("font"))
            align = str(font.get("align") or "left")
            v_align = str(font.get("v_align") or "middle")
            td_styles.append(f"text-align:{align}")
            td_styles.append(f"vertical-align:{v_align}")
            if font.get("font_size") is not None:
                td_styles.append(f"font-size:{_as_float(font['font_size']):g}px")
            family_css, single_weight = _resolve_font_family(
                str(font["font_name"]) if font.get("font_name") else None
            )
            if family_css:
                td_styles.append(f"font-family:{family_css}")
            if font.get("bold") and not single_weight:
                td_styles.append("font-weight:700")
            if font.get("italic"):
                td_styles.append("font-style:italic")
            if font.get("underline"):
                td_styles.append("text-decoration:underline")
            td_styles.append(f"color:{_safe_css_color(font.get('color'), _DEFAULT_TEXT_COLOR)}")

            cell_paragraphs = cell.get("paragraphs")
            if isinstance(cell_paragraphs, list) and cell_paragraphs:
                cell_html = _render_paragraphs_html(cell_paragraphs, font)
            else:
                cell_html = _sanitize_inline_html(str(cell.get("text") or ""))

            attr_str = (" " + " ".join(td_attrs)) if td_attrs else ""
            td_parts.append(f'<td{attr_str} style="{";".join(td_styles)};">{cell_html}</td>')

        row_parts.append(f"<tr{tr_style}>{''.join(td_parts)}</tr>")

    tf = f"transform:rotate({rot:g}deg);" if rot else ""
    cls = " ".join(["el", "el-table-wrap", *extra_classes])
    return (
        f'<div class="{cls}" {data_attrs} '
        f'style="position:absolute;left:{x:.2f}px;top:{y:.2f}px;width:{w:.2f}px;'
        f'height:{h:.2f}px;z-index:{z};{tf}">'
        f'<table class="el-table">{colgroup_html}<tbody>{"".join(row_parts)}</tbody></table>'
        f"</div>"
    )


def _resolve_box_font_size(el: Mapping[str, Any], font: Mapping[str, Any]) -> float | None:
    """Resolve effective block font size in px, falling back to scripture scale when omitted."""
    if font.get("font_size") is not None:
        return _as_float(font["font_size"])
    scripture_meta = el.get("scripture")
    if el.get("is_scripture") or isinstance(scripture_meta, Mapping):
        scale = scripture_meta.get("scale") if isinstance(scripture_meta, Mapping) else None
        if isinstance(scale, str):
            return _SCRIPTURE_SCALE_FONT_SIZES.get(scale.lower(), _DEFAULT_SCRIPTURE_FONT_SIZE)
        return _DEFAULT_SCRIPTURE_FONT_SIZE
    return None


def _render_box_text_content(el: Mapping[str, Any], font: Mapping[str, Any]) -> tuple[str, bool]:
    """Return ``(inner_html, uses_paragraphs)`` for a box or text shape."""
    paragraphs = el.get("paragraphs")
    if isinstance(paragraphs, list) and paragraphs:
        return _render_paragraphs_html(paragraphs, font), True
    raw_text = str(el.get("text") or "")
    if not raw_text:
        return "", False
    return _sanitize_inline_html(raw_text), False


def _render_element_html(
    el: Mapping[str, Any],
    *,
    media_uris: Mapping[str, str],
    custom_shows: Mapping[str, Mapping[str, Any]],
    available_slide_numbers: set[int],
) -> str:
    """Render one normalized slide element into positioned HTML or inline SVG."""
    layout = el.get("layout")
    if not isinstance(layout, Mapping):
        return ""

    x = _as_float(layout.get("x"))
    y = _as_float(layout.get("y"))
    w = _as_float(layout.get("width"))
    h = _as_float(layout.get("height"))
    rot = _as_float(layout.get("rotation"))
    z = int(el["_z"])
    shape_type = str(el.get("shape_type") or "")
    preset = str(el.get("preset_geometry") or "")

    data_attrs, extra_classes, scripture_badge = _build_element_data_attrs(
        el,
        custom_shows=custom_shows,
        available_slide_numbers=available_slide_numbers,
    )

    # 1. Tables
    if isinstance(el.get("table"), Mapping):
        return _render_table_element(el, data_attrs, extra_classes, x, y, w, h, rot, z)

    # 2. Pictures
    if el.get("image"):
        image_name = str(el["image"])
        uri = _resolve_media_uri(image_name, media_uris)
        line_spec = _as_mapping(el.get("line"))
        line_color = _safe_css_color(line_spec.get("color"))
        fit = str(el.get("fit") or "fill")
        if fit not in ("cover", "contain", "fill"):
            fit = "fill"
        styles = [
            "position:absolute",
            f"left:{x:.2f}px",
            f"top:{y:.2f}px",
            f"width:{w:.2f}px",
            f"height:{h:.2f}px",
            f"z-index:{z}",
            "box-sizing:border-box",
        ]
        if rot:
            styles.append(f"transform:rotate({rot:g}deg)")
        if line_color:
            bw = max(1.0, _as_float(line_spec.get("width"), 1.0))
            b_style = _css_border_style(line_spec.get("dash"))
            styles.append(f"border:{bw:.2f}px {b_style} {line_color}")
        cls = " ".join(["el", "el-pic", *extra_classes])
        alt = html.escape(str(el.get("description") or image_name), quote=True)
        if uri:
            return (
                f'<div class="{cls}" {data_attrs} style="{";".join(styles)};">'
                f'<img src="{uri}" alt="{alt}" '
                f'style="width:100%;height:100%;display:block;object-fit:{fit};" />'
                f"</div>"
            )
        styles.extend(
            [
                "background:rgba(56,189,248,0.18)",
                "border:1px dashed #0284c7",
                "display:flex",
                "align-items:center",
                "justify-content:center",
                "font-size:11px",
                "color:#0369a1",
            ]
        )
        return (
            f'<div class="{cls} el-pic-missing" {data_attrs} style="{";".join(styles)};">'
            f"[IMG: {html.escape(image_name)}]"
            f"</div>"
        )

    # 3. Curved arc_path connectors
    arc = el.get("arc_path")
    if isinstance(arc, Mapping) and isinstance(arc.get("from"), Mapping) and isinstance(
        arc.get("to"), Mapping
    ):
        return _render_arc_element(el, data_attrs, extra_classes, z)

    # 4. Straight / diagonal line_endpoints (connectors, lines, block arrows)
    ep = el.get("line_endpoints")
    has_text_content = bool(el.get("text")) or bool(el.get("paragraphs"))
    if (
        isinstance(ep, Mapping)
        and isinstance(ep.get("from"), Mapping)
        and isinstance(ep.get("to"), Mapping)
        and not has_text_content
    ):
        return _render_line_element(el, data_attrs, extra_classes, z, w, h)

    line_spec = _as_mapping(el.get("line"))
    line_color = _safe_css_color(line_spec.get("color"))
    fill_color = _safe_css_color(el.get("fill"))

    # 5. Freeform svg_path shapes
    svg_path = el.get("svg_path")
    if isinstance(svg_path, str) and svg_path.strip() and not has_text_content:
        fill_val = fill_color or "none"
        stroke_val = line_color or "none"
        sw = max(1.0, _as_float(line_spec.get("width"), 1.0)) if line_color else 0.0
        dash = _dash_array(line_spec.get("dash"), sw) if line_color else None
        dash_attr = f' stroke-dasharray="{dash}"' if dash else ""
        linejoin = str(line_spec.get("linejoin") or "round")
        tf = f"transform:rotate({rot:g}deg);" if rot else ""
        cls = " ".join(["el", "el-freeform", *extra_classes])
        return (
            f'<svg class="{cls}" {data_attrs} viewBox="0 0 {max(w, 1.0):.2f} {max(h, 1.0):.2f}" '
            f'style="position:absolute;left:{x:.2f}px;top:{y:.2f}px;width:{w:.2f}px;'
            f'height:{h:.2f}px;z-index:{z};overflow:visible;pointer-events:none;{tf}">'
            f'<path d="{html.escape(svg_path, quote=True)}" fill="{fill_val}" '
            f'stroke="{stroke_val}" stroke-width="{sw:.2f}" stroke-linejoin="{linejoin}"'
            f"{dash_attr} />"
            f"</svg>"
        )

    # 6. Polygon points shapes
    poly_points = el.get("polygon_points")
    if isinstance(poly_points, list) and poly_points and not has_text_content:
        coords = [
            f"{_as_float(pt.get('x')):.2f},{_as_float(pt.get('y')):.2f}"
            for pt in poly_points
            if isinstance(pt, Mapping)
        ]
        if coords:
            fill_val = fill_color or "none"
            stroke_val = line_color or "none"
            sw = max(1.0, _as_float(line_spec.get("width"), 1.0)) if line_color else 0.0
            dash = _dash_array(line_spec.get("dash"), sw) if line_color else None
            dash_attr = f' stroke-dasharray="{dash}"' if dash else ""
            cls = " ".join(["el", "el-svg", "el-polygon", *extra_classes])
            return (
                f'<svg class="{cls}" {data_attrs} viewBox="0 0 {CANVAS_WIDTH} {CANVAS_HEIGHT}" '
                f'style="position:absolute;left:0;top:0;width:{CANVAS_WIDTH}px;'
                f'height:{CANVAS_HEIGHT}px;z-index:{z};overflow:visible;pointer-events:none;">'
                f'<polygon points="{" ".join(coords)}" fill="{fill_val}" stroke="{stroke_val}" '
                f'stroke-width="{sw:.2f}"{dash_attr} />'
                f"</svg>"
            )

    # 7. Textless ellipse / oval shapes
    is_oval = preset == "ellipse" or "oval" in shape_type.lower()
    if is_oval and not has_text_content:
        fill_val = fill_color or "none"
        stroke_val = line_color or "none"
        sw = max(1.0, _as_float(line_spec.get("width"), 1.0)) if line_color else 0.0
        dash = _dash_array(line_spec.get("dash"), sw) if line_color else None
        dash_attr = f' stroke-dasharray="{dash}"' if dash else ""
        cx, cy = w / 2.0, h / 2.0
        rx, ry = max(0.5, w / 2.0), max(0.5, h / 2.0)
        tf = f"transform:rotate({rot:g}deg);" if rot else ""
        cls = " ".join(["el", "el-oval", *extra_classes])
        return (
            f'<svg class="{cls}" {data_attrs} viewBox="0 0 {max(w, 1.0):.2f} {max(h, 1.0):.2f}" '
            f'style="position:absolute;left:{x:.2f}px;top:{y:.2f}px;width:{w:.2f}px;'
            f'height:{h:.2f}px;z-index:{z};overflow:visible;pointer-events:none;{tf}">'
            f'<ellipse cx="{cx:.2f}" cy="{cy:.2f}" rx="{rx:.2f}" ry="{ry:.2f}" '
            f'fill="{fill_val}" stroke="{stroke_val}" stroke-width="{sw:.2f}"{dash_attr} />'
            f"</svg>"
        )

    # 8. Rectangles, roundRects, text boxes, and shapes with text
    font = _as_mapping(el.get("font"))
    resolved_font_size = _resolve_box_font_size(el, font)
    effective_font = (
        {**font, "font_size": resolved_font_size}
        if resolved_font_size is not None and font.get("font_size") is None
        else font
    )
    inner_html, uses_paragraphs = _render_box_text_content(el, effective_font)

    h_align = str(font.get("align") or "center")
    v_align = str(font.get("v_align") or "top")
    justify_map = {
        "left": "flex-start",
        "center": "center",
        "right": "flex-end",
        "justify": "flex-start",
    }
    align_map = {"top": "flex-start", "middle": "center", "bottom": "flex-end"}

    styles = [
        "position:absolute",
        f"left:{x:.2f}px",
        f"top:{y:.2f}px",
        f"width:{w:.2f}px",
        f"height:{h:.2f}px",
        f"z-index:{z}",
        "display:flex",
        "box-sizing:border-box",
        "overflow:visible",
        f"text-align:{h_align}",
    ]
    if uses_paragraphs:
        styles.append("flex-direction:column")
        styles.append(f"justify-content:{align_map.get(v_align, 'flex-start')}")
        styles.append("align-items:stretch")
    else:
        styles.append(f"justify-content:{justify_map.get(h_align, 'center')}")
        styles.append(f"align-items:{align_map.get(v_align, 'flex-start')}")
        styles.append(f"align-content:{align_map.get(v_align, 'flex-start')}")

    if rot:
        styles.append(f"transform:rotate({rot:g}deg)")
    if is_oval:
        styles.append("border-radius:50%")
    elif el.get("corner_radius") is not None:
        styles.append(f"border-radius:{_as_float(el.get('corner_radius')):g}px")
    elif preset == "roundRect" or "round" in shape_type.lower():
        styles.append(f"border-radius:{min(w, h) * 0.16:.1f}px")

    if fill_color:
        styles.append(f"background-color:{fill_color}")

    # Apply borders: ignore borderless `line` entries without `color`.
    rect_stroke = el.get("rect_stroke")
    applied_rect_stroke = False
    if isinstance(rect_stroke, Mapping):
        base_color = _safe_css_color(rect_stroke.get("color"))
        base_w = max(1.0, _as_float(rect_stroke.get("width"), 1.0))
        base_style = _css_border_style(rect_stroke.get("dash"))
        if base_color:
            styles.append(f"border:{base_w:.2f}px {base_style} {base_color}")
            applied_rect_stroke = True
        for side in ("top", "right", "bottom", "left"):
            side_spec = rect_stroke.get(side)
            if isinstance(side_spec, Mapping):
                sc = _safe_css_color(side_spec.get("color"))
                if sc:
                    sw = max(1.0, _as_float(side_spec.get("width"), base_w))
                    ss = _css_border_style(side_spec.get("dash"))
                    styles.append(f"border-{side}:{sw:.2f}px {ss} {sc}")
                    applied_rect_stroke = True

    if not applied_rect_stroke and line_color:
        bw = max(1.0, _as_float(line_spec.get("width"), 1.0))
        b_style = _css_border_style(line_spec.get("dash"))
        styles.append(f"border:{bw:.2f}px {b_style} {line_color}")

    padding = layout.get("padding")
    if padding is not None:
        styles.append(f"padding:{_as_float(padding):g}px")

    has_inline_flow = bool(inner_html and _INLINE_FLOW_TAG_RE.search(inner_html))
    if font.get("word_wrap") is False:
        wrap = False
    else:
        wrap = bool(font.get("wrap")) or uses_paragraphs or has_inline_flow
    if wrap:
        styles.append("white-space:pre-wrap")
        styles.append("overflow-wrap:normal")
    else:
        styles.append("white-space:nowrap")

    if resolved_font_size is not None:
        styles.append(f"font-size:{resolved_font_size:g}px")
    family_css, single_weight = _resolve_font_family(
        str(font["font_name"]) if font.get("font_name") else None
    )
    if family_css:
        styles.append(f"font-family:{family_css}")
    if single_weight:
        styles.append("font-weight:400")
    elif font.get("bold") is True:
        styles.append("font-weight:700")
    if font.get("italic") is True:
        styles.append("font-style:italic")
    if font.get("underline") is True:
        styles.append("text-decoration:underline")
    styles.append(f"color:{_safe_css_color(font.get('color'), _DEFAULT_TEXT_COLOR)}")
    if inner_html:
        styles.append("line-height:1.15")

    badge_html = ""
    if scripture_badge is not None:
        badge_html = (
            f'<span class="scripture-badge">{html.escape(scripture_badge)}</span>'
        )

    if uses_paragraphs:
        content_html = inner_html
    elif inner_html and (wrap or has_inline_flow):
        content_html = f'<span class="wrap-content">{inner_html}</span>'
    else:
        content_html = inner_html
    cls = " ".join(["el", "el-box", *extra_classes])
    return (
        f'<div class="{cls}" {data_attrs} style="{";".join(styles)};">'
        f"{badge_html}{content_html}</div>"
    )


def _collect_slides(
    mbs_data: Mapping[str, Any],
    *,
    slide_numbers: Sequence[int] | None,
    include_linked: bool,
) -> list[dict[str, Any]]:
    """Collect ordered visible and optional linked slides with custom-show labels."""
    custom_shows = mbs_data.get("custom_shows")
    shows_by_slide: dict[int, list[str]] = {}
    if isinstance(custom_shows, Mapping):
        for _key, show in sorted(custom_shows.items(), key=_numeric_key_sort):
            if not isinstance(show, Mapping):
                continue
            show_name = str(show.get("name") or f"Show #{show.get('id', '?')}")
            for snum in show.get("slide_numbers") or []:
                if isinstance(snum, int):
                    shows_by_slide.setdefault(snum, []).append(show_name)

    collected: list[dict[str, Any]] = []
    seen_numbers: set[int] = set()

    for idx, slide in enumerate(mbs_data.get("slides") or []):
        if not isinstance(slide, Mapping):
            continue
        snum = int(slide.get("slide_number", idx + 1))
        collected.append(
            {
                "slide_number": snum,
                "is_linked": False,
                "custom_shows": shows_by_slide.get(snum, []),
                "slide": slide,
            }
        )
        seen_numbers.add(snum)

    if include_linked and isinstance(mbs_data.get("linked_slides"), Mapping):
        for key, slide in sorted(mbs_data["linked_slides"].items(), key=_numeric_key_sort):
            if not isinstance(slide, Mapping):
                continue
            fallback_num = int(key) if key.isdigit() else len(collected) + 1
            snum = int(slide.get("slide_number", fallback_num))
            if snum in seen_numbers:
                continue
            collected.append(
                {
                    "slide_number": snum,
                    "is_linked": True,
                    "custom_shows": shows_by_slide.get(snum, []),
                    "slide": slide,
                }
            )
            seen_numbers.add(snum)

    if slide_numbers is not None:
        wanted = set(slide_numbers)
        filtered = [item for item in collected if item["slide_number"] in wanted]
        if not filtered:
            requested = ", ".join(str(n) for n in slide_numbers)
            raise ValueError(f"Requested slide number(s) not found in deck: {requested}")
        return filtered

    return collected


def _render_slide_layer(
    entry: Mapping[str, Any],
    *,
    deck: Mapping[str, Any],
    media_uris: Mapping[str, str],
    custom_shows: Mapping[str, Mapping[str, Any]],
    available_slide_numbers: set[int],
) -> tuple[str, int]:
    """Render a single slide into a 960x540 ``.slide-layer`` container."""
    slide = entry["slide"]
    snum = int(entry["slide_number"])
    bg_color = _resolve_slide_background_color(deck, slide)

    bg_img_html = ""
    bg = slide.get("background")
    if isinstance(bg, Mapping) and bg.get("image"):
        bg_uri = _resolve_media_uri(str(bg["image"]), media_uris)
        bg_fit = str(bg.get("fit") or "cover")
        if bg_fit not in ("cover", "contain", "fill"):
            bg_fit = "cover"
        if bg_uri:
            alt = html.escape(str(bg.get("alt") or bg["image"]), quote=True)
            bg_img_html = (
                f'<img class="slide-bg-image" src="{bg_uri}" alt="{alt}" '
                f'style="object-fit:{bg_fit};" />'
            )

    elements, max_step = _assign_click_steps(slide)
    rendered_elements = [
        _render_element_html(
            el,
            media_uris=media_uris,
            custom_shows=custom_shows,
            available_slide_numbers=available_slide_numbers,
        )
        for el in elements
    ]
    body_html = "\n      ".join(part for part in rendered_elements if part)

    if slide.get("error") and not body_html:
        body_html = (
            f'<div class="slide-error-banner">Slide {snum} error: '
            f'{html.escape(str(slide["error"]))}</div>'
        )

    layer_html = (
        f'<div class="slide-layer" data-slide-number="{snum}" data-max-step="{max_step}" '
        f'style="background:{bg_color};">\n'
        f"      {bg_img_html}\n"
        f"      {body_html}\n"
        f"    </div>"
    )
    return layer_html, max_step


def _enrich_preview_shape_ids(mbs_data: dict[str, Any], slides: Sequence[SlideNode]) -> None:
    """Attach IR ``shape_id`` metadata onto ephemeral preview dicts without mutating the IR."""
    slide_by_num = {slide.slide_number: slide for slide in slides}

    def _apply_to_slide_dict(slide_dict: dict[str, Any]) -> None:
        snum = slide_dict.get("slide_number")
        if not isinstance(snum, int) or snum not in slide_by_num:
            return
        ir_slide = slide_by_num[snum]
        anim_dicts = slide_dict.get("animation_sequence")
        if isinstance(anim_dicts, list):
            for elem_dict, ir_elem in zip(anim_dicts, ir_slide.animation_sequence, strict=False):
                if (
                    isinstance(elem_dict, dict)
                    and "shape_id" not in elem_dict
                    and ir_elem.shape_id is not None
                ):
                    elem_dict["shape_id"] = ir_elem.shape_id
        static_dicts = slide_dict.get("static_content")
        if isinstance(static_dicts, list):
            for elem_dict, ir_elem in zip(static_dicts, ir_slide.static_content, strict=False):
                if (
                    isinstance(elem_dict, dict)
                    and "shape_id" not in elem_dict
                    and ir_elem.shape_id is not None
                ):
                    elem_dict["shape_id"] = ir_elem.shape_id

    for slide_dict in mbs_data.get("slides") or []:
        if isinstance(slide_dict, dict):
            _apply_to_slide_dict(slide_dict)

    linked = mbs_data.get("linked_slides")
    if isinstance(linked, dict):
        for slide_dict in linked.values():
            if isinstance(slide_dict, dict):
                _apply_to_slide_dict(slide_dict)


def render_mbs_json_preview_html(
    mbs_data: dict[str, Any],
    *,
    media_by_filename: Mapping[str, tuple[bytes, str]] | None = None,
    slide_numbers: Sequence[int] | None = None,
    include_linked: bool = True,
    initial_slide: int | None = None,
    initial_step: int | None = None,
    title: str | None = None,
) -> str:
    """Render an MBS Extractor JSON payload into a single-file 960x540 interactive HTML viewer."""
    slides = _collect_slides(
        mbs_data,
        slide_numbers=slide_numbers,
        include_linked=include_linked,
    )
    available_numbers = {int(entry["slide_number"]) for entry in slides}

    if initial_slide is not None and slides and initial_slide not in available_numbers:
        raise ValueError(f"Initial slide {initial_slide} is not present in rendered slides.")

    media_uris = _build_media_data_uris(media_by_filename)
    raw_shows = mbs_data.get("custom_shows")
    custom_shows: dict[str, Mapping[str, Any]] = (
        {str(k): v for k, v in raw_shows.items() if isinstance(v, Mapping)}
        if isinstance(raw_shows, Mapping)
        else {}
    )

    slide_layers: list[str] = []
    slide_meta: list[dict[str, Any]] = []
    for entry in slides:
        layer_html, max_step = _render_slide_layer(
            entry,
            deck=mbs_data,
            media_uris=media_uris,
            custom_shows=custom_shows,
            available_slide_numbers=available_numbers,
        )
        slide_layers.append(layer_html)
        raw_slide = entry["slide"]
        slide_title = raw_slide.get("title")
        slide_meta.append(
            {
                "slide_number": int(entry["slide_number"]),
                "is_linked": bool(entry["is_linked"]),
                "title": str(slide_title) if slide_title else None,
                "custom_shows": list(entry["custom_shows"]),
                "max_step": max_step,
            }
        )

    if not slide_layers:
        slide_layers.append(
            '<div class="slide-layer is-active" data-slide-number="0" data-max-step="0" '
            'style="background:#F4F4F4;">'
            '<div class="slide-error-banner">No slides available in deck.</div>'
            "</div>"
        )

    deck_name = str(mbs_data.get("file_name") or "Presentation Preview")
    page_title = title or f"{deck_name} — hsu preview"
    src_dims = mbs_data.get("source_dimensions")
    if isinstance(src_dims, Mapping):
        dims_label = (
            f"{src_dims.get('width', '?')}×{src_dims.get('height', '?')} → "
            f"{CANVAS_WIDTH}×{CANVAS_HEIGHT} (scale {mbs_data.get('scale_factor', '?')})"
        )
    else:
        dims_label = f"{CANVAS_WIDTH}×{CANVAS_HEIGHT}"

    default_slide_num = (
        initial_slide
        if initial_slide is not None
        else (slide_meta[0]["slide_number"] if slide_meta else 0)
    )
    preview_config = {
        "slides": slide_meta,
        "initialSlide": default_slide_num,
        "initialStep": initial_step,
        "canvasWidth": CANVAS_WIDTH,
        "canvasHeight": CANVAS_HEIGHT,
    }
    config_json = _json_for_script(preview_config)

    visible_count = sum(1 for s in slide_meta if not s["is_linked"])
    linked_count = sum(1 for s in slide_meta if s["is_linked"])
    deck_stats = f"{visible_count} visible · {linked_count} linked · {dims_label}"

    return f"""<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1" />
<title>{html.escape(page_title)}</title>
<style>
:root {{
  --font-slide: 'Arimo', Arial, 'Liberation Sans', 'Helvetica Neue', sans-serif;
  --chrome-bg: #111318;
  --chrome-surface: #1b1f27;
  --chrome-surface-2: #242a35;
  --chrome-border: #2e3645;
  --chrome-text: #e6ebf2;
  --chrome-muted: #93a1b5;
  --chrome-accent: #38bdf8;
}}
* {{ box-sizing: border-box; }}
html, body {{
  margin: 0;
  padding: 0;
  width: 100%;
  height: 100%;
  background: var(--chrome-bg);
  color: var(--chrome-text);
  font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
  overflow: hidden;
}}
body.capture {{
  background: transparent;
}}
body.capture .toolbar,
body.capture .sidebar {{
  display: none !important;
}}
body.capture .workspace {{
  height: 100vh;
}}
body.capture .stage-viewport {{
  padding: 0;
  align-items: flex-start;
  justify-content: flex-start;
  overflow: hidden;
}}
body.capture .canvas-scaler {{
  width: {CANVAS_WIDTH}px !important;
  height: {CANVAS_HEIGHT}px !important;
}}
body.capture #preview-canvas {{
  transform: none !important;
  box-shadow: none !important;
  border-radius: 0 !important;
}}
body.capture .el {{
  transition: none !important;
}}

.app-shell {{
  display: flex;
  flex-direction: column;
  width: 100vw;
  height: 100vh;
}}
.toolbar {{
  flex: 0 0 auto;
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  gap: 8px;
  padding: 8px 14px;
  background: var(--chrome-surface);
  border-bottom: 1px solid var(--chrome-border);
  font-size: 13px;
  z-index: 1000;
}}
.toolbar-brand {{
  display: flex;
  flex-direction: column;
  margin-right: 6px;
  min-width: 140px;
}}
.toolbar-title {{
  font-weight: 700;
  color: #ffffff;
  font-size: 13px;
  line-height: 1.2;
}}
.toolbar-meta {{
  font-size: 11px;
  color: var(--chrome-muted);
}}
.toolbar-group {{
  display: inline-flex;
  align-items: center;
  gap: 5px;
  padding: 0 6px;
  border-left: 1px solid var(--chrome-border);
}}
.toolbar-group:first-of-type {{
  border-left: none;
  padding-left: 0;
}}
.toolbar button,
.toolbar select {{
  background: var(--chrome-surface-2);
  color: var(--chrome-text);
  border: 1px solid var(--chrome-border);
  border-radius: 6px;
  padding: 4px 9px;
  font-size: 12px;
  cursor: pointer;
}}
.toolbar button:hover:not(:disabled),
.toolbar select:hover {{
  background: #2f3747;
  border-color: #465168;
}}
.toolbar button:disabled {{
  opacity: 0.4;
  cursor: default;
}}
.toolbar select {{
  max-width: 240px;
}}
.toolbar input[type="range"] {{
  width: 150px;
  accent-color: var(--chrome-accent);
}}
.step-readout {{
  font-variant-numeric: tabular-nums;
  min-width: 82px;
  text-align: center;
  font-weight: 600;
  font-size: 12px;
}}
.toggle-label {{
  display: inline-flex;
  align-items: center;
  gap: 4px;
  cursor: pointer;
  font-size: 12px;
  color: #cbd5e1;
  user-select: none;
}}

.workspace {{
  flex: 1 1 auto;
  display: flex;
  min-height: 0;
}}
.sidebar {{
  flex: 0 0 230px;
  background: #151820;
  border-right: 1px solid var(--chrome-border);
  overflow-y: auto;
  padding: 10px 8px;
  display: flex;
  flex-direction: column;
  gap: 12px;
}}
.sidebar.is-collapsed {{
  display: none;
}}
.sidebar-section-title {{
  font-size: 10px;
  font-weight: 700;
  text-transform: uppercase;
  letter-spacing: 0.08em;
  color: var(--chrome-muted);
  padding: 0 6px 4px;
}}
.slide-nav-list {{
  display: flex;
  flex-direction: column;
  gap: 4px;
}}
.slide-nav-btn {{
  width: 100%;
  text-align: left;
  background: transparent;
  color: var(--chrome-text);
  border: 1px solid transparent;
  border-radius: 6px;
  padding: 6px 8px;
  cursor: pointer;
  font-size: 12px;
  display: flex;
  flex-direction: column;
  gap: 2px;
}}
.slide-nav-btn:hover {{
  background: var(--chrome-surface);
}}
.slide-nav-btn.is-active {{
  background: rgba(56, 189, 248, 0.16);
  border-color: rgba(56, 189, 248, 0.65);
  color: #ffffff;
}}
.slide-nav-sub {{
  font-size: 11px;
  color: var(--chrome-muted);
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
}}

.stage-viewport {{
  flex: 1 1 auto;
  display: flex;
  align-items: center;
  justify-content: center;
  padding: 20px;
  overflow: hidden;
  position: relative;
}}
.canvas-scaler {{
  position: relative;
  flex: 0 0 auto;
}}
#preview-canvas {{
  position: relative;
  width: {CANVAS_WIDTH}px;
  height: {CANVAS_HEIGHT}px;
  transform-origin: top left;
  overflow: hidden;
  border-radius: 4px;
  box-shadow: 0 18px 50px rgba(0, 0, 0, 0.6);
  font-family: var(--font-slide);
  font-synthesis: none;
  font-kerning: normal;
  text-rendering: geometricPrecision;
}}
.slide-layer {{
  position: absolute;
  inset: 0;
  width: {CANVAS_WIDTH}px;
  height: {CANVAS_HEIGHT}px;
  display: none;
  overflow: hidden;
}}
.slide-layer.is-active {{
  display: block;
}}
.slide-bg-image {{
  position: absolute;
  inset: 0;
  width: 100%;
  height: 100%;
  z-index: 0;
  pointer-events: none;
}}
.slide-error-banner {{
  position: absolute;
  inset: 40px;
  display: flex;
  align-items: center;
  justify-content: center;
  background: rgba(185, 28, 28, 0.12);
  border: 2px dashed #b91c1c;
  color: #7f1d1d;
  font-size: 18px;
  font-weight: 600;
  padding: 20px;
  text-align: center;
}}

.el {{
  will-change: transform;
}}
.el.is-hidden {{
  display: none !important;
}}
.el-box .wrap-content {{
  display: inline;
}}
.el-box .para {{
  width: 100%;
}}
.el-box sup {{
  font-size: 0.65em;
  vertical-align: super;
  line-height: 0;
}}
.el-box sub {{
  font-size: 0.65em;
  vertical-align: sub;
  line-height: 0;
}}
.el-table {{
  width: 100%;
  height: 100%;
  border-collapse: collapse;
  table-layout: fixed;
}}
.is-clickable-link:not(.el-svg) {{
  pointer-events: auto !important;
  cursor: pointer;
}}
.el-svg.is-clickable-link path,
.el-svg.is-clickable-link line,
.el-svg.is-clickable-link polygon,
.el-svg.is-clickable-link circle {{
  pointer-events: visiblePainted;
  cursor: pointer;
}}

#preview-canvas.show-boxes .el-box,
#preview-canvas.show-boxes .el-pic,
#preview-canvas.show-boxes .el-table-wrap,
#preview-canvas.show-boxes .el-freeform,
#preview-canvas.show-boxes .el-oval {{
  outline: 1px dashed rgba(236, 72, 153, 0.65);
}}
#preview-canvas.show-boxes .el-box::after,
#preview-canvas.show-boxes .el-pic::after,
#preview-canvas.show-boxes .el-table-wrap::after {{
  content: attr(data-shape-id) ' ' attr(data-shape-name);
  position: absolute;
  top: -15px;
  left: 0;
  background: rgba(17, 24, 39, 0.88);
  color: #f9a8d4;
  font-family: ui-monospace, SFMono-Regular, Menlo, monospace;
  font-size: 9px;
  line-height: 1;
  padding: 2px 4px;
  border-radius: 3px;
  white-space: nowrap;
  pointer-events: none;
  z-index: 9999;
}}

#preview-canvas.show-links .has-link {{
  outline: 2px solid rgba(56, 189, 248, 0.9) !important;
  box-shadow: 0 0 0 2px rgba(56, 189, 248, 0.25);
}}

.scripture-badge {{
  display: none;
  position: absolute;
  top: -17px;
  right: 0;
  background: #14532d;
  color: #dcfce7;
  border: 1px solid #22c55e;
  font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif;
  font-size: 9px;
  font-weight: 600;
  line-height: 1.1;
  padding: 2px 6px;
  border-radius: 999px;
  white-space: nowrap;
  pointer-events: none;
  z-index: 9999;
}}
#preview-canvas.show-scripture .is-scripture {{
  outline: 2px solid rgba(34, 197, 94, 0.85);
}}
#preview-canvas.show-scripture .scripture-badge {{
  display: inline-block;
}}
</style>
</head>
<body>
<div class="app-shell">
  <header class="toolbar">
    <button id="btn-sidebar" title="Toggle slide rail">Slides</button>
    <div class="toolbar-brand">
      <span class="toolbar-title">{html.escape(deck_name)}</span>
      <span class="toolbar-meta">{html.escape(deck_stats)}</span>
    </div>

    <div class="toolbar-group">
      <button id="btn-back" disabled title="Return to previous linked slide (Backspace)">
        &larr; Back
      </button>
      <button id="btn-prev-slide" title="Previous slide (PageUp)">&lsaquo;</button>
      <select id="slide-select" aria-label="Select slide"></select>
      <button id="btn-next-slide" title="Next slide (PageDown)">&rsaquo;</button>
    </div>

    <div class="toolbar-group">
      <button id="btn-start" title="Reset to step 0 (Home)">|&lt;</button>
      <button id="btn-prev" title="Previous step (Left Arrow)">&lt; Prev</button>
      <input id="step-slider" type="range" min="0" max="0" value="0" aria-label="Animation step" />
      <span id="step-readout" class="step-readout">Step 0 / 0</span>
      <button id="btn-next" title="Next step (Right Arrow / Space)">Next &gt;</button>
      <button id="btn-end" title="Jump to final step (End)">&gt;|</button>
    </div>

    <div class="toolbar-group">
      <label class="toggle-label" title="Toggle bounding boxes & shape tooltips (B)">
        <input id="chk-boxes" type="checkbox" /> Boxes
      </label>
      <label class="toggle-label" title="Highlight clickable hyperlink regions (L)">
        <input id="chk-links" type="checkbox" /> Links
      </label>
      <label class="toggle-label" title="Show scripture metadata & pen hints (S)">
        <input id="chk-scripture" type="checkbox" /> Scripture
      </label>
    </div>
  </header>

  <div class="workspace">
    <aside id="sidebar" class="sidebar"></aside>
    <main id="stage-viewport" class="stage-viewport">
      <div id="canvas-scaler" class="canvas-scaler">
        <div id="preview-canvas">
          {"".join(slide_layers)}
        </div>
      </div>
    </main>
  </div>
</div>

<script id="preview-config" type="application/json">{config_json}</script>
<script>
(() => {{
  const config = JSON.parse(document.getElementById('preview-config').textContent);
  const slides = config.slides || [];
  const params = new URLSearchParams(window.location.search);
  const captureMode = params.get('capture') === '1' || params.get('embed') === '1';
  if (captureMode) {{
    document.body.classList.add('capture');
  }}

  const canvas = document.getElementById('preview-canvas');
  const scaler = document.getElementById('canvas-scaler');
  const viewport = document.getElementById('stage-viewport');
  const sidebar = document.getElementById('sidebar');
  const slideSelect = document.getElementById('slide-select');
  const slider = document.getElementById('step-slider');
  const readout = document.getElementById('step-readout');
  const backBtn = document.getElementById('btn-back');
  const chkBoxes = document.getElementById('chk-boxes');
  const chkLinks = document.getElementById('chk-links');
  const chkScripture = document.getElementById('chk-scripture');

  const layerByNumber = new Map();
  for (const layer of canvas.querySelectorAll('.slide-layer')) {{
    layerByNumber.set(parseInt(layer.dataset.slideNumber || '0', 10), layer);
  }}
  const slideByNumber = new Map(slides.map((s) => [s.slide_number, s]));

  const historyStack = [];
  let activeSlideNumber = config.initialSlide;
  let currentStep = 0;

  function formatSlideLabel(meta) {{
    const kind = meta.is_linked ? 'Drill' : 'Slide';
    const shows = (meta.custom_shows || []).join(', ');
    if (shows) return `${{kind}} ${{meta.slide_number}} — ${{shows}}`;
    if (meta.title) return `${{kind}} ${{meta.slide_number}} — ${{meta.title}}`;
    return `${{kind}} ${{meta.slide_number}}`;
  }}

  function buildNavigationUi() {{
    slideSelect.innerHTML = '';
    sidebar.innerHTML = '';
    const visible = slides.filter((s) => !s.is_linked);
    const linked = slides.filter((s) => s.is_linked);

    const groups = [
      {{ label: 'Slides', items: visible }},
      {{ label: 'Linked / Drill Slides', items: linked }},
    ];

    for (const group of groups) {{
      if (!group.items.length) continue;
      const optgroup = document.createElement('optgroup');
      optgroup.label = group.label;

      const section = document.createElement('div');
      const heading = document.createElement('div');
      heading.className = 'sidebar-section-title';
      heading.textContent = `${{group.label}} (${{group.items.length}})`;
      section.appendChild(heading);

      const list = document.createElement('div');
      list.className = 'slide-nav-list';

      for (const meta of group.items) {{
        const opt = document.createElement('option');
        opt.value = String(meta.slide_number);
        opt.textContent = formatSlideLabel(meta);
        optgroup.appendChild(opt);

        const btn = document.createElement('button');
        btn.type = 'button';
        btn.className = 'slide-nav-btn';
        btn.dataset.slideNumber = String(meta.slide_number);
        const primary = document.createElement('span');
        primary.textContent = `${{meta.is_linked ? 'Drill' : 'Slide'}} ${{meta.slide_number}}`;
        btn.appendChild(primary);
        const showsLabel = (meta.custom_shows || []).join(', ');
        const subText = showsLabel || meta.title || `${{meta.max_step}} steps`;
        const sub = document.createElement('span');
        sub.className = 'slide-nav-sub';
        sub.textContent = subText;
        btn.appendChild(sub);
        btn.addEventListener('click', () => goToSlide(meta.slide_number, null, false));
        list.appendChild(btn);
      }}

      slideSelect.appendChild(optgroup);
      section.appendChild(list);
      sidebar.appendChild(section);
    }}
  }}

  function updateScale() {{
    if (captureMode) {{
      scaler.style.width = `${{config.canvasWidth}}px`;
      scaler.style.height = `${{config.canvasHeight}}px`;
      canvas.style.transform = 'none';
      return;
    }}
    const pad = 40;
    const availW = Math.max(120, viewport.clientWidth - pad);
    const availH = Math.max(80, viewport.clientHeight - pad);
    const scale = Math.min(availW / config.canvasWidth, availH / config.canvasHeight);
    scaler.style.width = `${{Math.round(config.canvasWidth * scale)}}px`;
    scaler.style.height = `${{Math.round(config.canvasHeight * scale)}}px`;
    canvas.style.transform = `scale(${{scale}})`;
  }}

  function applyStep(step) {{
    const meta = slideByNumber.get(activeSlideNumber);
    const maxStep = meta ? meta.max_step : 0;
    currentStep = Math.max(0, Math.min(maxStep, step));
    slider.max = String(maxStep);
    slider.value = String(currentStep);
    readout.textContent = `Step ${{currentStep}} / ${{maxStep}}`;

    const layer = layerByNumber.get(activeSlideNumber);
    if (!layer) return;

    for (const el of layer.querySelectorAll('.el')) {{
      const s = parseInt(el.dataset.step || '0', 10);
      const ex = el.dataset.exitStep !== undefined ? parseInt(el.dataset.exitStep, 10) : null;
      const visible = s <= currentStep && (ex === null || currentStep < ex);
      el.classList.toggle('is-hidden', !visible);

      const baseRot = el.dataset.baseRotate ? parseFloat(el.dataset.baseRotate) : 0;
      const hasMotion = el.dataset.motionDx !== undefined || el.dataset.motionDy !== undefined;
      if (hasMotion) {{
        const mStep = parseInt(el.dataset.motionStep || String(s), 10);
        const activeMotion = currentStep >= mStep;
        const dx = activeMotion ? parseFloat(el.dataset.motionDx || '0') : 0;
        const dy = activeMotion ? parseFloat(el.dataset.motionDy || '0') : 0;
        const dur = parseInt(el.dataset.motionDuration || '500', 10);
        const easing = el.dataset.motionEasing || 'ease-in-out';
        el.style.transition = captureMode ? 'none' : `transform ${{dur}}ms ${{easing}}`;
        const parts = [];
        if (dx || dy) parts.push(`translate(${{dx}}px, ${{dy}}px)`);
        if (baseRot) parts.push(`rotate(${{baseRot}}deg)`);
        el.style.transform = parts.join(' ');
      }}
    }}
  }}

  function goToSlide(slideNumber, stepOverride, pushHistory) {{
    if (!layerByNumber.has(slideNumber)) return;
    if (pushHistory && activeSlideNumber !== slideNumber) {{
      historyStack.push({{ slideNumber: activeSlideNumber, step: currentStep }});
    }}
    activeSlideNumber = slideNumber;
    for (const [num, layer] of layerByNumber.entries()) {{
      layer.classList.toggle('is-active', num === activeSlideNumber);
    }}
    slideSelect.value = String(activeSlideNumber);
    for (const btn of sidebar.querySelectorAll('.slide-nav-btn')) {{
      const isCurrent = parseInt(btn.dataset.slideNumber || '-1', 10) === activeSlideNumber;
      btn.classList.toggle('is-active', isCurrent);
    }}
    backBtn.disabled = historyStack.length === 0;

    const meta = slideByNumber.get(activeSlideNumber);
    const maxStep = meta ? meta.max_step : 0;
    const targetStep = stepOverride !== null && stepOverride !== undefined ? stepOverride : maxStep;
    applyStep(targetStep);
  }}

  function goBack() {{
    if (!historyStack.length) return;
    const prev = historyStack.pop();
    goToSlide(prev.slideNumber, prev.step, false);
  }}

  function stepSlide(delta) {{
    const idx = slides.findIndex((s) => s.slide_number === activeSlideNumber);
    if (idx < 0) return;
    const nextIdx = Math.max(0, Math.min(slides.length - 1, idx + delta));
    if (nextIdx !== idx) {{
      goToSlide(slides[nextIdx].slide_number, null, false);
    }}
  }}

  canvas.addEventListener('click', (e) => {{
    const target = e.target.closest('.is-clickable-link');
    if (!target) return;
    if (target.dataset.linkSlide) {{
      e.preventDefault();
      goToSlide(parseInt(target.dataset.linkSlide, 10), null, true);
    }} else if (target.dataset.linkUrl) {{
      window.open(target.dataset.linkUrl, '_blank', 'noopener,noreferrer');
    }}
  }});

  document.getElementById('btn-sidebar').addEventListener('click', () => {{
    sidebar.classList.toggle('is-collapsed');
    updateScale();
  }});
  backBtn.addEventListener('click', goBack);
  slideSelect.addEventListener('change', () => {{
    goToSlide(parseInt(slideSelect.value, 10), null, false);
  }});
  document.getElementById('btn-prev-slide').addEventListener('click', () => stepSlide(-1));
  document.getElementById('btn-next-slide').addEventListener('click', () => stepSlide(1));
  slider.addEventListener('input', () => applyStep(parseInt(slider.value, 10)));
  document.getElementById('btn-start').addEventListener('click', () => applyStep(0));
  document.getElementById('btn-prev').addEventListener('click', () => applyStep(currentStep - 1));
  document.getElementById('btn-next').addEventListener('click', () => applyStep(currentStep + 1));
  document.getElementById('btn-end').addEventListener('click', () => {{
    const meta = slideByNumber.get(activeSlideNumber);
    applyStep(meta ? meta.max_step : 0);
  }});
  chkBoxes.addEventListener('change', (e) => {{
    canvas.classList.toggle('show-boxes', e.target.checked);
  }});
  chkLinks.addEventListener('change', (e) => {{
    canvas.classList.toggle('show-links', e.target.checked);
  }});
  chkScripture.addEventListener('change', (e) => {{
    canvas.classList.toggle('show-scripture', e.target.checked);
  }});

  window.addEventListener('keydown', (e) => {{
    if (e.target && ['INPUT', 'SELECT', 'TEXTAREA'].includes(e.target.tagName)) return;
    if (e.key === 'ArrowRight' || e.key === ' ') {{
      e.preventDefault();
      applyStep(currentStep + 1);
    }} else if (e.key === 'ArrowLeft') {{
      e.preventDefault();
      applyStep(currentStep - 1);
    }} else if (e.key === 'Home') {{
      e.preventDefault();
      applyStep(0);
    }} else if (e.key === 'End') {{
      e.preventDefault();
      const meta = slideByNumber.get(activeSlideNumber);
      applyStep(meta ? meta.max_step : 0);
    }} else if (e.key === 'PageDown') {{
      e.preventDefault();
      stepSlide(1);
    }} else if (e.key === 'PageUp') {{
      e.preventDefault();
      stepSlide(-1);
    }} else if (e.key === 'Backspace' || e.key === 'Escape') {{
      if (historyStack.length) {{
        e.preventDefault();
        goBack();
      }}
    }} else if (e.key === 'b' || e.key === 'B') {{
      chkBoxes.checked = !chkBoxes.checked;
      canvas.classList.toggle('show-boxes', chkBoxes.checked);
    }} else if (e.key === 'l' || e.key === 'L') {{
      chkLinks.checked = !chkLinks.checked;
      canvas.classList.toggle('show-links', chkLinks.checked);
    }} else if (e.key === 's' || e.key === 'S') {{
      chkScripture.checked = !chkScripture.checked;
      canvas.classList.toggle('show-scripture', chkScripture.checked);
    }}
  }});

  window.addEventListener('resize', updateScale);

  buildNavigationUi();
  if (slides.length <= 1) {{
    sidebar.classList.add('is-collapsed');
  }}

  let startSlide = config.initialSlide;
  if (params.has('slide')) {{
    const parsedSlide = parseInt(params.get('slide'), 10);
    if (!Number.isNaN(parsedSlide) && layerByNumber.has(parsedSlide)) {{
      startSlide = parsedSlide;
    }}
  }}
  let startStep = config.initialStep;
  if (params.has('step')) {{
    const parsedStep = parseInt(params.get('step'), 10);
    if (!Number.isNaN(parsedStep)) {{
      startStep = parsedStep;
    }}
  }}

  window.__setPreviewStep = applyStep;
  window.__preview = {{
    goToSlide,
    setStep: applyStep,
    back: goBack,
    getState: () => ({{
      slide: activeSlideNumber,
      step: currentStep,
      historyDepth: historyStack.length,
    }}),
  }};

  goToSlide(startSlide, startStep, false);
  updateScale();
}})();
</script>
</body>
</html>
"""


def render_deck_preview_html(
    result: ExtractResult,
    *,
    slide_numbers: Sequence[int] | None = None,
    include_linked: bool = True,
    initial_slide: int | None = None,
    initial_step: int | None = None,
    title: str | None = None,
) -> str:
    """Render an ``ExtractResult`` into a self-contained 960x540 interactive HTML preview.

    Serializes ``result.document`` to an ephemeral MBS JSON dictionary and embeds binary
    ``result.assets`` as base64 data URIs inside the HTML output without mutating the IR.
    """
    mbs_data = serialize_mbs_json(result.document, include_mbs_extensions=True)
    all_ir_slides = [*result.document.slides, *result.document.linked_slides.values()]
    _enrich_preview_shape_ids(mbs_data, all_ir_slides)

    media_by_filename: dict[str, tuple[bytes, str]] = {}
    for blob in result.assets:
        mime = (
            blob.ref.mime_type
            or mimetypes.guess_type(blob.filename)[0]
            or "application/octet-stream"
        )
        media_by_filename[blob.filename] = (blob.data, mime)

    return render_mbs_json_preview_html(
        mbs_data,
        media_by_filename=media_by_filename or None,
        slide_numbers=slide_numbers,
        include_linked=include_linked,
        initial_slide=initial_slide,
        initial_step=initial_step,
        title=title,
    )


def write_deck_preview_html(
    result: ExtractResult,
    output_path: Path | str,
    *,
    slide_numbers: Sequence[int] | None = None,
    include_linked: bool = True,
    initial_slide: int | None = None,
    initial_step: int | None = None,
    title: str | None = None,
) -> Path:
    """Render an ``ExtractResult`` to HTML and write it to ``output_path``."""
    html_text = render_deck_preview_html(
        result,
        slide_numbers=slide_numbers,
        include_linked=include_linked,
        initial_slide=initial_slide,
        initial_step=initial_step,
        title=title,
    )
    dest = Path(output_path)
    dest.parent.mkdir(parents=True, exist_ok=True)
    dest.write_text(html_text, encoding="utf-8")
    return dest


__all__ = [
    "CANVAS_HEIGHT",
    "CANVAS_WIDTH",
    "render_deck_preview_html",
    "render_mbs_json_preview_html",
    "write_deck_preview_html",
]
