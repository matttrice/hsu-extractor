"""Pure lxml DrawingML typography, color resolution, HTML markup, and scripture Pen builder."""

from __future__ import annotations

import re
from collections.abc import Mapping, Sequence
from dataclasses import dataclass
from html.parser import HTMLParser

from lxml import etree

from hsu_extractor.domain.document import TARGET_CANVAS_HEIGHT, TARGET_CANVAS_WIDTH
from hsu_extractor.domain.elements import (
    PenSpan,
    ShapeElement,
    TableCell,
    TextParagraph,
)
from hsu_extractor.domain.geometry import Number
from hsu_extractor.domain.styles import ColorValue, FontSpec, TextAlign, VerticalAlign
from hsu_extractor.formats.mbs_theme import normalize_hex, token_to_hex
from hsu_extractor.pptx.namespaces import A_NS, P_NS, XmlElement, qn
from hsu_extractor.pptx.scripture import (
    normalize_plain_scripture_text,
    parse_scripture_title,
)
from hsu_extractor.pptx.theme import PRESET_COLORS, ThemeColorMap

DEFAULT_SLIDE_WIDTH_EMU: int = 12_192_000
DEFAULT_SLIDE_HEIGHT_EMU: int = 6_858_000
EMU_PER_CANVAS_PX: int = 12_700
EMU_PER_STROKE_PX: int = 9_525

SCRIPTURE_SCALE_FONT_SIZES: dict[str, float] = {
    "sm": 16.0,
    "md": 20.0,
    "lg": 24.0,
}

DEFAULT_HIGHLIGHT_HEX = "FFFF00"

_INVALID_XML_CTRL_RE = re.compile(r"[\x00-\x08\x0c\x0e-\x1f]")
_RGBA_RE = re.compile(
    r"^rgba?\(\s*(\d{1,3})\s*,\s*(\d{1,3})\s*,\s*(\d{1,3})"
    r"(?:\s*,\s*([0-9]*\.?[0-9]+))?\s*\)$",
    re.IGNORECASE,
)
_CSS_DECL_RE = re.compile(r"([a-zA-Z-]+)\s*:\s*([^;]+)")
_NUM_PX_RE = re.compile(r"^(-?\d+(?:\.\d+)?)(?:px)?$", re.IGNORECASE)

_ALIGN_TO_OOXML: dict[str, str] = {
    "left": "l",
    "center": "ctr",
    "right": "r",
    "justify": "just",
}

_VALIGN_TO_OOXML: dict[VerticalAlign, str] = {
    "top": "t",
    "middle": "ctr",
    "bottom": "b",
}


@dataclass(frozen=True)
class SlideMetrics:
    """Coordinate, stroke, padding, and font-size scaling between MBS canvas and slide EMU."""

    slide_width_emu: int = DEFAULT_SLIDE_WIDTH_EMU
    slide_height_emu: int = DEFAULT_SLIDE_HEIGHT_EMU
    canvas_width: int = TARGET_CANVAS_WIDTH
    canvas_height: int = TARGET_CANVAS_HEIGHT
    stroke_emu_per_px: float = float(EMU_PER_STROKE_PX)

    @property
    def emu_per_x(self) -> float:
        """Horizontal EMU per canvas pixel (12,700 at 16:9 widescreen 960x540)."""
        return self.slide_width_emu / max(self.canvas_width, 1)

    @property
    def emu_per_y(self) -> float:
        """Vertical EMU per canvas pixel (12,700 at 16:9 widescreen 960x540)."""
        return self.slide_height_emu / max(self.canvas_height, 1)

    @property
    def reader_scale_factor(self) -> float:
        """Uniform contain scale factor computed by PptxDeckReader for this slide size."""
        src_w_px = round(self.slide_width_emu / EMU_PER_STROKE_PX)
        src_h_px = round(self.slide_height_emu / EMU_PER_STROKE_PX)
        if src_w_px <= 0 or src_h_px <= 0:
            return 0.75
        return min(self.canvas_width / src_w_px, self.canvas_height / src_h_px)

    def x_emu(self, value: Number) -> int:
        """Convert a canvas X coordinate to slide EMU (signed coordinates allowed)."""
        return round(float(value) * self.emu_per_x)

    def y_emu(self, value: Number) -> int:
        """Convert a canvas Y coordinate to slide EMU (signed coordinates allowed)."""
        return round(float(value) * self.emu_per_y)

    def w_emu(self, value: Number) -> int:
        """Convert a canvas width to non-negative slide EMU."""
        return max(0, round(float(value) * self.emu_per_x))

    def h_emu(self, value: Number) -> int:
        """Convert a canvas height to non-negative slide EMU."""
        return max(0, round(float(value) * self.emu_per_y))

    def stroke_emu(self, width_px: Number) -> int:
        """Convert a stroke width to non-negative slide EMU."""
        return max(0, round(float(width_px) * self.stroke_emu_per_px))

    def padding_emu(self, px: float) -> int:
        """Convert a text-box padding value in canvas pixels to non-negative EMU."""
        return max(0, round(px * min(self.emu_per_x, self.emu_per_y)))

    def font_sz_centipt(self, font_size_px: Number) -> int:
        """Convert a 960x540 canvas font size (px) to OOXML centipoints (1/100 pt).

        At standard 16:9 widescreen (13.333" x 7.5", scale_factor = 0.75), 1.0px on the
        960x540 canvas equals exactly 1.0pt in PowerPoint (``round(font_size * 100)``).
        """
        factor = (96.0 / 72.0) * self.reader_scale_factor
        pt = float(font_size_px) / factor if factor > 0 else float(font_size_px)
        return max(100, round(pt * 100.0))


@dataclass(frozen=True)
class SteppedPenGroup:
    """Cumulative full-state PenSpan snapshot active starting at a given slide step."""

    step: float
    exit_step: float | None
    pens: tuple[PenSpan, ...]
    hide_previous: bool = False


@dataclass(frozen=True)
class _ParsedSpan:
    """Single inline text span parsed from HTML markup or TextRun metadata."""

    text: str
    font_size: float | None = None
    font_name: str | None = None
    bold: bool | None = None
    italic: bool | None = None
    underline: bool | None = None
    strike: bool | None = None
    superscript: bool = False
    subscript: bool = False
    color_hex: str | None = None
    color_opacity: float | None = None
    highlight_hex: str | None = None


@dataclass
class _ParsedParagraph:
    """Paragraph of inline spans with optional horizontal alignment."""

    align: TextAlign | None
    spans: list[_ParsedSpan]


@dataclass(frozen=True)
class _PenOverride:
    """Resolved visual styling overlay produced by a matching PenSpan."""

    highlight_hex: str | None = None
    underline: bool = False
    underline_color_hex: str | None = None
    bold: bool = False
    italic: bool = False
    color_hex: str | None = None
    color_opacity: float | None = None


def sanitize_xml_text(text: str) -> str:
    """Remove control characters prohibited by XML 1.0 while keeping newlines and tabs."""
    if not text:
        return ""
    cleaned = text.replace("\r\n", "\n").replace("\r", "\n").replace("\x0b", "\n")
    return _INVALID_XML_CTRL_RE.sub("", cleaned)


def _strip_hash(hex_color: str) -> str:
    """Return 6-character uppercase hex without a leading '#'."""
    return hex_color.lstrip("#").upper()


def resolve_color(
    raw_color: str | None = None,
    color_value: ColorValue | None = None,
    *,
    theme_colors: ThemeColorMap | Mapping[str, str] | None = None,
    default_hex: str | None = None,
) -> tuple[str | None, float | None]:
    """Resolve a color string, ColorValue, MBS token, or CSS var() into (HEX6, opacity)."""
    theme_map: ThemeColorMap | None = None
    if isinstance(theme_colors, ThemeColorMap):
        theme_map = theme_colors
    elif isinstance(theme_colors, Mapping) and theme_colors:
        theme_map = ThemeColorMap.from_mapping(dict(theme_colors))

    resolved_hex: str | None = None
    opacity: float | None = None

    if color_value is not None:
        if color_value.opacity is not None:
            opacity = max(0.0, min(1.0, float(color_value.opacity)))
        if color_value.hex:
            norm = normalize_hex(color_value.hex)
            if norm:
                resolved_hex = _strip_hash(norm)
        if resolved_hex is None and color_value.mbs_token:
            tok_hex = token_to_hex(color_value.mbs_token)
            if tok_hex:
                resolved_hex = _strip_hash(tok_hex)
        if resolved_hex is None and color_value.theme_color and theme_map is not None:
            scheme_hex = theme_map.resolve(color_value.theme_color)
            if scheme_hex:
                resolved_hex = _strip_hash(scheme_hex)

    if resolved_hex is None and raw_color:
        raw_hex, raw_opacity = _parse_raw_color_string(raw_color, theme_map=theme_map)
        if raw_hex is not None:
            resolved_hex = raw_hex
        if opacity is None and raw_opacity is not None:
            opacity = raw_opacity

    if resolved_hex is None and default_hex:
        norm_default = normalize_hex(default_hex)
        if norm_default:
            resolved_hex = _strip_hash(norm_default)

    if opacity is not None and opacity >= 1.0:
        opacity = None

    return resolved_hex, opacity


def _parse_raw_color_string(
    raw: str,
    *,
    theme_map: ThemeColorMap | None = None,
) -> tuple[str | None, float | None]:
    """Parse a hex string, MBS CSS token/var(), rgb()/rgba(), or named preset color."""
    cleaned = raw.strip()
    if not cleaned:
        return None, None
    lower = cleaned.lower()
    if lower in ("none", "transparent"):
        return None, None

    if lower.startswith(("var(", "--")):
        tok_hex = token_to_hex(cleaned)
        if tok_hex:
            return _strip_hash(tok_hex), None

    norm = normalize_hex(cleaned)
    if norm:
        return _strip_hash(norm), None

    rgba_match = _RGBA_RE.match(cleaned)
    if rgba_match:
        r = max(0, min(255, int(rgba_match.group(1))))
        g = max(0, min(255, int(rgba_match.group(2))))
        b = max(0, min(255, int(rgba_match.group(3))))
        alpha_str = rgba_match.group(4)
        alpha: float | None = None
        if alpha_str is not None:
            alpha_val = max(0.0, min(1.0, float(alpha_str)))
            if alpha_val < 1.0:
                alpha = round(alpha_val, 4)
        return f"{r:02X}{g:02X}{b:02X}", alpha

    if cleaned in PRESET_COLORS:
        return _strip_hash(PRESET_COLORS[cleaned]), None
    for name, val in PRESET_COLORS.items():
        if name.lower() == lower:
            return _strip_hash(val), None

    if theme_map is not None:
        scheme_hex = theme_map.resolve(cleaned)
        if scheme_hex:
            return _strip_hash(scheme_hex), None

    return None, None


def build_solid_fill(hex6: str, opacity: float | None = None) -> XmlElement:
    """Create an ``a:solidFill`` element containing ``a:srgbClr`` and optional ``a:alpha``."""
    solid_fill = etree.Element(qn("a:solidFill"))
    srgb = etree.SubElement(solid_fill, qn("a:srgbClr"), val=_strip_hash(hex6))
    if opacity is not None and opacity < 1.0:
        alpha_val = max(0, min(100000, round(opacity * 100000.0)))
        etree.SubElement(srgb, qn("a:alpha"), val=str(alpha_val))
    return solid_fill


def map_export_font_name(font_name: str | None) -> str:
    """Map MBS font names to standard PowerPoint typefaces."""
    if not font_name or not font_name.strip():
        return "Arial"
    cleaned = font_name.strip()
    lower = cleaned.lower()
    if lower == "archivo black":
        return "Arial Black"
    if lower in ("arimo", "helvetica", "helvetica neue") or lower.startswith(("+mj-", "+mn-")):
        return "Arial"
    return cleaned


def parse_padding_px(padding: str | Number | None) -> tuple[float, float, float, float]:
    """Parse a number or CSS 1..4-value shorthand into (top, right, bottom, left) pixels."""
    if padding is None:
        return (0.0, 0.0, 0.0, 0.0)
    if isinstance(padding, (int, float)):
        val = max(0.0, float(padding))
        return (val, val, val, val)
    tokens = padding.strip().split()
    if not tokens:
        return (0.0, 0.0, 0.0, 0.0)
    values: list[float] = []
    for tok in tokens[:4]:
        match = _NUM_PX_RE.match(tok.strip())
        if match:
            values.append(max(0.0, float(match.group(1))))
    if not values:
        return (0.0, 0.0, 0.0, 0.0)
    if len(values) == 1:
        v = values[0]
        return (v, v, v, v)
    if len(values) == 2:
        return (values[0], values[1], values[0], values[1])
    if len(values) == 3:
        return (values[0], values[1], values[2], values[1])
    return (values[0], values[1], values[2], values[3])


def _parse_inline_css(style_attr: str | None) -> dict[str, str]:
    """Parse inline CSS ``style="..."`` declarations into lowercase property -> value pairs."""
    if not style_attr:
        return {}
    decls: dict[str, str] = {}
    for match in _CSS_DECL_RE.finditer(style_attr):
        decls[match.group(1).strip().lower()] = match.group(2).strip()
    return decls


class _InlineHtmlParser(HTMLParser):
    """Parse MBS inline HTML markup into paragraph lists of styled spans."""

    def __init__(
        self,
        *,
        theme_colors: ThemeColorMap | Mapping[str, str] | None = None,
    ) -> None:
        super().__init__(convert_charrefs=True)
        self._theme_colors = theme_colors
        self.paragraphs: list[list[_ParsedSpan]] = [[]]
        self._bold_depth = 0
        self._italic_depth = 0
        self._underline_depth = 0
        self._strike_depth = 0
        self._sup_depth = 0
        self._sub_depth = 0
        self._color_stack: list[tuple[str | None, float | None]] = []
        self._highlight_stack: list[str | None] = []
        self._tag_stack: list[str] = []

    def _emit_line_break(self) -> None:
        self.paragraphs.append([])

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        t = tag.lower()
        if t == "br":
            self._emit_line_break()
            return
        if t == "p" and self.paragraphs[-1]:
            self._emit_line_break()
            self._tag_stack.append(t)
            return

        attr_map = {k.lower(): v for k, v in attrs}
        css = _parse_inline_css(attr_map.get("style"))
        self._tag_stack.append(t)

        if t in ("strong", "b"):
            self._bold_depth += 1
        elif t in ("em", "i"):
            self._italic_depth += 1
        elif t == "u":
            self._underline_depth += 1
        elif t in ("s", "del", "strike"):
            self._strike_depth += 1
        elif t == "sup":
            self._sup_depth += 1
        elif t == "sub":
            self._sub_depth += 1
        elif t == "mark":
            bg_raw = css.get("background-color") or css.get("background")
            hl_hex, _ = resolve_color(
                bg_raw,
                theme_colors=self._theme_colors,
                default_hex=DEFAULT_HIGHLIGHT_HEX,
            )
            self._highlight_stack.append(hl_hex or DEFAULT_HIGHLIGHT_HEX)
        elif t == "span":
            clr_raw = css.get("color")
            if clr_raw:
                clr_hex, clr_op = resolve_color(clr_raw, theme_colors=self._theme_colors)
                self._color_stack.append((clr_hex, clr_op))
            else:
                self._color_stack.append((None, None))
            bg_raw = css.get("background-color") or css.get("background")
            if bg_raw:
                hl_hex, _ = resolve_color(bg_raw, theme_colors=self._theme_colors)
                self._highlight_stack.append(hl_hex)
            else:
                self._highlight_stack.append(None)

    def handle_startendtag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        if tag.lower() == "br":
            self._emit_line_break()

    def handle_endtag(self, tag: str) -> None:
        t = tag.lower()
        if t == "p":
            if self._tag_stack and self._tag_stack[-1] == "p":
                self._tag_stack.pop()
            return
        if t in ("strong", "b"):
            self._bold_depth = max(0, self._bold_depth - 1)
        elif t in ("em", "i"):
            self._italic_depth = max(0, self._italic_depth - 1)
        elif t == "u":
            self._underline_depth = max(0, self._underline_depth - 1)
        elif t in ("s", "del", "strike"):
            self._strike_depth = max(0, self._strike_depth - 1)
        elif t == "sup":
            self._sup_depth = max(0, self._sup_depth - 1)
        elif t == "sub":
            self._sub_depth = max(0, self._sub_depth - 1)
        elif t == "mark":
            if self._highlight_stack:
                self._highlight_stack.pop()
        elif t == "span":
            if self._color_stack:
                self._color_stack.pop()
            if self._highlight_stack:
                self._highlight_stack.pop()
        if self._tag_stack and self._tag_stack[-1] == t:
            self._tag_stack.pop()

    def handle_data(self, data: str) -> None:
        cleaned = sanitize_xml_text(data)
        if not cleaned:
            return
        parts = cleaned.split("\n")
        active_color: tuple[str | None, float | None] = (None, None)
        for pair in reversed(self._color_stack):
            if pair[0] is not None:
                active_color = pair
                break
        active_hl: str | None = None
        for hl in reversed(self._highlight_stack):
            if hl is not None:
                active_hl = hl
                break

        for idx, segment in enumerate(parts):
            if idx > 0:
                self._emit_line_break()
            if not segment:
                continue
            self.paragraphs[-1].append(
                _ParsedSpan(
                    text=segment,
                    bold=True if self._bold_depth > 0 else None,
                    italic=True if self._italic_depth > 0 else None,
                    underline=True if self._underline_depth > 0 else None,
                    strike=True if self._strike_depth > 0 else None,
                    superscript=self._sup_depth > 0,
                    subscript=self._sub_depth > 0,
                    color_hex=active_color[0],
                    color_opacity=active_color[1],
                    highlight_hex=active_hl,
                )
            )


def _parse_html_to_paragraphs(
    html_text: str,
    *,
    align: TextAlign | None,
    theme_colors: ThemeColorMap | Mapping[str, str] | None = None,
) -> list[_ParsedParagraph]:
    """Parse inline HTML text into a list of _ParsedParagraph objects."""
    parser = _InlineHtmlParser(theme_colors=theme_colors)
    parser.feed(html_text)
    parser.close()
    return [_ParsedParagraph(align=align, spans=spans) for spans in parser.paragraphs]


def _convert_text_paragraphs(
    paragraphs: Sequence[TextParagraph],
    *,
    default_align: TextAlign | None,
    theme_colors: ThemeColorMap | Mapping[str, str] | None = None,
) -> list[_ParsedParagraph]:
    """Convert structured IR TextParagraph objects into internal _ParsedParagraph entries."""
    out: list[_ParsedParagraph] = []
    for para in paragraphs:
        spans: list[_ParsedSpan] = []
        for run in para.runs:
            run_text = sanitize_xml_text(run.text)
            clr_hex, clr_op = resolve_color(run.color, theme_colors=theme_colors)
            spans.append(
                _ParsedSpan(
                    text=run_text,
                    font_size=float(run.font_size) if run.font_size is not None else None,
                    font_name=run.font_name,
                    bold=run.bold,
                    italic=run.italic,
                    underline=run.underline,
                    superscript=bool(run.superscript),
                    subscript=bool(run.subscript),
                    color_hex=clr_hex,
                    color_opacity=clr_op,
                )
            )
        out.append(_ParsedParagraph(align=para.align or default_align, spans=spans))
    return out


def _pen_to_override(
    pen: PenSpan,
    *,
    theme_colors: ThemeColorMap | Mapping[str, str] | None = None,
) -> _PenOverride:
    """Resolve a PenSpan into concrete DrawingML style overrides."""
    hl_hex: str | None = None
    if isinstance(pen.highlight, str) and pen.highlight.strip():
        hl_hex, _ = resolve_color(
            pen.highlight,
            theme_colors=theme_colors,
            default_hex=DEFAULT_HIGHLIGHT_HEX,
        )
    elif pen.highlight is True:
        hl_hex = DEFAULT_HIGHLIGHT_HEX

    underline = False
    underline_color: str | None = None
    if isinstance(pen.underline, str) and pen.underline.strip():
        underline = True
        underline_color, _ = resolve_color(pen.underline, theme_colors=theme_colors)
    elif pen.underline is True:
        underline = True

    color_hex: str | None = None
    color_opacity: float | None = None
    if pen.color:
        color_hex, color_opacity = resolve_color(pen.color, theme_colors=theme_colors)

    return _PenOverride(
        highlight_hex=hl_hex,
        underline=underline,
        underline_color_hex=underline_color,
        bold=bool(pen.bold),
        italic=bool(pen.italic),
        color_hex=color_hex,
        color_opacity=color_opacity,
    )


def _merge_pen_overrides(a: _PenOverride | None, b: _PenOverride) -> _PenOverride:
    """Combine two overlapping PenSpan overrides with later pens taking precedence."""
    if a is None:
        return b
    return _PenOverride(
        highlight_hex=b.highlight_hex if b.highlight_hex is not None else a.highlight_hex,
        underline=a.underline or b.underline,
        underline_color_hex=(
            b.underline_color_hex if b.underline_color_hex is not None else a.underline_color_hex
        ),
        bold=a.bold or b.bold,
        italic=a.italic or b.italic,
        color_hex=b.color_hex if b.color_hex is not None else a.color_hex,
        color_opacity=b.color_opacity if b.color_hex is not None else a.color_opacity,
    )


def _build_plain_index(paragraphs: Sequence[_ParsedParagraph]) -> tuple[str, list[tuple[int, int]]]:
    """Flatten paragraph spans into a single searchable string with per-paragraph char ranges."""
    pieces: list[str] = []
    para_offsets: list[tuple[int, int]] = []
    cursor = 0
    for p_idx, para in enumerate(paragraphs):
        if p_idx > 0:
            pieces.append(" ")
            cursor += 1
        start = cursor
        for span in para.spans:
            pieces.append(span.text)
            cursor += len(span.text)
        para_offsets.append((start, cursor))
    return "".join(pieces), para_offsets


def _apply_pens_to_paragraphs(
    paragraphs: Sequence[_ParsedParagraph],
    pens: Sequence[PenSpan],
    *,
    theme_colors: ThemeColorMap | Mapping[str, str] | None = None,
) -> list[tuple[_ParsedParagraph, list[_PenOverride | None]]]:
    """Split paragraph spans along matching PenSpan boundaries and attach per-span overrides."""
    if not pens:
        return [(para, [None] * len(para.spans)) for para in paragraphs]

    plain, para_offsets = _build_plain_index(paragraphs)
    n = len(plain)
    if n == 0:
        return [(para, [None] * len(para.spans)) for para in paragraphs]

    char_overrides: list[_PenOverride | None] = [None] * n
    plain_lower = plain.lower()

    for pen in pens:
        override = _pen_to_override(pen, theme_colors=theme_colors)
        matched_ranges: list[tuple[int, int]] = []

        if (
            pen.start_offset is not None
            and pen.end_offset is not None
            and 0 <= pen.start_offset < pen.end_offset <= n
        ):
            matched_ranges.append((int(pen.start_offset), int(pen.end_offset)))
        elif pen.text:
            needle = sanitize_xml_text(pen.text)
            if needle:
                pos = plain.find(needle)
                if pos >= 0:
                    matched_ranges.append((pos, pos + len(needle)))
                else:
                    pos_ci = plain_lower.find(needle.lower())
                    if pos_ci >= 0:
                        matched_ranges.append((pos_ci, pos_ci + len(needle)))

        for start, end in matched_ranges:
            for idx in range(max(0, start), min(n, end)):
                char_overrides[idx] = _merge_pen_overrides(char_overrides[idx], override)

    result: list[tuple[_ParsedParagraph, list[_PenOverride | None]]] = []
    for para, (p_start, _p_end) in zip(paragraphs, para_offsets, strict=True):
        new_spans: list[_ParsedSpan] = []
        new_overrides: list[_PenOverride | None] = []
        cursor = p_start
        for span in para.spans:
            if not span.text:
                continue
            seg_start = 0
            seg_len = len(span.text)
            while seg_start < seg_len:
                cur_ov = char_overrides[cursor + seg_start]
                seg_end = seg_start + 1
                while seg_end < seg_len and char_overrides[cursor + seg_end] == cur_ov:
                    seg_end += 1
                new_spans.append(
                    _ParsedSpan(
                        text=span.text[seg_start:seg_end],
                        font_size=span.font_size,
                        font_name=span.font_name,
                        bold=span.bold,
                        italic=span.italic,
                        underline=span.underline,
                        strike=span.strike,
                        superscript=span.superscript,
                        subscript=span.subscript,
                        color_hex=span.color_hex,
                        color_opacity=span.color_opacity,
                        highlight_hex=span.highlight_hex,
                    )
                )
                new_overrides.append(cur_ov)
                seg_start = seg_end
            cursor += seg_len
        result.append((_ParsedParagraph(align=para.align, spans=new_spans), new_overrides))
    return result


def collect_stepped_pen_groups(element: ShapeElement) -> list[SteppedPenGroup]:
    """Return ordered cumulative full-state PenSpan snapshots for stepped overlay emission.

    Each snapshot includes all static pens plus every stepped pen active at that timestamp
    (respecting ``step`` and ``exit_step``). Shapes carrying an existing ``overlay_hint``
    come from a PPTX source that already has explicit base/overlay shapes on the slide,
    so no duplicate overlay shapes are generated.
    """
    meta = element.scripture
    if meta is None or meta.overlay_hint is not None or not meta.pens:
        return []

    static_pens = tuple(pen for pen in meta.pens if pen.step is None)
    stepped_pens = [pen for pen in meta.pens if pen.step is not None]
    if not stepped_pens:
        return []

    raw_timestamps: set[float] = set()
    for pen in stepped_pens:
        assert pen.step is not None
        raw_timestamps.add(float(pen.step))
        if pen.exit_step is not None:
            raw_timestamps.add(float(pen.exit_step))

    timestamps = sorted(raw_timestamps)
    states: list[SteppedPenGroup] = []
    showing_overlay = False
    last_active: tuple[PenSpan, ...] = static_pens

    for ts in timestamps:
        active_stepped = tuple(
            pen
            for pen in stepped_pens
            if pen.step is not None
            and float(pen.step) <= ts + 1e-9
            and (pen.exit_step is None or float(pen.exit_step) > ts + 1e-9)
        )
        active = static_pens + active_stepped
        if active == last_active:
            continue

        if not active_stepped:
            # All stepped pens deactivated at `ts`: exit the active overlay to reveal base.
            if showing_overlay and states:
                prev = states[-1]
                states[-1] = SteppedPenGroup(
                    step=prev.step,
                    exit_step=ts,
                    pens=prev.pens,
                    hide_previous=prev.hide_previous,
                )
            showing_overlay = False
            last_active = static_pens
            continue

        states.append(
            SteppedPenGroup(
                step=ts,
                exit_step=None,
                pens=active,
                hide_previous=showing_overlay,
            )
        )
        showing_overlay = True
        last_active = active

    return states


def collect_static_pens(element: ShapeElement) -> list[PenSpan]:
    """Return static (non-stepped) PenSpans for direct application on the base shape."""
    meta = element.scripture
    if meta is None or meta.overlay_hint is not None or not meta.pens:
        return []
    return [pen for pen in meta.pens if pen.step is None]


def should_prepend_scripture_title(
    element: ShapeElement,
    existing_slide_titles: set[str],
) -> bool:
    """Return True when scripture.title should be rendered as a header inside the shape."""
    meta = element.scripture
    if meta is None or not meta.title:
        return False
    title_clean = meta.title.strip()
    if not title_clean:
        return False
    title_norm = " ".join(title_clean.split()).lower()
    if title_norm in existing_slide_titles:
        return False
    plain_text = normalize_plain_scripture_text(element.text or "").lower()
    if title_norm in plain_text:
        return False
    parsed_title, _ = parse_scripture_title(title_clean)
    if parsed_title:
        parsed_norm = parsed_title.lower()
        if parsed_norm in existing_slide_titles or parsed_norm in plain_text:
            return False
    return True


def _effective_scripture_font_size(element: ShapeElement, font: FontSpec | None) -> float | None:
    """Resolve body font size in canvas pixels, honoring scripture.scale defaults."""
    if font is not None and font.font_size is not None:
        return float(font.font_size)
    if element.scripture is not None:
        scale = element.scripture.scale or "md"
        return SCRIPTURE_SCALE_FONT_SIZES.get(scale, 20.0)
    if element.is_scripture:
        return SCRIPTURE_SCALE_FONT_SIZES["md"]
    return None


def _build_rpr_element(
    *,
    metrics: SlideMetrics,
    font_size_px: float | None,
    font_name: str | None,
    bold: bool | None,
    italic: bool | None,
    underline: bool | None,
    strike: bool | None,
    superscript: bool,
    subscript: bool,
    color_hex: str | None,
    color_opacity: float | None,
    highlight_hex: str | None,
    underline_color_hex: str | None = None,
) -> XmlElement:
    """Build an ECMA-376 compliant ``a:rPr`` element with canonical child ordering."""
    rpr = etree.Element(qn("a:rPr"), lang="en-US", dirty="0")
    if font_size_px is not None and font_size_px > 0:
        rpr.set("sz", str(metrics.font_sz_centipt(font_size_px)))
    if bold is True:
        rpr.set("b", "1")
    elif bold is False:
        rpr.set("b", "0")
    if italic is True:
        rpr.set("i", "1")
    elif italic is False:
        rpr.set("i", "0")
    if underline is True:
        rpr.set("u", "sng")
    if strike is True:
        rpr.set("strike", "sngStrike")
    if superscript:
        rpr.set("baseline", "30000")
    elif subscript:
        rpr.set("baseline", "-25000")

    # ECMA-376 CT_TextCharacterProperties child sequence:
    # solidFill -> highlight -> uFill -> latin -> ea -> cs
    if color_hex is not None:
        rpr.append(build_solid_fill(color_hex, color_opacity))
    if highlight_hex is not None:
        hl_el = etree.SubElement(rpr, qn("a:highlight"))
        etree.SubElement(hl_el, qn("a:srgbClr"), val=_strip_hash(highlight_hex))
    if underline and underline_color_hex is not None:
        u_fill = etree.SubElement(rpr, qn("a:uFill"))
        u_fill.append(build_solid_fill(underline_color_hex))

    typeface = map_export_font_name(font_name)
    etree.SubElement(rpr, qn("a:latin"), typeface=typeface)
    etree.SubElement(rpr, qn("a:cs"), typeface=typeface)
    return rpr


def _build_body_pr(
    *,
    font: FontSpec | None,
    padding: str | Number | None,
    metrics: SlideMetrics,
    default_wrap_square: bool = True,
) -> XmlElement:
    """Build an ``a:bodyPr`` element mapping word_wrap, v_align, and padding insets."""
    top_px, right_px, bottom_px, left_px = parse_padding_px(padding)
    body_pr = etree.Element(
        qn("a:bodyPr"),
        lIns=str(metrics.padding_emu(left_px)),
        tIns=str(metrics.padding_emu(top_px)),
        rIns=str(metrics.padding_emu(right_px)),
        bIns=str(metrics.padding_emu(bottom_px)),
        rtlCol="0",
    )

    if font is not None and (font.word_wrap is False or font.wrap is False):
        body_pr.set("wrap", "none")
    elif default_wrap_square:
        body_pr.set("wrap", "square")

    v_align: VerticalAlign = font.v_align if (font is not None and font.v_align) else "top"
    body_pr.set("anchor", _VALIGN_TO_OOXML.get(v_align, "t"))
    return body_pr


def _append_paragraphs_to_txbody(
    tx_body: XmlElement,
    styled_paragraphs: Sequence[tuple[_ParsedParagraph, Sequence[_PenOverride | None]]],
    *,
    font: FontSpec | None,
    default_font_size: float | None,
    default_color_hex: str | None,
    default_color_opacity: float | None,
    metrics: SlideMetrics,
    transparent_non_active: bool = False,
) -> None:
    """Append ``a:p`` / ``a:r`` nodes onto a ``txBody`` element."""
    block_font_name = font.font_name if font is not None else None
    block_bold = font.bold if font is not None else None
    block_italic = font.italic if font is not None else None
    block_underline = font.underline if font is not None else None
    block_align = font.align if font is not None else None

    if not styled_paragraphs:
        p_el = etree.SubElement(tx_body, qn("a:p"))
        if block_align and block_align in _ALIGN_TO_OOXML:
            etree.SubElement(p_el, qn("a:pPr"), algn=_ALIGN_TO_OOXML[block_align])
        etree.SubElement(p_el, qn("a:endParaRPr"), lang="en-US")
        return

    for para, overrides in styled_paragraphs:
        p_el = etree.SubElement(tx_body, qn("a:p"))
        algn_key = para.align or block_align
        if algn_key and algn_key in _ALIGN_TO_OOXML:
            etree.SubElement(p_el, qn("a:pPr"), algn=_ALIGN_TO_OOXML[algn_key])

        emitted_runs = 0
        for span, pen_ov in zip(para.spans, overrides, strict=True):
            if not span.text:
                continue
            emitted_runs += 1
            eff_size = span.font_size if span.font_size is not None else default_font_size
            eff_font = span.font_name if span.font_name is not None else block_font_name
            eff_bold = span.bold if span.bold is not None else block_bold
            eff_italic = span.italic if span.italic is not None else block_italic
            eff_underline = span.underline if span.underline is not None else block_underline
            eff_color = span.color_hex if span.color_hex is not None else default_color_hex
            eff_opacity = (
                span.color_opacity if span.color_hex is not None else default_color_opacity
            )
            eff_hl = span.highlight_hex
            eff_u_color: str | None = None

            if pen_ov is not None:
                if pen_ov.highlight_hex is not None:
                    eff_hl = pen_ov.highlight_hex
                if pen_ov.underline:
                    eff_underline = True
                    eff_u_color = pen_ov.underline_color_hex
                if pen_ov.bold:
                    eff_bold = True
                if pen_ov.italic:
                    eff_italic = True
                if pen_ov.color_hex is not None:
                    eff_color = pen_ov.color_hex
                    eff_opacity = pen_ov.color_opacity
                elif transparent_non_active and eff_color is None:
                    eff_color = "000000"
                    eff_opacity = None
            elif transparent_non_active:
                eff_color = eff_color or "000000"
                eff_opacity = 0.0
                eff_hl = None

            r_el = etree.SubElement(p_el, qn("a:r"))
            rpr = _build_rpr_element(
                metrics=metrics,
                font_size_px=eff_size,
                font_name=eff_font,
                bold=eff_bold,
                italic=eff_italic,
                underline=eff_underline,
                strike=span.strike,
                superscript=span.superscript,
                subscript=span.subscript,
                color_hex=eff_color,
                color_opacity=eff_opacity,
                highlight_hex=eff_hl,
                underline_color_hex=eff_u_color,
            )
            r_el.append(rpr)
            t_el = etree.SubElement(r_el, qn("a:t"))
            t_el.text = span.text

        end_rpr = etree.SubElement(p_el, qn("a:endParaRPr"), lang="en-US")
        if emitted_runs == 0 and default_font_size is not None and default_font_size > 0:
            end_rpr.set("sz", str(metrics.font_sz_centipt(default_font_size)))


def _format_scripture_header(element: ShapeElement) -> str | None:
    """Format the scripture title (+ optional version) string for header rendering."""
    meta = element.scripture
    if meta is None or not meta.title:
        return None
    title = sanitize_xml_text(meta.title).strip()
    if not title:
        return None
    if meta.version:
        ver = sanitize_xml_text(meta.version).strip()
        body_plain = normalize_plain_scripture_text(element.text or "").upper()
        if ver and ver.upper() not in title.upper() and f"({ver.upper()})" not in body_plain:
            return f"{title} ({ver})"
    return title


def build_txbody(
    element: ShapeElement,
    metrics: SlideMetrics,
    *,
    theme_colors: ThemeColorMap | Mapping[str, str] | None = None,
    tag: str = "p:txBody",
    prepend_scripture_title: bool = False,
    active_pens: Sequence[PenSpan] | None = None,
    transparent_non_active: bool = False,
) -> XmlElement:
    """Build a complete ``p:txBody`` (or ``a:txBody``) for a ShapeElement."""
    ns_tag = qn(tag) if ":" in tag else f"{{{P_NS}}}{tag}"
    tx_body = etree.Element(ns_tag)

    font = element.font
    padding = element.layout.padding if element.layout is not None else None
    tx_body.append(_build_body_pr(font=font, padding=padding, metrics=metrics))
    etree.SubElement(tx_body, qn("a:lstStyle"))

    default_align = font.align if font is not None else None
    default_font_size = _effective_scripture_font_size(element, font)
    default_color_hex, default_color_opacity = resolve_color(
        font.color if font is not None else None,
        font.color_value if font is not None else None,
        theme_colors=theme_colors,
    )

    body_paragraphs: list[_ParsedParagraph]
    if element.paragraphs:
        body_paragraphs = _convert_text_paragraphs(
            element.paragraphs,
            default_align=default_align,
            theme_colors=theme_colors,
        )
    elif element.text:
        body_paragraphs = _parse_html_to_paragraphs(
            element.text,
            align=default_align,
            theme_colors=theme_colors,
        )
    else:
        body_paragraphs = []

    pens_to_apply = list(active_pens) if active_pens is not None else collect_static_pens(element)
    styled_body = _apply_pens_to_paragraphs(
        body_paragraphs,
        pens_to_apply,
        theme_colors=theme_colors,
    )

    styled_all: list[tuple[_ParsedParagraph, Sequence[_PenOverride | None]]] = []
    if prepend_scripture_title:
        header_text = _format_scripture_header(element)
        if header_text:
            header_span = _ParsedSpan(
                text=header_text,
                font_size=default_font_size,
                bold=True,
                color_hex=default_color_hex,
                color_opacity=default_color_opacity,
            )
            if element.scripture is not None and element.scripture.inline and styled_body:
                first_para, first_ovs = styled_body[0]
                inline_span = _ParsedSpan(
                    text=f"{header_text} ",
                    font_size=default_font_size,
                    bold=True,
                    color_hex=default_color_hex,
                    color_opacity=default_color_opacity,
                )
                merged_para = _ParsedParagraph(
                    align=first_para.align,
                    spans=[inline_span, *first_para.spans],
                )
                styled_all.append((merged_para, [None, *first_ovs]))
                styled_all.extend(styled_body[1:])
            else:
                styled_all.append(
                    (_ParsedParagraph(align=default_align, spans=[header_span]), [None])
                )
                styled_all.extend(styled_body)
        else:
            styled_all.extend(styled_body)
    else:
        styled_all.extend(styled_body)

    _append_paragraphs_to_txbody(
        tx_body,
        styled_all,
        font=font,
        default_font_size=default_font_size,
        default_color_hex=default_color_hex,
        default_color_opacity=default_color_opacity,
        metrics=metrics,
        transparent_non_active=transparent_non_active,
    )
    return tx_body


def build_cell_txbody(
    cell: TableCell,
    metrics: SlideMetrics,
    *,
    theme_colors: ThemeColorMap | Mapping[str, str] | None = None,
) -> XmlElement:
    """Build a DrawingML ``a:txBody`` element for a TableCell."""
    tx_body = etree.Element(f"{{{A_NS}}}txBody")
    font = cell.font
    tx_body.append(_build_body_pr(font=font, padding=None, metrics=metrics))
    etree.SubElement(tx_body, qn("a:lstStyle"))

    default_align = font.align if font is not None else None
    default_font_size = float(font.font_size) if (font is not None and font.font_size) else None
    default_color_hex, default_color_opacity = resolve_color(
        font.color if font is not None else None,
        font.color_value if font is not None else None,
        theme_colors=theme_colors,
    )

    if cell.text:
        paras = _parse_html_to_paragraphs(
            cell.text,
            align=default_align,
            theme_colors=theme_colors,
        )
        styled: list[tuple[_ParsedParagraph, Sequence[_PenOverride | None]]] = [
            (para, [None] * len(para.spans)) for para in paras
        ]
    else:
        styled = []

    _append_paragraphs_to_txbody(
        tx_body,
        styled,
        font=font,
        default_font_size=default_font_size,
        default_color_hex=default_color_hex,
        default_color_opacity=default_color_opacity,
        metrics=metrics,
        transparent_non_active=False,
    )
    return tx_body


__all__ = [
    "DEFAULT_HIGHLIGHT_HEX",
    "DEFAULT_SLIDE_HEIGHT_EMU",
    "DEFAULT_SLIDE_WIDTH_EMU",
    "EMU_PER_CANVAS_PX",
    "EMU_PER_STROKE_PX",
    "SCRIPTURE_SCALE_FONT_SIZES",
    "SlideMetrics",
    "SteppedPenGroup",
    "build_cell_txbody",
    "build_solid_fill",
    "build_txbody",
    "collect_static_pens",
    "collect_stepped_pen_groups",
    "map_export_font_name",
    "parse_padding_px",
    "resolve_color",
    "sanitize_xml_text",
    "should_prepend_scripture_title",
]
