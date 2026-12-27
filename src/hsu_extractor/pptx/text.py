"""Pure lxml DrawingML text extraction, Unicode normalization, HTML markup, and typography."""

from __future__ import annotations

import html
import re
from collections.abc import Mapping
from dataclasses import dataclass
from typing import Any

from hsu_extractor.domain.elements import TextParagraph, TextRun
from hsu_extractor.domain.geometry import BoundingBox
from hsu_extractor.domain.styles import ColorValue, FontSpec, TextAlign, VerticalAlign
from hsu_extractor.pptx.namespaces import XmlElement, elem_find_child, find, findall, local_name

# Standard 96 DPI CSS pixel conversion from PowerPoint points (1/72 inch).
PT_TO_CSS_PX = 96.0 / 72.0

# Wrap inference heuristic defaults for long single-line text boxes.
WRAP_MIN_TEXT_LENGTH = 40
WRAP_AVG_CHAR_WIDTH_EM = 0.52
WRAP_FALLBACK_FONT_SIZE_PX = 20

# Default sans-serif fonts represented by bundled Arimo in MBS.
DEFAULT_OMITTED_FONTS: frozenset[str] = frozenset(
    {"arial", "arial bold", "helvetica", "helvetica neue"}
)

# PowerPoint theme font placeholder prefixes (+mj-lt, +mn-lt, +mj-ea, +mn-ea, +mj-cs, +mn-cs).
_THEME_FONT_PREFIXES = ("+mj-", "+mn-")

# Canonical MBS font family remappings for explicit non-default PowerPoint fonts.
_MBS_FONT_FAMILY_MAP: dict[str, str] = {
    "arial black": "Archivo Black",
}

# DrawingML scheme color aliases -> MSO_THEME_COLOR keys and canonical scheme names.
_SCHEME_COLOR_TO_MSO_KEY: dict[str, str] = {
    "tx1": "TEXT_1 (13)",
    "dk1": "TEXT_1 (13)",
    "bg1": "BACKGROUND_1 (14)",
    "lt1": "BACKGROUND_1 (14)",
    "tx2": "TEXT_2 (15)",
    "dk2": "TEXT_2 (15)",
    "bg2": "BACKGROUND_2 (16)",
    "lt2": "BACKGROUND_2 (16)",
    "accent1": "ACCENT_1 (5)",
    "accent2": "ACCENT_2 (6)",
    "accent3": "ACCENT_3 (7)",
    "accent4": "ACCENT_4 (8)",
    "accent5": "ACCENT_5 (9)",
    "accent6": "ACCENT_6 (10)",
    "hlink": "HYPERLINK (11)",
    "folhlink": "FOLLOWED_HYPERLINK (12)",
}

_SCHEME_COLOR_ALIASES: dict[str, tuple[str, ...]] = {
    "tx1": ("tx1", "dk1"),
    "dk1": ("dk1", "tx1"),
    "bg1": ("bg1", "lt1"),
    "lt1": ("lt1", "bg1"),
    "tx2": ("tx2", "dk2"),
    "dk2": ("dk2", "tx2"),
    "bg2": ("bg2", "lt2"),
    "lt2": ("lt2", "bg2"),
    "folhlink": ("folHlink", "folhlink"),
}

# Inline flow HTML tags that require font.wrap = True in MBS Fragments.
INLINE_FLOW_TAG_RE = re.compile(r"<(?:br|em|strong|u|sup|sub)\b", re.IGNORECASE)

# Leading "{Book} {Chapter}:{VerseOrRange}" followed by scripture body text.
SCRIPTURE_REFERENCE_PLUS_TEXT_RE = re.compile(
    r"^\s*(?:[1-3]\s+)?[A-Za-z][A-Za-z'’.-]*(?:\s+[A-Za-z][A-Za-z'’.-]*)*\s+"
    r"\d{1,3}:\d{1,3}(?:[-–]\d{1,3})?(?:\s*,\s*\d{1,3}(?:[-–]\d{1,3})?)*"
    r"(?:\s*[:—-]\s*|\s+).+",
    re.IGNORECASE,
)

_HTML_TOKEN_RE = re.compile(r"(<[^>]+>)")
_EMPTY_WRAPPER_RE = re.compile(r"<(strong|em|u|s)\s*>\s*</\1>")
_BR_TAG_RE = re.compile(r"<br\s*/?>", re.IGNORECASE)
_TRIPLE_BR_RE = re.compile(r"(?:<br\s*/?>\s*){3,}", re.IGNORECASE)
_VERSE_MARKER_SUP_RE = re.compile(r"^\s*\[?\d{1,3}\]?\s*$")
_ALPHA_WORD_RE = re.compile(r"[A-Za-z]{2,}")

_TITLE_PLACEHOLDER_TYPES: frozenset[str] = frozenset({"title", "ctrTitle"})
_BODY_PLACEHOLDER_TYPES: frozenset[str] = frozenset({"body", "subTitle", "obj"})

_ANCHOR_MAP: dict[str, VerticalAlign] = {
    "t": "top",
    "ctr": "middle",
    "b": "bottom",
}

_ALIGN_MAP: dict[str, TextAlign] = {
    "l": "left",
    "ctr": "center",
    "r": "right",
}


@dataclass(frozen=True)
class RunFormat:
    """Resolved formatting flags for a single DrawingML text run."""

    bold: bool | None = None
    italic: bool | None = None
    underline: bool | None = None
    strike: bool | None = None
    superscript: bool = False
    subscript: bool = False
    color: str | None = None
    color_value: ColorValue | None = None
    theme_color: str | None = None
    font_name: str | None = None
    font_size_pt: float | None = None


@dataclass(frozen=True)
class ExtractedRun:
    """Single normalized text run or line break extracted from a DrawingML paragraph."""

    text: str
    fmt: RunFormat
    is_break: bool = False


def scale_font_size_pt(points: float, scale_factor: float = 1.0) -> float:
    """Convert PowerPoint points to 96 DPI CSS pixels scaled to the target canvas."""
    return round(points * PT_TO_CSS_PX * scale_factor, 1)


def scale_ooxml_font_size(sz_hundredths_pt: int | str, scale_factor: float = 1.0) -> float | None:
    """Convert an OOXML font size attribute (1/100 pt) to scaled CSS pixels."""
    try:
        points = int(sz_hundredths_pt) / 100.0
    except (TypeError, ValueError):
        return None
    if points <= 0:
        return None
    return scale_font_size_pt(points, scale_factor)


def normalize_font_name(typeface: str | None, *, omit_defaults: bool = True) -> str | None:
    """Normalize a PowerPoint typeface name, optionally omitting default and theme fonts."""
    if not typeface:
        return None
    cleaned = typeface.strip()
    if not cleaned:
        return None
    lower = cleaned.lower()
    if omit_defaults:
        if lower.startswith(_THEME_FONT_PREFIXES):
            return None
        if lower in DEFAULT_OMITTED_FONTS:
            return None
    return cleaned


def map_mbs_font_name(typeface: str | None) -> str | None:
    """Map a PowerPoint typeface name to its canonical MBS font family name."""
    normalized = normalize_font_name(typeface, omit_defaults=True)
    if normalized is None:
        return None
    return _MBS_FONT_FAMILY_MAP.get(normalized.lower(), normalized)


def resolve_scheme_color(
    scheme_val: str | None,
    theme_colors: Mapping[str, str] | None = None,
    *,
    default: str | None = None,
) -> str | None:
    """Resolve a DrawingML scheme color name (e.g. 'tx1', 'dk1', 'accent1') to '#RRGGBB'."""
    if not scheme_val:
        return default
    if not theme_colors:
        return default

    if scheme_val in theme_colors:
        return theme_colors[scheme_val]

    lower = scheme_val.lower()
    for alias in _SCHEME_COLOR_ALIASES.get(lower, (lower,)):
        if alias in theme_colors:
            return theme_colors[alias]

    mso_key = _SCHEME_COLOR_TO_MSO_KEY.get(lower)
    if mso_key and mso_key in theme_colors:
        return theme_colors[mso_key]

    # Case-insensitive fallback over theme_colors keys.
    for key, hex_val in theme_colors.items():
        if key.lower() == lower:
            return hex_val

    return default


def extract_color_from_solid_fill(
    solid_fill: XmlElement | None,
    theme_colors: Mapping[str, str] | None = None,
    *,
    scheme_fallback: str | None = None,
) -> ColorValue | None:
    """Extract a ColorValue from an OOXML a:solidFill element."""
    if solid_fill is None:
        return None

    def _read_opacity(clr_elem: XmlElement) -> float | None:
        alpha = find(clr_elem, "a:alpha")
        if alpha is None:
            return None
        val = alpha.get("val")
        if not val:
            return None
        try:
            pct = int(val) / 100000.0
        except ValueError:
            return None
        return round(pct, 4) if pct < 1.0 else None

    srgb = find(solid_fill, "a:srgbClr")
    if srgb is not None:
        val = srgb.get("val")
        if val:
            return ColorValue(hex=f"#{val.upper()}", opacity=_read_opacity(srgb))

    scheme = find(solid_fill, "a:schemeClr")
    if scheme is not None:
        scheme_val = scheme.get("val")
        if scheme_val:
            resolved = resolve_scheme_color(scheme_val, theme_colors, default=scheme_fallback)
            return ColorValue(
                hex=resolved,
                theme_color=scheme_val,
                opacity=_read_opacity(scheme),
            )

    sys_clr = find(solid_fill, "a:sysClr")
    if sys_clr is not None:
        last_clr = sys_clr.get("lastClr")
        if last_clr:
            return ColorValue(hex=f"#{last_clr.upper()}", opacity=_read_opacity(sys_clr))

    return None


def normalize_unicode_text(text: str) -> str:
    """Normalize typographic Unicode characters and line endings to plain equivalents."""
    if not text:
        return text
    # Normalize CRLF / CR / vertical-tab soft line breaks.
    text = text.replace("\r\n", "\n")
    text = text.replace("\r", "\n")
    text = text.replace("\x0b", "\n")
    # Smart quotes and apostrophes -> straight ASCII quotes.
    text = text.replace("\u201c", '"')
    text = text.replace("\u201d", '"')
    text = text.replace("\u2018", "'")
    text = text.replace("\u2019", "'")
    # En-dash / em-dash -> ASCII hyphen / double-hyphen.
    text = text.replace("\u2013", "-")
    text = text.replace("\u2014", "--")
    # Ellipsis variants -> three periods.
    text = text.replace("\u2026", "...")
    text = text.replace("\u22ef", "...")
    # Non-breaking space -> regular space.
    text = text.replace("\u00a0", " ")
    # ASCII arrow sequences -> Unicode arrows (longer patterns first).
    text = text.replace("-->", "→")
    text = text.replace("->>", "→")
    text = text.replace("->", "→")
    text = text.replace("=>", "⇒")
    return text


def looks_like_scripture_reference_with_text(text: str | None) -> bool:
    """Return True when text starts with a scripture reference followed by passage text."""
    if not isinstance(text, str) or not text.strip():
        return False
    single_line = " ".join(text.split())
    return bool(SCRIPTURE_REFERENCE_PLUS_TEXT_RE.match(single_line))


def has_inline_flow_markup(text: str | None) -> bool:
    """Return True when text contains inline HTML flow markup tags."""
    if not text:
        return False
    return bool(INLINE_FLOW_TAG_RE.search(text))


def is_whole_block_wrapped_in_tag(text: str, tag: str) -> bool:
    """Return True when all non-whitespace text characters are enclosed within <tag>...</tag>."""
    if not text:
        return False
    tag_lower = tag.lower()
    open_tag = f"<{tag_lower}>"
    close_tag = f"</{tag_lower}>"

    depth = 0
    saw_non_ws = False
    for token in _HTML_TOKEN_RE.split(text):
        if not token:
            continue
        if token.startswith("<") and token.endswith(">"):
            tok_lower = token.lower().strip()
            if tok_lower == open_tag or tok_lower.startswith(f"<{tag_lower} "):
                depth += 1
            elif tok_lower == close_tag:
                depth = max(0, depth - 1)
        else:
            if token.strip():
                saw_non_ws = True
                if depth <= 0:
                    return False

    return saw_non_ws


def strip_html_tag(text: str, tag: str) -> str:
    """Remove all opening and closing tags for a specific inline HTML element."""
    pattern = re.compile(rf"</?{re.escape(tag)}\b[^>]*>", re.IGNORECASE)
    return pattern.sub("", text)


def dedup_whole_block_bold(text: str, font: FontSpec | None) -> str:
    """Remove redundant whole-block <strong> tags when block-level font.bold is True."""
    if not text or font is None or font.bold is not True:
        return text
    if not is_whole_block_wrapped_in_tag(text, "strong"):
        return text
    stripped = strip_html_tag(text, "strong")
    return normalize_fragment_markup(stripped)


def should_force_font_wrap(
    text: str | None,
    layout: BoundingBox | Mapping[str, Any] | None = None,
    font_size: float | None = None,
    *,
    check_inline_markup: bool = True,
) -> bool:
    """Return True when text requires wrapping based on markup, breaks, or width overflow."""
    if not text:
        return False

    if check_inline_markup and has_inline_flow_markup(text):
        return True

    normalized_text = text.replace("\r\n", "\n").replace("\r", "\n").replace("\x0b", "\n")
    if "\n" in normalized_text:
        return True

    if layout is None:
        return False

    width = layout.width if isinstance(layout, BoundingBox) else layout.get("width")
    if not isinstance(width, (int, float)) or width <= 0:
        return False

    compact_text = " ".join(html.unescape(normalized_text).split())
    if len(compact_text) < WRAP_MIN_TEXT_LENGTH:
        return False

    size_px = (
        float(font_size)
        if isinstance(font_size, (int, float)) and font_size > 0
        else float(WRAP_FALLBACK_FONT_SIZE_PX)
    )
    avg_char_width = max(size_px * WRAP_AVG_CHAR_WIDTH_EM, 1.0)
    estimated_chars_per_line = max(int(width / avg_char_width), 1)
    longest_line_len = max((len(part) for part in compact_text.split("\n")), default=0)
    return longest_line_len > estimated_chars_per_line


def apply_inline_markup_wrap(text: str | None, font: FontSpec | None) -> FontSpec | None:
    """Set font.wrap = True whenever text contains inline flow HTML markup."""
    if not has_inline_flow_markup(text):
        return font
    if font is None:
        return FontSpec(wrap=True)
    if font.wrap is True:
        return font
    return font.model_copy(update={"wrap": True})


def postprocess_text_and_font(
    text: str | None,
    font: FontSpec | None,
    *,
    layout: BoundingBox | Mapping[str, Any] | None = None,
    is_scripture: bool = False,
) -> tuple[str | None, FontSpec | None]:
    """Apply whole-block bold deduplication and inline-markup/overflow wrap rules.

    Suitable for both pure-XML extraction results and merged adapter results.
    """
    if not text:
        return text, font

    updated_text = text
    if not is_scripture:
        updated_text = dedup_whole_block_bold(updated_text, font)

    updated_font = apply_inline_markup_wrap(updated_text, font)
    if (
        updated_font is not None
        and updated_font.wrap is None
        and should_force_font_wrap(
            updated_text,
            layout,
            float(updated_font.font_size) if updated_font.font_size is not None else None,
        )
    ):
        updated_font = updated_font.model_copy(update={"wrap": True})
    elif updated_font is None and should_force_font_wrap(updated_text, layout, None):
        updated_font = FontSpec(wrap=True)

    return updated_text, updated_font


def extract_run_format_from_rpr(
    rpr: XmlElement | None,
    base_format: RunFormat | None = None,
    *,
    theme_colors: Mapping[str, str] | None = None,
) -> RunFormat:
    """Extract run formatting flags from an OOXML a:rPr or a:defRPr element."""
    bold = base_format.bold if base_format else None
    italic = base_format.italic if base_format else None
    underline = base_format.underline if base_format else None
    strike = base_format.strike if base_format else None
    superscript = base_format.superscript if base_format else False
    subscript = base_format.subscript if base_format else False
    color = base_format.color if base_format else None
    color_value = base_format.color_value if base_format else None
    theme_color = base_format.theme_color if base_format else None
    font_name = base_format.font_name if base_format else None
    font_size_pt = base_format.font_size_pt if base_format else None

    if rpr is None:
        return RunFormat(
            bold=bold,
            italic=italic,
            underline=underline,
            strike=strike,
            superscript=superscript,
            subscript=subscript,
            color=color,
            color_value=color_value,
            theme_color=theme_color,
            font_name=font_name,
            font_size_pt=font_size_pt,
        )

    b_attr = rpr.get("b")
    if b_attr == "1":
        bold = True
    elif b_attr == "0":
        bold = False

    i_attr = rpr.get("i")
    if i_attr == "1":
        italic = True
    elif i_attr == "0":
        italic = False

    u_attr = rpr.get("u")
    if u_attr is not None:
        underline = u_attr != "none"

    strike_attr = rpr.get("strike")
    if strike_attr is not None:
        strike = strike_attr != "noStrike"

    baseline_attr = rpr.get("baseline")
    if baseline_attr is not None:
        try:
            baseline = int(baseline_attr)
            if baseline > 0:
                superscript = True
                subscript = False
            elif baseline < 0:
                subscript = True
                superscript = False
            else:
                superscript = False
                subscript = False
        except ValueError:
            pass

    sz_attr = rpr.get("sz")
    if sz_attr is not None:
        try:
            pts = int(sz_attr) / 100.0
            if pts > 0:
                font_size_pt = pts
        except ValueError:
            pass

    latin = find(rpr, "a:latin")
    if latin is not None:
        typeface = latin.get("typeface")
        if typeface:
            font_name = typeface

    solid_fill = find(rpr, "a:solidFill")
    if solid_fill is not None:
        clr_val = extract_color_from_solid_fill(solid_fill, theme_colors)
        if clr_val is not None:
            color_value = clr_val
            if clr_val.hex is not None:
                color = clr_val.hex
                theme_color = None
            elif clr_val.theme_color is not None:
                color = None
                theme_color = clr_val.theme_color

    return RunFormat(
        bold=bold,
        italic=italic,
        underline=underline,
        strike=strike,
        superscript=superscript,
        subscript=subscript,
        color=color,
        color_value=color_value,
        theme_color=theme_color,
        font_name=font_name,
        font_size_pt=font_size_pt,
    )


def format_run_as_html(
    text: str,
    fmt: RunFormat,
    *,
    scripture_mode: bool = False,
) -> tuple[str, bool]:
    """Render a normalized text run into minimal Fragment-friendly inline HTML."""
    escaped = html.escape(text, quote=False)
    if not escaped:
        return escaped, False

    has_formatting = False
    content = escaped
    has_scripture_marker = False

    if fmt.subscript:
        has_formatting = True
        has_scripture_marker = True
        content = f"<sub>{content}</sub>"
    elif fmt.superscript:
        has_formatting = True
        has_scripture_marker = True
        content = f"<sup>{content}</sup>"

    if scripture_mode and has_scripture_marker:
        return content, has_formatting

    if fmt.strike:
        has_formatting = True
        content = f"<s>{content}</s>"
    if fmt.underline:
        has_formatting = True
        content = f"<u>{content}</u>"
    if fmt.italic:
        has_formatting = True
        content = f"<em>{content}</em>"
    if fmt.bold:
        has_formatting = True
        content = f"<strong>{content}</strong>"

    return content, has_formatting


def normalize_fragment_markup(text: str) -> str:
    """Normalize inline HTML markup by collapsing adjacent identical tags and breaks."""
    if not text:
        return text

    normalized = text.replace("\n", "<br>")
    for tag in ("strong", "em", "u", "s"):
        normalized = normalized.replace(f"</{tag}><{tag}>", "")

    normalized = _EMPTY_WRAPPER_RE.sub("", normalized)
    normalized = _BR_TAG_RE.sub("<br>", normalized)
    normalized = _TRIPLE_BR_RE.sub("<br><br>", normalized)
    return normalized


def extract_runs_from_txbody(
    tx_body: XmlElement,
    *,
    theme_colors: Mapping[str, str] | None = None,
) -> list[list[ExtractedRun]]:
    """Extract normalized paragraph runs and line breaks from a p:txBody or a:txBody element."""
    paragraphs: list[list[ExtractedRun]] = []

    for para in findall(tx_body, "a:p"):
        ppr = find(para, "a:pPr")
        def_rpr = find(ppr, "a:defRPr") if ppr is not None else None
        para_default = extract_run_format_from_rpr(def_rpr, theme_colors=theme_colors)

        para_runs: list[ExtractedRun] = []
        for node in para:
            tag = local_name(node)
            if tag in ("r", "fld"):
                text_node = find(node, "a:t")
                if text_node is not None and text_node.text:
                    run_text = normalize_unicode_text(text_node.text)
                    rpr = find(node, "a:rPr")
                    run_fmt = extract_run_format_from_rpr(
                        rpr,
                        para_default,
                        theme_colors=theme_colors,
                    )
                    para_runs.append(ExtractedRun(text=run_text, fmt=run_fmt))
            elif tag == "br":
                para_runs.append(ExtractedRun(text="\n", fmt=para_default, is_break=True))

        paragraphs.append(para_runs)

    return paragraphs


def get_plain_text_from_txbody(tx_body: XmlElement | None) -> str:
    """Extract plain normalized text from a p:txBody or a:txBody element."""
    if tx_body is None:
        return ""

    paragraph_texts: list[str] = []
    for para in findall(tx_body, "a:p"):
        parts: list[str] = []
        for node in para:
            tag = local_name(node)
            if tag in ("r", "fld"):
                text_node = find(node, "a:t")
                if text_node is not None and text_node.text:
                    parts.append(text_node.text)
            elif tag == "br":
                parts.append("\n")
        paragraph_texts.append("".join(parts))

    return normalize_unicode_text("\n".join(paragraph_texts).strip())


def get_plain_text_from_shape_xml(shape_elem: XmlElement) -> str:
    """Extract plain normalized text from a p:sp shape XML element."""
    tx_body = find(shape_elem, ".//p:txBody")
    if tx_body is None:
        tx_body = find(shape_elem, ".//a:txBody")
    return get_plain_text_from_txbody(tx_body)


def has_superscript_run_in_txbody(tx_body: XmlElement | None) -> bool:
    """Return True if any text run or field in tx_body has positive superscript baseline."""
    if tx_body is None:
        return False

    for para in findall(tx_body, "a:p"):
        ppr = find(para, "a:pPr")
        def_rpr = find(ppr, "a:defRPr") if ppr is not None else None
        para_default = extract_run_format_from_rpr(def_rpr)

        for node in para:
            tag = local_name(node)
            if tag in ("r", "fld"):
                rpr = find(node, "a:rPr")
                run_fmt = extract_run_format_from_rpr(rpr, para_default)
                if run_fmt.superscript:
                    return True
    return False


def has_scripture_verse_superscript(tx_body: XmlElement | None) -> bool:
    """Return True if tx_body contains a genuine scripture verse-number superscript run.

    Matches numeric verse markers (e.g. ``1``, ``21``, ``[12]``) accompanied by passage text
    while excluding ordinal suffixes (``st``, ``nd``, ``rd``, ``th``), time/unit labels,
    parenthetical notes, and math/scientific exponents (``c^2``, ``E=MC^2``, ``10^2``).
    """
    if tx_body is None:
        return False

    paragraphs = extract_runs_from_txbody(tx_body)
    plain_non_sup_words = _ALPHA_WORD_RE.findall(
        " ".join(
            run.text
            for para in paragraphs
            for run in para
            if not run.is_break and not run.fmt.superscript
        )
    )
    if not plain_non_sup_words:
        return False

    for p_idx, para in enumerate(paragraphs):
        idx = 0
        prev_non_sup_char: str | None = None
        n = len(para)
        while idx < n:
            run = para[idx]
            if run.is_break:
                prev_non_sup_char = "\n"
                idx += 1
                continue
            if run.fmt.superscript:
                sup_parts: list[str] = []
                while idx < n and not para[idx].is_break and para[idx].fmt.superscript:
                    sup_parts.append(para[idx].text)
                    idx += 1
                sup_text = "".join(sup_parts)
                if not _VERSE_MARKER_SUP_RE.match(sup_text):
                    continue
                if prev_non_sup_char is not None and (
                    prev_non_sup_char.isalnum() or prev_non_sup_char == ")"
                ):
                    continue
                after_in_para = "".join(
                    r.text for r in para[idx:] if not r.is_break and not r.fmt.superscript
                )
                after_later = "".join(
                    r.text
                    for later_para in paragraphs[p_idx + 1 :]
                    for r in later_para
                    if not r.is_break and not r.fmt.superscript
                )
                if _ALPHA_WORD_RE.search(after_in_para) or (
                    len(plain_non_sup_words) >= 2 and _ALPHA_WORD_RE.search(after_later)
                ):
                    return True
            else:
                if run.text:
                    prev_non_sup_char = run.text[-1]
                idx += 1

    return False


def extract_text_and_markup_from_txbody(
    tx_body: XmlElement | None,
    *,
    scripture_mode: bool | None = None,
) -> tuple[str, bool]:
    """Extract inline HTML markup and detected scripture flag from a txBody element.

    When ``scripture_mode`` is None, scripture detection checks both leading scripture
    reference patterns and scripture verse-number superscripts. Passing an explicit bool
    overrides detection.
    """
    if tx_body is None:
        return "", False

    if scripture_mode is None:
        raw_text = get_plain_text_from_txbody(tx_body)
        detected_scripture = looks_like_scripture_reference_with_text(
            raw_text
        ) or has_scripture_verse_superscript(tx_body)
    else:
        detected_scripture = scripture_mode

    paragraph_html: list[str] = []
    for para_runs in extract_runs_from_txbody(tx_body):
        html_parts: list[str] = []
        for run in para_runs:
            if run.is_break:
                html_parts.append("<br>")
            else:
                run_html, _ = format_run_as_html(
                    run.text,
                    run.fmt,
                    scripture_mode=detected_scripture,
                )
                html_parts.append(run_html)
        paragraph_html.append("".join(html_parts))

    combined = "<br>".join(paragraph_html).strip()
    return normalize_fragment_markup(combined), detected_scripture


def extract_text_and_markup_from_shape_xml(
    shape_elem: XmlElement,
    *,
    scripture_mode: bool | None = None,
) -> tuple[str, bool]:
    """Extract inline HTML markup and detected scripture flag from a shape XML element."""
    tx_body = find(shape_elem, ".//p:txBody")
    if tx_body is None:
        tx_body = find(shape_elem, ".//a:txBody")
    return extract_text_and_markup_from_txbody(tx_body, scripture_mode=scripture_mode)


def _get_placeholder_info(shape_elem: XmlElement | None) -> tuple[bool, str | None, str | None]:
    """Return ``(is_placeholder, ph_type, ph_idx)`` for a shape element."""
    if shape_elem is None:
        return False, None, None
    ph = find(shape_elem, "p:nvSpPr/p:nvPr/p:ph")
    if ph is None:
        return False, None, None
    return True, ph.get("type"), ph.get("idx")


def _is_title_placeholder_xml(shape_elem: XmlElement | None) -> bool:
    """Return True if a p:sp element carries a title or center-title placeholder marker."""
    is_ph, ph_type, _ = _get_placeholder_info(shape_elem)
    return is_ph and ph_type in _TITLE_PLACEHOLDER_TYPES


def _find_matching_placeholder(
    root: XmlElement | None,
    ph_type: str | None,
    ph_idx: str | None,
) -> XmlElement | None:
    """Find the matching placeholder ``p:sp`` on a slide layout or slide master root."""
    if root is None:
        return None

    candidates: list[tuple[XmlElement, str | None, str | None]] = []
    for sp in findall(root, ".//p:sp"):
        ph = find(sp, "p:nvSpPr/p:nvPr/p:ph")
        if ph is not None:
            candidates.append((sp, ph.get("type"), ph.get("idx")))

    if not candidates:
        return None

    if ph_idx is not None:
        if ph_type is not None:
            for sp, c_type, c_idx in candidates:
                if c_idx == ph_idx and c_type == ph_type:
                    return sp
        for sp, c_type, c_idx in candidates:
            if c_idx == ph_idx and (ph_type is None or c_type is None or c_type == ph_type):
                return sp

    if ph_type is not None:
        for sp, c_type, _ in candidates:
            if c_type == ph_type:
                return sp
        alias_types: tuple[str, ...] = ()
        if ph_type == "ctrTitle":
            alias_types = ("title",)
        elif ph_type in ("subTitle", "obj"):
            alias_types = ("body",)
        for sp, c_type, _ in candidates:
            if c_type in alias_types:
                return sp
        return None

    for sp, c_type, _ in candidates:
        if c_type in (None, "body", "obj"):
            return sp
    return None


def _get_level_ppr(style_container: XmlElement | None, lvl: int) -> XmlElement | None:
    """Return ``a:lvl{lvl+1}pPr`` (or ``a:defPPr`` fallback) from a list/text style element."""
    if style_container is None:
        return None
    level_num = max(0, min(8, lvl)) + 1
    lvl_ppr = elem_find_child(style_container, f"a:lvl{level_num}pPr")
    if lvl_ppr is not None:
        return lvl_ppr
    return elem_find_child(style_container, "a:defPPr")


def _get_paragraph_level(para_elem: XmlElement | None) -> int:
    """Read the 0-based DrawingML paragraph outline level (`a:pPr@lvl`), defaulting to 0."""
    if para_elem is None:
        return 0
    ppr = elem_find_child(para_elem, "a:pPr")
    if ppr is None:
        return 0
    raw_lvl = ppr.get("lvl")
    if not raw_lvl:
        return 0
    try:
        return max(0, min(8, int(raw_lvl)))
    except ValueError:
        return 0


def _collect_inherited_ppr_chain(
    tx_body: XmlElement | None,
    *,
    shape_elem: XmlElement | None = None,
    lvl: int = 0,
    layout_root: XmlElement | None = None,
    master_root: XmlElement | None = None,
) -> tuple[list[XmlElement], XmlElement | None]:
    """Build ECMA-376 inherited paragraph-style chain from outermost master to shape lstStyle.

    Returns ``(ordered_ppr_chain, non_placeholder_other_style_ppr)`` where ``ordered_ppr_chain``
    runs from lowest priority (master ``txStyles``) to highest priority (shape ``a:lstStyle``).
    For non-placeholder shapes, ``p:otherStyle`` is returned separately so callers apply it only
    when no higher-priority level specifies ``sz``.
    """
    chain: list[XmlElement] = []
    other_style_ppr: XmlElement | None = None
    is_ph, ph_type, ph_idx = _get_placeholder_info(shape_elem)

    if is_ph:
        if master_root is not None:
            if ph_type in _TITLE_PLACEHOLDER_TYPES:
                style_tag = "p:txStyles/p:titleStyle"
            elif ph_type is None or ph_type in _BODY_PLACEHOLDER_TYPES:
                style_tag = "p:txStyles/p:bodyStyle"
            else:
                style_tag = "p:txStyles/p:otherStyle"
            master_tx_style = find(master_root, style_tag)
            master_lvl = _get_level_ppr(master_tx_style, lvl)
            if master_lvl is not None:
                chain.append(master_lvl)

            master_ph = _find_matching_placeholder(master_root, ph_type, ph_idx)
            if master_ph is not None:
                master_ph_lst = find(master_ph, "p:txBody/a:lstStyle")
                master_ph_lvl = _get_level_ppr(master_ph_lst, lvl)
                if master_ph_lvl is not None:
                    chain.append(master_ph_lvl)

        if layout_root is not None:
            layout_ph = _find_matching_placeholder(layout_root, ph_type, ph_idx)
            if layout_ph is not None:
                layout_ph_lst = find(layout_ph, "p:txBody/a:lstStyle")
                layout_ph_lvl = _get_level_ppr(layout_ph_lst, lvl)
                if layout_ph_lvl is not None:
                    chain.append(layout_ph_lvl)
    elif master_root is not None:
        other_style = find(master_root, "p:txStyles/p:otherStyle")
        other_style_ppr = _get_level_ppr(other_style, lvl)

    if tx_body is not None:
        shape_lst = elem_find_child(tx_body, "a:lstStyle")
        shape_lvl = _get_level_ppr(shape_lst, lvl)
        if shape_lvl is not None:
            chain.append(shape_lvl)

    return chain, other_style_ppr


def _resolve_paragraph_inheritance(
    tx_body: XmlElement,
    para_elem: XmlElement,
    *,
    shape_elem: XmlElement | None = None,
    layout_root: XmlElement | None = None,
    master_root: XmlElement | None = None,
    presentation_root: XmlElement | None = None,
    theme_colors: Mapping[str, str] | None = None,
) -> tuple[RunFormat, TextAlign | None, XmlElement | None]:
    """Resolve inherited base RunFormat, alignment, and optional otherStyle pPr for a paragraph."""
    lvl = _get_paragraph_level(para_elem)
    ppr_chain, other_style_ppr = _collect_inherited_ppr_chain(
        tx_body,
        shape_elem=shape_elem,
        lvl=lvl,
        layout_root=layout_root,
        master_root=master_root,
    )

    fmt = RunFormat()
    align: TextAlign | None = None

    is_ph, _, _ = _get_placeholder_info(shape_elem)
    if not is_ph and presentation_root is not None:
        default_text_style = find(presentation_root, "p:defaultTextStyle")
        default_lvl = _get_level_ppr(default_text_style, lvl)
        if default_lvl is not None:
            default_algn = default_lvl.get("algn")
            if default_algn in _ALIGN_MAP:
                align = _ALIGN_MAP[default_algn]

    for inherited_ppr in ppr_chain:
        algn = inherited_ppr.get("algn")
        if algn in _ALIGN_MAP:
            align = _ALIGN_MAP[algn]
        def_rpr = elem_find_child(inherited_ppr, "a:defRPr")
        if def_rpr is not None:
            fmt = extract_run_format_from_rpr(def_rpr, fmt, theme_colors=theme_colors)

    para_ppr = elem_find_child(para_elem, "a:pPr")
    if para_ppr is not None:
        algn = para_ppr.get("algn")
        if algn in _ALIGN_MAP:
            align = _ALIGN_MAP[algn]
        para_def_rpr = elem_find_child(para_ppr, "a:defRPr")
        if para_def_rpr is not None:
            fmt = extract_run_format_from_rpr(para_def_rpr, fmt, theme_colors=theme_colors)

    return fmt, align, other_style_ppr


def _apply_other_style_fallback(
    run_fmt: RunFormat,
    other_style_ppr: XmlElement | None,
    *,
    theme_colors: Mapping[str, str] | None = None,
) -> RunFormat:
    """Apply master ``p:otherStyle`` defaults only when no earlier level specified ``sz``."""
    if run_fmt.font_size_pt is not None or other_style_ppr is None:
        return run_fmt
    other_def_rpr = elem_find_child(other_style_ppr, "a:defRPr")
    if other_def_rpr is None:
        return run_fmt
    other_fmt = extract_run_format_from_rpr(other_def_rpr, theme_colors=theme_colors)
    if other_fmt.font_size_pt is None:
        return run_fmt
    has_color = run_fmt.color is not None or run_fmt.theme_color is not None
    return RunFormat(
        bold=run_fmt.bold if run_fmt.bold is not None else other_fmt.bold,
        italic=run_fmt.italic if run_fmt.italic is not None else other_fmt.italic,
        underline=run_fmt.underline if run_fmt.underline is not None else other_fmt.underline,
        strike=run_fmt.strike if run_fmt.strike is not None else other_fmt.strike,
        superscript=run_fmt.superscript,
        subscript=run_fmt.subscript,
        color=run_fmt.color if has_color else other_fmt.color,
        color_value=run_fmt.color_value if has_color else other_fmt.color_value,
        theme_color=run_fmt.theme_color if has_color else other_fmt.theme_color,
        font_name=run_fmt.font_name if run_fmt.font_name is not None else other_fmt.font_name,
        font_size_pt=other_fmt.font_size_pt,
    )


def _effective_run_bold(fmt: RunFormat) -> bool | None:
    """Resolve effective bold flag including bold-named typefaces when ``b`` is not explicit."""
    if fmt.bold is not None:
        return fmt.bold
    if fmt.font_name and "bold" in fmt.font_name.lower():
        return True
    return None


@dataclass(frozen=True)
class _ResolvedParaRun:
    """Resolved run text and inherited RunFormat inside a paragraph."""

    text: str
    fmt: RunFormat
    is_break: bool = False


def _resolve_txbody_paragraphs(
    tx_body: XmlElement,
    *,
    shape_elem: XmlElement | None = None,
    layout_root: XmlElement | None = None,
    master_root: XmlElement | None = None,
    presentation_root: XmlElement | None = None,
    theme_colors: Mapping[str, str] | None = None,
) -> list[tuple[TextAlign | None, RunFormat, list[_ResolvedParaRun]]]:
    """Resolve every paragraph's alignment, base format, and per-run inherited formats."""
    resolved: list[tuple[TextAlign | None, RunFormat, list[_ResolvedParaRun]]] = []
    for para in findall(tx_body, "a:p"):
        para_base, para_align, other_ppr = _resolve_paragraph_inheritance(
            tx_body,
            para,
            shape_elem=shape_elem,
            layout_root=layout_root,
            master_root=master_root,
            presentation_root=presentation_root,
            theme_colors=theme_colors,
        )
        para_runs: list[_ResolvedParaRun] = []
        for node in para:
            tag = local_name(node)
            if tag in ("r", "fld"):
                text_node = find(node, "a:t")
                raw_text = text_node.text if text_node is not None and text_node.text else ""
                rpr = find(node, "a:rPr")
                run_fmt = extract_run_format_from_rpr(
                    rpr,
                    para_base,
                    theme_colors=theme_colors,
                )
                run_fmt = _apply_other_style_fallback(
                    run_fmt,
                    other_ppr,
                    theme_colors=theme_colors,
                )
                para_runs.append(
                    _ResolvedParaRun(
                        text=normalize_unicode_text(raw_text),
                        fmt=run_fmt,
                    )
                )
            elif tag == "br":
                para_runs.append(_ResolvedParaRun(text="\n", fmt=para_base, is_break=True))
        resolved.append((para_align, para_base, para_runs))
    return resolved


def extract_styled_paragraphs_from_txbody(
    tx_body: XmlElement | None,
    *,
    scale_factor: float = 1.0,
    theme_colors: Mapping[str, str] | None = None,
    shape_elem: XmlElement | None = None,
    layout_root: XmlElement | None = None,
    master_root: XmlElement | None = None,
    presentation_root: XmlElement | None = None,
    omit_default_fonts: bool = True,
) -> list[TextParagraph]:
    """Extract typed ``TextParagraph``/``TextRun`` list when a shape has mixed formatting.

    Returns a non-empty list when non-whitespace runs/paragraphs exhibit distinct font sizes,
    distinct colors, distinct explicit font families, or distinct paragraph alignments; returns
    an empty list for uniformly styled shapes.
    """
    if tx_body is None:
        return []

    resolved_paras = _resolve_txbody_paragraphs(
        tx_body,
        shape_elem=shape_elem,
        layout_root=layout_root,
        master_root=master_root,
        presentation_root=presentation_root,
        theme_colors=theme_colors,
    )
    if not resolved_paras:
        return []

    out_paragraphs: list[TextParagraph] = []
    for para_align, _para_base, para_runs in resolved_paras:
        # Split DrawingML soft breaks (<a:br/>) into distinct paragraph lines with the same align.
        line_groups: list[list[TextRun]] = [[]]
        for prun in para_runs:
            if prun.is_break:
                line_groups.append([])
                continue
            if not prun.text:
                continue
            eff_bold = _effective_run_bold(prun.fmt)
            size_px = (
                scale_font_size_pt(prun.fmt.font_size_pt, scale_factor)
                if prun.fmt.font_size_pt is not None
                else None
            )
            norm_font = normalize_font_name(
                prun.fmt.font_name,
                omit_defaults=omit_default_fonts,
            )
            text_run = TextRun(
                text=prun.text,
                font_size=size_px,
                font_name=norm_font,
                bold=True if eff_bold is True else None,
                italic=True if prun.fmt.italic is True else None,
                underline=True if prun.fmt.underline is True else None,
                superscript=True if prun.fmt.superscript else None,
                subscript=True if prun.fmt.subscript else None,
                color=prun.fmt.color,
            )
            current_line = line_groups[-1]
            if current_line and (
                current_line[-1].font_size == text_run.font_size
                and current_line[-1].font_name == text_run.font_name
                and current_line[-1].bold == text_run.bold
                and current_line[-1].italic == text_run.italic
                and current_line[-1].underline == text_run.underline
                and current_line[-1].superscript == text_run.superscript
                and current_line[-1].subscript == text_run.subscript
                and current_line[-1].color == text_run.color
            ):
                prev = current_line[-1]
                current_line[-1] = prev.model_copy(update={"text": prev.text + text_run.text})
            else:
                current_line.append(text_run)

        for runs_in_line in line_groups:
            out_paragraphs.append(TextParagraph(align=para_align, runs=runs_in_line))

    # Strip leading and trailing empty spacer paragraphs while keeping interior breaks.
    while out_paragraphs and not any(r.text.strip() for r in out_paragraphs[0].runs):
        out_paragraphs.pop(0)
    while out_paragraphs and not any(r.text.strip() for r in out_paragraphs[-1].runs):
        out_paragraphs.pop()

    if not out_paragraphs:
        return []

    non_ws_runs = [r for p in out_paragraphs for r in p.runs if r.text.strip()]
    if not non_ws_runs:
        return []

    distinct_sizes = {r.font_size for r in non_ws_runs if r.font_size is not None}
    distinct_colors = {r.color.upper() for r in non_ws_runs if r.color is not None}
    distinct_fonts = {r.font_name for r in non_ws_runs}
    distinct_aligns = {
        p.align for p in out_paragraphs if any(r.text.strip() for r in p.runs)
    }

    has_mixed_formatting = (
        len(distinct_sizes) > 1
        or len(distinct_colors) > 1
        or len(distinct_fonts) > 1
        or len(distinct_aligns) > 1
    )
    if not has_mixed_formatting:
        return []
    return out_paragraphs


def extract_styled_paragraphs_from_shape_xml(
    shape_elem: XmlElement,
    *,
    scale_factor: float = 1.0,
    theme_colors: Mapping[str, str] | None = None,
    layout_root: XmlElement | None = None,
    master_root: XmlElement | None = None,
    presentation_root: XmlElement | None = None,
    omit_default_fonts: bool = True,
) -> list[TextParagraph]:
    """Extract typed mixed-format ``TextParagraph`` entries from a ``p:sp`` XML element."""
    tx_body = find(shape_elem, ".//p:txBody")
    if tx_body is None:
        tx_body = find(shape_elem, ".//a:txBody")
    return extract_styled_paragraphs_from_txbody(
        tx_body,
        scale_factor=scale_factor,
        theme_colors=theme_colors,
        shape_elem=shape_elem,
        layout_root=layout_root,
        master_root=master_root,
        presentation_root=presentation_root,
        omit_default_fonts=omit_default_fonts,
    )


def extract_font_from_txbody(
    tx_body: XmlElement | None,
    *,
    scale_factor: float = 1.0,
    theme_colors: Mapping[str, str] | None = None,
    layout: BoundingBox | Mapping[str, Any] | None = None,
    omit_default_fonts: bool = True,
    is_title_placeholder: bool = False,
    text_override: str | None = None,
    shape_elem: XmlElement | None = None,
    layout_root: XmlElement | None = None,
    master_root: XmlElement | None = None,
    presentation_root: XmlElement | None = None,
    infer_wrap_from_text: bool = True,
) -> FontSpec | None:
    """Extract block-level FontSpec from a p:txBody or a:txBody element.

    Walks ECMA-376 run/paragraph/lstStyle/layout/master/presentation inheritance and sets
    block-level ``bold``, ``italic``, and ``underline`` strictly when every non-whitespace
    run shares that attribute.
    """
    if tx_body is None:
        return None

    v_align: VerticalAlign | None = None
    align: TextAlign | None = None
    wrap: bool | None = None
    word_wrap: bool | None = None
    font_size: float | None = None
    font_name: str | None = None
    bold: bool | None = None
    italic: bool | None = None
    underline: bool | None = None
    color: str | None = None
    color_value: ColorValue | None = None
    theme_color: str | None = None

    body_pr = find(tx_body, "a:bodyPr")
    raw_body_wrap: str | None = None
    if body_pr is not None:
        anchor = body_pr.get("anchor")
        if anchor in _ANCHOR_MAP:
            v_align = _ANCHOR_MAP[anchor]
        raw_body_wrap = body_pr.get("wrap")
        if raw_body_wrap == "square":
            wrap = True

    resolved_paras = _resolve_txbody_paragraphs(
        tx_body,
        shape_elem=shape_elem,
        layout_root=layout_root,
        master_root=master_root,
        presentation_root=presentation_root,
        theme_colors=theme_colors,
    )
    if resolved_paras:
        align = resolved_paras[0][0]

    # Collect non-whitespace runs across all paragraphs, falling back to all runs if empty.
    non_ws_runs: list[_ResolvedParaRun] = []
    all_runs: list[_ResolvedParaRun] = []
    for _p_align, _p_base, p_runs in resolved_paras:
        for prun in p_runs:
            if prun.is_break:
                continue
            all_runs.append(prun)
            if prun.text.strip():
                non_ws_runs.append(prun)

    effective_runs = non_ws_runs if non_ws_runs else all_runs
    if raw_body_wrap == "none" and effective_runs:
        word_wrap = False
    primary_fmt: RunFormat | None = None
    if effective_runs:
        primary_fmt = effective_runs[0].fmt
    elif resolved_paras:
        primary_fmt = resolved_paras[0][1]

    if primary_fmt is not None:
        if primary_fmt.font_size_pt is not None:
            font_size = scale_font_size_pt(primary_fmt.font_size_pt, scale_factor)
        font_name = normalize_font_name(
            primary_fmt.font_name,
            omit_defaults=omit_default_fonts,
        )
        if primary_fmt.color_value is not None:
            color_value = primary_fmt.color_value
        if primary_fmt.color is not None:
            color = primary_fmt.color
            theme_color = None
        elif primary_fmt.theme_color is not None:
            theme_color = primary_fmt.theme_color

    # Set block-level bold/italic/underline strictly when ALL non-empty runs share the flag.
    if effective_runs:
        bold_states = [_effective_run_bold(r.fmt) for r in effective_runs]
        if all(state is True for state in bold_states) or (
            is_title_placeholder
            and all(state is not False for state in bold_states)
            and any(state is None for state in bold_states)
        ):
            bold = True

        if all(r.fmt.italic is True for r in effective_runs):
            italic = True
        if all(r.fmt.underline is True for r in effective_runs):
            underline = True
    elif primary_fmt is not None:
        eff_b = _effective_run_bold(primary_fmt)
        if eff_b is True or (eff_b is None and is_title_placeholder):
            bold = True
        if primary_fmt.italic is True:
            italic = True
        if primary_fmt.underline is True:
            underline = True

    # Fallback wrap inference from plain-text line breaks or line-length overflow.
    # Inline-markup wrap enforcement runs after whole-block <strong> deduplication.
    if wrap is None and infer_wrap_from_text:
        plain_text = (
            text_override if text_override is not None else get_plain_text_from_txbody(tx_body)
        )
        if should_force_font_wrap(plain_text, layout, font_size, check_inline_markup=False):
            wrap = True

    spec = FontSpec(
        font_name=font_name,
        font_size=font_size,
        bold=bold,
        italic=italic,
        underline=underline,
        color=color,
        color_value=color_value,
        theme_color=theme_color,
        align=align,
        v_align=v_align,
        wrap=wrap,
        word_wrap=word_wrap,
    )
    if all(value is None for value in spec.model_dump().values()):
        return None
    return spec


def extract_font_from_shape_xml(
    shape_elem: XmlElement,
    *,
    scale_factor: float = 1.0,
    theme_colors: Mapping[str, str] | None = None,
    layout: BoundingBox | Mapping[str, Any] | None = None,
    omit_default_fonts: bool = True,
    text_override: str | None = None,
    layout_root: XmlElement | None = None,
    master_root: XmlElement | None = None,
    presentation_root: XmlElement | None = None,
    infer_wrap_from_text: bool = True,
) -> FontSpec | None:
    """Extract block-level FontSpec from a p:sp shape XML element."""
    tx_body = find(shape_elem, ".//p:txBody")
    if tx_body is None:
        tx_body = find(shape_elem, ".//a:txBody")
    return extract_font_from_txbody(
        tx_body,
        scale_factor=scale_factor,
        theme_colors=theme_colors,
        layout=layout,
        omit_default_fonts=omit_default_fonts,
        is_title_placeholder=_is_title_placeholder_xml(shape_elem),
        text_override=text_override,
        shape_elem=shape_elem,
        layout_root=layout_root,
        master_root=master_root,
        presentation_root=presentation_root,
        infer_wrap_from_text=infer_wrap_from_text,
    )


def extract_shape_text_and_font(
    shape_elem: XmlElement,
    *,
    scale_factor: float = 1.0,
    theme_colors: Mapping[str, str] | None = None,
    layout: BoundingBox | Mapping[str, Any] | None = None,
    omit_default_fonts: bool = True,
    has_hyperlink: bool = False,
    layout_root: XmlElement | None = None,
    master_root: XmlElement | None = None,
    presentation_root: XmlElement | None = None,
) -> tuple[str, FontSpec | None, bool]:
    """Extract normalized markup text, FontSpec, and is_scripture from a shape XML element.

    Applies whole-block <strong> deduplication and inline-markup font.wrap rules cleanly.
    """
    raw_markup, is_scripture = extract_text_and_markup_from_shape_xml(shape_elem)
    if not raw_markup:
        return "", None, False

    font = extract_font_from_shape_xml(
        shape_elem,
        scale_factor=scale_factor,
        theme_colors=theme_colors,
        layout=layout,
        omit_default_fonts=omit_default_fonts,
        layout_root=layout_root,
        master_root=master_root,
        presentation_root=presentation_root,
    )
    preserve_bold_for_scripture = is_scripture and not has_hyperlink
    final_text, final_font = postprocess_text_and_font(
        raw_markup,
        font,
        layout=layout,
        is_scripture=preserve_bold_for_scripture,
    )
    return final_text or "", final_font, is_scripture
