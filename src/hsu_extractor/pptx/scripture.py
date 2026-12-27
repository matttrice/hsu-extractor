"""Pure lxml scripture detection, metadata extraction, font sanitization, and overlay hints."""

from __future__ import annotations

import html
import re
from collections.abc import Mapping, Sequence
from dataclasses import dataclass

from hsu_extractor.domain.elements import (
    PenSpan,
    ScriptureMeta,
    ScriptureOverlayHint,
    ScriptureScale,
    ShapeElement,
    SlideElement,
)
from hsu_extractor.domain.geometry import BoundingBox
from hsu_extractor.domain.styles import FontSpec
from hsu_extractor.pptx.namespaces import XmlElement, find
from hsu_extractor.pptx.text import (
    SCRIPTURE_REFERENCE_PLUS_TEXT_RE,
    ExtractedRun,
    extract_runs_from_txbody,
    has_scripture_verse_superscript,
    has_superscript_run_in_txbody,
    looks_like_scripture_reference_with_text,
)

# Recognized Bible translation abbreviations used in PowerPoint slides and MBS ScriptureBlock.
KNOWN_BIBLE_VERSIONS: tuple[str, ...] = (
    "NASB2020",
    "NASB1995",
    "NASB95",
    "NASB",
    "NASV",
    "NKJV",
    "NRSV",
    "HCSB",
    "NIV",
    "KJV",
    "ASV",
    "BSB",
    "WEB",
    "ESV",
    "NLT",
    "AMP",
    "YLT",
    "RSV",
    "NET",
    "CSB",
    "CEV",
    "GNT",
    "MSG",
    "TLB",
)

_VERSION_ALT = "|".join(KNOWN_BIBLE_VERSIONS)

# Canonical 66-book Bible names plus frequent PowerPoint abbreviations and spacing variants.
_BIBLE_BOOKS: tuple[str, ...] = (
    # Old Testament
    "Genesis",
    "Gen",
    "Exodus",
    "Exod",
    "Ex",
    "Leviticus",
    "Lev",
    "Numbers",
    "Num",
    "Deuteronomy",
    "Deut",
    "Joshua",
    "Josh",
    "Judges",
    "Judg",
    "Ruth",
    "1 Samuel",
    "2 Samuel",
    "1 Sam",
    "2 Sam",
    "1Samuel",
    "2Samuel",
    "1 Kings",
    "2 Kings",
    "1 Kgs",
    "2 Kgs",
    "1Kings",
    "2Kings",
    "1 Chronicles",
    "2 Chronicles",
    "1 Chron",
    "2 Chron",
    "1 Chr",
    "2 Chr",
    "Ezra",
    "Nehemiah",
    "Neh",
    "Esther",
    "Esth",
    "Job",
    "Psalms",
    "Psalm",
    "Ps",
    "Proverbs",
    "Prov",
    "Ecclesiastes",
    "Eccl",
    "Song of Solomon",
    "Song of Songs",
    "Isaiah",
    "Isa",
    "Jeremiah",
    "Jer",
    "Lamentations",
    "Lam",
    "Ezekiel",
    "Ezek",
    "Daniel",
    "Dan",
    "Hosea",
    "Hos",
    "Joel",
    "Amos",
    "Obadiah",
    "Obad",
    "Jonah",
    "Micah",
    "Mic",
    "Nahum",
    "Nah",
    "Habakkuk",
    "Hab",
    "Zephaniah",
    "Zeph",
    "Haggai",
    "Hag",
    "Zechariah",
    "Zech",
    "Malachi",
    "Mal",
    # New Testament
    "Matthew",
    "Matt",
    "Mt",
    "Mark",
    "Mk",
    "Luke",
    "Lk",
    "John",
    "Jn",
    "Acts",
    "Romans",
    "Rom",
    "1 Corinthians",
    "2 Corinthians",
    "1 Cor",
    "2 Cor",
    "1Corinthians",
    "2Corinthians",
    "1Cor",
    "2Cor",
    "Galatians",
    "Gal",
    "Ephesians",
    "Eph",
    "Philippians",
    "Phil",
    "Colossians",
    "Col",
    "1 Thessalonians",
    "2 Thessalonians",
    "1 Thess",
    "2 Thess",
    "1 Thes",
    "2 Thes",
    "1Thessalonians",
    "2Thessalonians",
    "1 Timothy",
    "2 Timothy",
    "1 Tim",
    "2 Tim",
    "1Timothy",
    "2Timothy",
    "Titus",
    "Philemon",
    "Phlm",
    "Hebrews",
    "Heb",
    "James",
    "Jas",
    "1 Peter",
    "2 Peter",
    "1 Pet",
    "2 Pet",
    "1Peter",
    "2Peter",
    "1 John",
    "2 John",
    "3 John",
    "1 Jn",
    "2 Jn",
    "3 Jn",
    "1John",
    "2John",
    "3John",
    "Jude",
    "Revelation",
    "Rev",
)

_BOOK_ALT = "|".join(re.escape(b) for b in sorted(_BIBLE_BOOKS, key=len, reverse=True))

_VERSE_RANGE_PATTERN = (
    r"\d{1,3}(?::\d{1,3})?(?:\s*[-–]\s*\d{1,3}(?::\d{1,3})?)?"
    r"(?:\s*,\s*\d{1,3}(?::\d{1,3})?(?:\s*[-–]\s*\d{1,3}(?::\d{1,3})?)?)*"
)

# Standalone scripture title pattern, e.g. "Hebrews 9:15-17", "1 Corinthians 15:42-49 NIV".
SCRIPTURE_TITLE_RE = re.compile(
    rf"^\s*(?P<book>{_BOOK_ALT})\.?\s+(?P<verses>{_VERSE_RANGE_PATTERN})"
    rf"(?:\s*\(?\s*(?P<version>{_VERSION_ALT})\s*\)?)?\s*$",
    re.IGNORECASE,
)

# Leading inline bold scripture title followed by <br>, e.g. "<strong>Genesis 2:4</strong><br>..."
_LEADING_INLINE_TITLE_RE = re.compile(
    r"^\s*<strong>\s*(?P<title>[^<]+?)\s*</strong>\s*<br>\s*",
    re.IGNORECASE,
)

# Trailing wrapped or parenthetical translation label in scripture body text.
_TRAILING_WRAPPED_VERSION_RE = re.compile(
    rf"(?:\s|<br>)*"
    rf"(?:<(?:em|sub|sup|strong)\b[^>]*>\s*)*"
    rf"\(\s*(?P<version>{_VERSION_ALT})\s*\)"
    rf"(?:\s*</(?:em|sub|sup|strong)>)*"
    rf"(?:\s|<br>)*$",
    re.IGNORECASE,
)

_TRAILING_TAGGED_BARE_VERSION_RE = re.compile(
    rf"(?:\s|<br>)*"
    rf"<(?:em|sub|sup)\b[^>]*>\s*(?P<version>{_VERSION_ALT})\s*</(?:em|sub|sup)>"
    rf"(?:\s|<br>)*$",
    re.IGNORECASE,
)

_TRAILING_TITLE_VERSION_RE = re.compile(
    rf"\s+(?:\(\s*)?(?P<version>{_VERSION_ALT})(?:\s*\))?\s*$",
    re.IGNORECASE,
)

_STANDALONE_VERSION_RE = re.compile(
    rf"^\s*\*?\(?\s*(?P<version>{_VERSION_ALT})\s*\)?\s*$",
    re.IGNORECASE,
)

_TITLE_SHAPE_NAME_RE = re.compile(r"^Title \d+$")
_HTML_TAG_RE = re.compile(r"<[^>]+>")
_HTML_TOKEN_RE = re.compile(r"(<[^>]+>)")

_DEFAULT_OVERLAY_TOLERANCE_PX = 25.0
_DEFAULT_OVERLAY_MIN_IOU = 0.65
_MIN_OVERLAY_PLAIN_LEN = 20


@dataclass(frozen=True)
class _CharStyle:
    """Resolved per-character emphasis flags for overlay comparison."""

    bold: bool = False
    italic: bool = False
    underline: bool = False
    mark: bool = False
    color: str | None = None


def strip_html_tags(text: str) -> str:
    """Remove HTML tags and unescape HTML entities."""
    if not text:
        return ""
    return html.unescape(_HTML_TAG_RE.sub("", text))


def normalize_plain_scripture_text(text: str) -> str:
    """Strip HTML tags and collapse whitespace for overlay equivalence comparison."""
    plain = strip_html_tags(text)
    return " ".join(plain.split())


def is_title_placeholder_or_label(shape_type: str | None, shape_name: str | None) -> bool:
    """Return True for PowerPoint title placeholders and 'Title N' label shapes."""
    st = shape_type or ""
    sn = shape_name or ""
    return st.startswith("placeholder (14)") or bool(_TITLE_SHAPE_NAME_RE.match(sn))


def is_scripture_title(text: str | None) -> bool:
    """Return True if text is solely a Bible scripture reference title."""
    if not text:
        return False
    plain = normalize_plain_scripture_text(text)
    return bool(SCRIPTURE_TITLE_RE.match(plain))


def parse_scripture_title(text: str | None) -> tuple[str | None, str | None]:
    """Parse a standalone scripture title into (clean_title, optional_version)."""
    if not text:
        return None, None
    plain = normalize_plain_scripture_text(text)
    match = SCRIPTURE_TITLE_RE.match(plain)
    if not match:
        return None, None
    version = match.group("version")
    if version:
        version_upper = version.upper()
        title_clean = _TRAILING_TITLE_VERSION_RE.sub("", plain).strip()
        return title_clean, version_upper
    return plain, None


def extract_standalone_version(text: str | None) -> str | None:
    """Return the translation code if text is solely a version indicator (e.g. 'NIV', 'NASB95')."""
    if not text:
        return None
    plain = normalize_plain_scripture_text(text)
    match = _STANDALONE_VERSION_RE.match(plain)
    if not match:
        return None
    return match.group("version").upper()


def extract_inline_version(text: str) -> tuple[str, str | None]:
    """Extract a trailing inline translation label from scripture text or title.

    Handles parenthetical and tagged variants such as '(NIV)', '<em>(NKJV)</em>',
    '<sub>(KJV)</sub>', '<sub>NIV</sub>', and trailing bare version names on titles.
    Returns (cleaned_text, version_or_none).
    """
    if not text:
        return text, None

    match = _TRAILING_WRAPPED_VERSION_RE.search(text)
    if match:
        version = match.group("version").upper()
        cleaned = text[: match.start()].rstrip()
        return cleaned, version

    match = _TRAILING_TAGGED_BARE_VERSION_RE.search(text)
    if match:
        version = match.group("version").upper()
        cleaned = text[: match.start()].rstrip()
        return cleaned, version

    # Check title-style trailing bare version (e.g. "2 Corinthians 4:3-4 NIV").
    plain = normalize_plain_scripture_text(text)
    title_match = SCRIPTURE_TITLE_RE.match(plain)
    if title_match and title_match.group("version"):
        version = title_match.group("version").upper()
        cleaned = _TRAILING_TITLE_VERSION_RE.sub("", text).rstrip()
        return cleaned, version

    return text, None


def extract_inline_title(text: str) -> tuple[str | None, str, str | None]:
    """Extract a leading '<strong>{Book C:V}</strong><br>' title from scripture markup.

    Returns (title_or_none, remaining_body, version_from_title_or_none).
    """
    if not text:
        return None, text, None

    match = _LEADING_INLINE_TITLE_RE.match(text)
    if not match:
        return None, text, None

    raw_title = match.group("title").strip()
    clean_title, title_version = parse_scripture_title(raw_title)
    if clean_title is None:
        return None, text, None

    remainder = text[match.end() :]
    return clean_title, remainder, title_version


def estimate_scripture_scale(
    word_count: int,
    *,
    scripture_block_count: int = 1,
    has_competing_svg: bool = False,
) -> ScriptureScale:
    """Select MBS ScriptureBlock scale ('sm', 'md', 'lg') from slide density heuristics."""
    if word_count <= 120 and not has_competing_svg and scripture_block_count <= 3:
        return "lg"
    if word_count > 350:
        return "sm"
    return "md"


def sanitize_scripture_font(font: FontSpec | None) -> FontSpec | None:
    """Remove block-level font_size and bold from a scripture block FontSpec."""
    if font is None:
        return None
    updated = font.model_copy(update={"font_size": None, "bold": None})
    if all(value is None for value in updated.model_dump().values()):
        return None
    return updated


def sanitize_scripture_block_font(
    element: ShapeElement,
    is_scripture: bool = False,
) -> ShapeElement:
    """Apply scripture block classification and strip block font_size/bold when applicable.

    Hyperlinked drill links and title placeholders/labels retain their original typography
    and remain non-scripture elements.
    """
    if not is_scripture:
        return element

    if element.hyperlink is not None and element.hyperlink.type != "url":
        return element

    if is_title_placeholder_or_label(element.shape_type, element.shape_name):
        return element

    sanitized_font = sanitize_scripture_font(element.font)
    return element.model_copy(
        update={
            "is_scripture": True,
            "font": sanitized_font,
        }
    )


def build_scripture_meta(
    element: ShapeElement,
    *,
    slide_title: str | None = None,
    slide_version: str | None = None,
    total_scripture_words: int | None = None,
    scripture_block_count: int = 1,
    has_competing_svg: bool = False,
) -> ScriptureMeta:
    """Populate structured ScriptureMeta (title, version, scale) for a scripture ShapeElement."""
    text = element.text or ""
    inline_title, body_text, title_version = extract_inline_title(text)
    cleaned_body, inline_version = extract_inline_version(body_text)

    resolved_title = inline_title
    resolved_version = title_version or inline_version
    if resolved_title is None and slide_title is not None:
        parsed_slide_title, slide_title_ver = parse_scripture_title(slide_title)
        resolved_title = parsed_slide_title or slide_title
        if resolved_version is None:
            resolved_version = slide_title_ver
    if resolved_version is None:
        resolved_version = slide_version

    words = (
        total_scripture_words
        if total_scripture_words is not None
        else len(normalize_plain_scripture_text(cleaned_body).split())
    )
    scale = estimate_scripture_scale(
        words,
        scripture_block_count=scripture_block_count,
        has_competing_svg=has_competing_svg,
    )
    return ScriptureMeta(
        is_scripture=True,
        title=resolved_title,
        version=resolved_version,
        scale=scale,
    )


def _layouts_closely_overlap(
    a: BoundingBox | None,
    b: BoundingBox | None,
    *,
    tolerance_px: float = _DEFAULT_OVERLAY_TOLERANCE_PX,
    min_iou: float = _DEFAULT_OVERLAY_MIN_IOU,
) -> bool:
    """Return True when two BoundingBoxes occupy essentially the same canvas region."""
    if a is None and b is None:
        return True
    if a is None or b is None:
        return False

    if (
        abs(float(a.x) - float(b.x)) <= tolerance_px
        and abs(float(a.y) - float(b.y)) <= tolerance_px
        and abs(float(a.width) - float(b.width)) <= tolerance_px
        and abs(float(a.height) - float(b.height)) <= tolerance_px
    ):
        return True

    ax1, ay1 = float(a.x), float(a.y)
    ax2, ay2 = ax1 + max(float(a.width), 0.0), ay1 + max(float(a.height), 0.0)
    bx1, by1 = float(b.x), float(b.y)
    bx2, by2 = bx1 + max(float(b.width), 0.0), by1 + max(float(b.height), 0.0)

    inter_w = max(0.0, min(ax2, bx2) - max(ax1, bx1))
    inter_h = max(0.0, min(ay2, by2) - max(ay1, by1))
    inter_area = inter_w * inter_h
    if inter_area <= 0.0:
        return False

    area_a = max(0.0, ax2 - ax1) * max(0.0, ay2 - ay1)
    area_b = max(0.0, bx2 - bx1) * max(0.0, by2 - by1)
    union = area_a + area_b - inter_area
    if union <= 0.0:
        return False
    return (inter_area / union) >= min_iou


def _parse_html_char_styles(markup: str) -> tuple[str, list[_CharStyle]]:
    """Build normalized plain text and per-character style flags from inline HTML markup."""
    chars: list[str] = []
    styles: list[_CharStyle] = []

    bold_depth = 0
    italic_depth = 0
    underline_depth = 0
    mark_depth = 0
    prev_was_space = True

    for token in _HTML_TOKEN_RE.split(markup):
        if not token:
            continue
        if token.startswith("<") and token.endswith(">"):
            tok_lower = token.lower().strip()
            if tok_lower.startswith("<strong"):
                bold_depth += 1
            elif tok_lower == "</strong>":
                bold_depth = max(0, bold_depth - 1)
            elif tok_lower.startswith("<em"):
                italic_depth += 1
            elif tok_lower == "</em>":
                italic_depth = max(0, italic_depth - 1)
            elif tok_lower == "<u>" or tok_lower.startswith("<u "):
                underline_depth += 1
            elif tok_lower == "</u>":
                underline_depth = max(0, underline_depth - 1)
            elif tok_lower.startswith("<mark"):
                mark_depth += 1
            elif tok_lower == "</mark>":
                mark_depth = max(0, mark_depth - 1)
            elif tok_lower.startswith("<br") and chars and not prev_was_space:
                chars.append(" ")
                styles.append(_CharStyle())
                prev_was_space = True
        else:
            decoded = html.unescape(token)
            style = _CharStyle(
                bold=bold_depth > 0,
                italic=italic_depth > 0,
                underline=underline_depth > 0,
                mark=mark_depth > 0,
            )
            for ch in decoded:
                if ch.isspace():
                    if chars and not prev_was_space:
                        chars.append(" ")
                        styles.append(style)
                        prev_was_space = True
                else:
                    chars.append(ch)
                    styles.append(style)
                    prev_was_space = False

    while chars and chars[-1] == " ":
        chars.pop()
        styles.pop()

    return "".join(chars), styles


def _parse_runs_char_styles(
    paragraphs: Sequence[Sequence[ExtractedRun]],
) -> tuple[str, list[_CharStyle]]:
    """Build normalized plain text and per-character style flags (including colors) from runs."""
    chars: list[str] = []
    styles: list[_CharStyle] = []
    prev_was_space = True

    for p_idx, para_runs in enumerate(paragraphs):
        if p_idx > 0 and chars and not prev_was_space:
            chars.append(" ")
            styles.append(_CharStyle())
            prev_was_space = True
        for run in para_runs:
            if run.is_break:
                if chars and not prev_was_space:
                    chars.append(" ")
                    styles.append(_CharStyle())
                    prev_was_space = True
                continue
            # Scripture superscript/subscript verse numbers ignore bold/italic/underline/color.
            if run.fmt.superscript or run.fmt.subscript:
                style = _CharStyle()
            else:
                style = _CharStyle(
                    bold=bool(run.fmt.bold),
                    italic=bool(run.fmt.italic),
                    underline=bool(run.fmt.underline),
                    mark=False,
                    color=run.fmt.color.upper() if run.fmt.color else None,
                )
            for ch in run.text:
                if ch.isspace():
                    if chars and not prev_was_space:
                        chars.append(" ")
                        styles.append(style)
                        prev_was_space = True
                else:
                    chars.append(ch)
                    styles.append(style)
                    prev_was_space = False

    while chars and chars[-1] == " ":
        chars.pop()
        styles.pop()

    return "".join(chars), styles


def _dominant_color(styles: Sequence[_CharStyle]) -> str | None:
    """Return the most common non-None run color in a style sequence, or '#000000' if none."""
    counts: dict[str, int] = {}
    for st in styles:
        clr = st.color or "#000000"
        counts[clr] = counts.get(clr, 0) + 1
    if not counts:
        return None
    return max(counts.items(), key=lambda item: item[1])[0]


def _emphasis_score(plain: str, styles: Sequence[_CharStyle]) -> int:
    """Count total emphasis flags across all non-whitespace characters."""
    base_clr = _dominant_color(styles)
    score = 0
    for ch, st in zip(plain, styles, strict=False):
        if ch.isspace():
            continue
        if st.bold:
            score += 1
        if st.italic:
            score += 1
        if st.underline:
            score += 2
        if st.mark:
            score += 2
        if st.color and base_clr and st.color != base_clr:
            score += 2
    return score


def _diff_overlay_styles(
    plain: str,
    base_styles: Sequence[_CharStyle],
    overlay_styles: Sequence[_CharStyle],
    *,
    overlay_step: int | float | None = None,
) -> tuple[list[str], list[PenSpan]]:
    """Compare character-level styles between base and overlay to produce added tags & PenSpans."""
    if len(base_styles) != len(overlay_styles) or len(plain) != len(base_styles):
        return [], []

    base_dominant = _dominant_color(base_styles) or "#000000"
    added_tag_set: set[str] = set()

    # Compute added delta tuple per character: (add_u_or_mark, add_bold, add_italic, add_color)
    deltas: list[tuple[bool, bool, bool, str | None] | None] = []

    for ch, b_st, o_st in zip(plain, base_styles, overlay_styles, strict=True):
        if ch.isspace():
            deltas.append(None)
            continue

        add_u = o_st.underline and not b_st.underline
        add_mark = o_st.mark and not b_st.mark
        add_bold = o_st.bold and not b_st.bold
        add_italic = o_st.italic and not b_st.italic

        b_clr = b_st.color or base_dominant
        o_clr = o_st.color or base_dominant
        add_color: str | None = None
        if o_clr != b_clr and o_clr != base_dominant:
            add_color = o_clr

        if add_u:
            added_tag_set.add("u")
        if add_mark:
            added_tag_set.add("mark")
        if add_bold:
            added_tag_set.add("strong")
        if add_italic:
            added_tag_set.add("em")
        if add_color:
            added_tag_set.add("color")

        if add_u or add_mark or add_bold or add_italic or add_color:
            deltas.append((add_u or add_mark, add_bold, add_italic, add_color))
        else:
            deltas.append(None)

    if not added_tag_set:
        return [], []

    # Bridge single/multiple spaces when both neighboring non-space characters share the same delta.
    n = len(deltas)
    i = 0
    while i < n:
        if plain[i].isspace():
            j = i
            while j < n and plain[j].isspace():
                j += 1
            if i > 0 and j < n and deltas[i - 1] is not None and deltas[i - 1] == deltas[j]:
                for k in range(i, j):
                    deltas[k] = deltas[i - 1]
            i = j
        else:
            i += 1

    # Collapse contiguous runs with identical DeltaKey into PenSpan items.
    pens: list[PenSpan] = []
    idx = 0
    while idx < n:
        key = deltas[idx]
        if key is None:
            idx += 1
            continue
        start = idx
        while idx < n and deltas[idx] == key:
            idx += 1
        end = idx
        span_text = plain[start:end].strip()
        if not span_text:
            continue
        # Adjust offsets after stripping leading/trailing whitespace.
        while start < end and plain[start].isspace():
            start += 1
        while end > start and plain[end - 1].isspace():
            end -= 1

        add_highlight, add_bold, add_italic, add_color = key
        pens.append(
            PenSpan(
                text=plain[start:end],
                start_offset=start,
                end_offset=end,
                step=overlay_step,
                highlight=bool(add_highlight),
                underline=False,
                bold=add_bold,
                italic=add_italic,
                color=add_color,
            )
        )

    tag_order = ("strong", "em", "u", "mark", "color")
    ordered_tags = [t for t in tag_order if t in added_tag_set]
    return ordered_tags, pens


def _element_order_key(
    el: ShapeElement,
    score: int,
    list_index: int,
) -> tuple[int, int, float, int]:
    """Rank candidate boxes in a stacked scripture group so the base comes first."""
    is_animated = 0 if el.static or el.animation is None else 1
    step_val = 0.0
    if el.animation is not None:
        if el.animation.step is not None:
            step_val = float(el.animation.step)
        elif el.animation.sequence is not None:
            step_val = float(el.animation.sequence)
    return (score, is_animated, step_val, list_index)


def _extract_char_styles_for_element(
    element: ShapeElement,
    *,
    runs_by_shape_id: Mapping[str, Sequence[Sequence[ExtractedRun]]] | None = None,
    xml_by_shape_id: Mapping[str, XmlElement] | None = None,
    theme_colors: Mapping[str, str] | None = None,
) -> tuple[str, list[_CharStyle]]:
    """Obtain normalized plain text and per-character styles for a ShapeElement."""
    sid = element.shape_id
    if sid and runs_by_shape_id and sid in runs_by_shape_id:
        return _parse_runs_char_styles(runs_by_shape_id[sid])
    if sid and xml_by_shape_id and sid in xml_by_shape_id:
        tx_body = find(xml_by_shape_id[sid], ".//p:txBody")
        if tx_body is None:
            tx_body = find(xml_by_shape_id[sid], ".//a:txBody")
        if tx_body is not None:
            runs = extract_runs_from_txbody(tx_body, theme_colors=theme_colors)
            return _parse_runs_char_styles(runs)
    return _parse_html_char_styles(element.text or "")


def _is_competing_svg_element(el: SlideElement) -> bool:
    """Return True if a slide element represents a non-text SVG diagram shape."""
    if not isinstance(el, ShapeElement):
        return False
    if el.text:
        return False
    return bool(
        el.line_endpoints
        or el.arc_path
        or el.svg_path
        or el.polygon_points
        or el.shape_type in ("connector", "line", "arrow", "freeform", "oval", "rectangle")
    )


def detect_scripture_overlays(
    elements: Sequence[ShapeElement],
    *,
    runs_by_shape_id: Mapping[str, Sequence[Sequence[ExtractedRun]]] | None = None,
    xml_by_shape_id: Mapping[str, XmlElement] | None = None,
    theme_colors: Mapping[str, str] | None = None,
    layout_tolerance_px: float = _DEFAULT_OVERLAY_TOLERANCE_PX,
    min_iou: float = _DEFAULT_OVERLAY_MIN_IOU,
) -> dict[int, tuple[ScriptureOverlayHint, list[PenSpan]]]:
    """Detect stacked base + overlay scripture text boxes across a list of ShapeElements.

    Returns a mapping of element list index -> (ScriptureOverlayHint, derived_pen_spans).
    """
    candidates: list[tuple[int, ShapeElement, str, list[_CharStyle], int]] = []
    for idx, el in enumerate(elements):
        if not el.is_scripture or not el.text:
            continue
        plain, styles = _extract_char_styles_for_element(
            el,
            runs_by_shape_id=runs_by_shape_id,
            xml_by_shape_id=xml_by_shape_id,
            theme_colors=theme_colors,
        )
        if len(plain) < _MIN_OVERLAY_PLAIN_LEN:
            continue
        score = _emphasis_score(plain, styles)
        candidates.append((idx, el, plain, styles, score))

    # Group candidates sharing identical normalized plain text and overlapping layouts.
    groups: list[list[tuple[int, ShapeElement, str, list[_CharStyle], int]]] = []
    for cand in candidates:
        placed = False
        for grp in groups:
            ref = grp[0]
            if cand[2] == ref[2] and _layouts_closely_overlap(
                cand[1].layout,
                ref[1].layout,
                tolerance_px=layout_tolerance_px,
                min_iou=min_iou,
            ):
                grp.append(cand)
                placed = True
                break
        if not placed:
            groups.append([cand])

    results: dict[int, tuple[ScriptureOverlayHint, list[PenSpan]]] = {}
    for grp in groups:
        if len(grp) < 2:
            continue

        # Select the least-emphasized / earliest-appearing box as the base,
        # then order overlays chronologically by animation step/sequence.
        ordered = sorted(grp, key=lambda item: _element_order_key(item[1], item[4], item[0]))
        base_idx, base_el, plain, base_styles, _ = ordered[0]
        overlays_ordered = sorted(
            ordered[1:],
            key=lambda item: (
                0 if item[1].static or item[1].animation is None else 1,
                float(item[1].animation.step)
                if item[1].animation is not None and item[1].animation.step is not None
                else (
                    float(item[1].animation.sequence)
                    if item[1].animation is not None and item[1].animation.sequence is not None
                    else 0.0
                ),
                item[0],
            ),
        )

        base_added_tags: list[str] = []
        base_pens: list[PenSpan] = []
        first_overlay_el: ShapeElement | None = None

        for ov_idx, ov_el, _ov_plain, ov_styles, _ in overlays_ordered:
            overlay_step: int | float | None = None
            if ov_el.animation is not None:
                if ov_el.animation.step is not None:
                    overlay_step = ov_el.animation.step
                elif ov_el.animation.sequence is not None:
                    overlay_step = ov_el.animation.sequence

            added_tags, pens = _diff_overlay_styles(
                plain,
                base_styles,
                ov_styles,
                overlay_step=overlay_step,
            )
            if not added_tags:
                continue

            if first_overlay_el is None:
                first_overlay_el = ov_el
            for tag in added_tags:
                if tag not in base_added_tags:
                    base_added_tags.append(tag)
            base_pens.extend(pens)

            results[ov_idx] = (
                ScriptureOverlayHint(
                    role="overlay",
                    paired_shape_id=base_el.shape_id,
                    paired_shape_name=base_el.shape_name,
                    added_tags=added_tags,
                ),
                pens,
            )

        if first_overlay_el is not None:
            results[base_idx] = (
                ScriptureOverlayHint(
                    role="base",
                    paired_shape_id=first_overlay_el.shape_id,
                    paired_shape_name=first_overlay_el.shape_name,
                    added_tags=base_added_tags,
                ),
                base_pens,
            )

    return results


def annotate_slide_scripture_elements(
    elements: Sequence[SlideElement],
    *,
    runs_by_shape_id: Mapping[str, Sequence[Sequence[ExtractedRun]]] | None = None,
    xml_by_shape_id: Mapping[str, XmlElement] | None = None,
    theme_colors: Mapping[str, str] | None = None,
    layout_tolerance_px: float = _DEFAULT_OVERLAY_TOLERANCE_PX,
) -> list[SlideElement]:
    """Populate ScriptureMeta, ScriptureOverlayHint, and PenSpan hints across slide elements.

    Returns a new list of SlideElement instances with additive ScriptureMeta attached to
    scripture ShapeElements without modifying element.text.
    """
    shape_indices: list[int] = []
    shape_elements: list[ShapeElement] = []
    for idx, el in enumerate(elements):
        if isinstance(el, ShapeElement):
            shape_indices.append(idx)
            shape_elements.append(el)

    # Discover unambiguous slide-level title and standalone translation version labels.
    title_candidates: list[str] = []
    version_candidates: list[str] = []
    for el in shape_elements:
        if not el.text or el.hyperlink is not None:
            continue
        if is_scripture_title(el.text):
            title_candidates.append(normalize_plain_scripture_text(el.text))
            continue
        standalone_ver = extract_standalone_version(el.text)
        if standalone_ver is not None:
            version_candidates.append(standalone_ver)

    slide_title = title_candidates[0] if len(title_candidates) == 1 else None
    slide_version = version_candidates[0] if len(set(version_candidates)) == 1 else None

    overlay_map = detect_scripture_overlays(
        shape_elements,
        runs_by_shape_id=runs_by_shape_id,
        xml_by_shape_id=xml_by_shape_id,
        theme_colors=theme_colors,
        layout_tolerance_px=layout_tolerance_px,
    )

    # Count non-overlay, non-title scripture blocks and words for scale heuristic.
    has_svg = any(_is_competing_svg_element(el) for el in elements)
    effective_scripture_indices = [
        i
        for i, el in enumerate(shape_elements)
        if el.is_scripture
        and el.text
        and not is_scripture_title(el.text)
        and not (i in overlay_map and overlay_map[i][0].role == "overlay")
    ]
    scripture_block_count = max(len(effective_scripture_indices), 1)
    total_words = sum(
        len(normalize_plain_scripture_text(shape_elements[i].text or "").split())
        for i in effective_scripture_indices
    )

    updated: list[SlideElement] = list(elements)
    for local_idx, global_idx in enumerate(shape_indices):
        el = shape_elements[local_idx]
        if not el.is_scripture or not el.text:
            continue

        plain_len = len(normalize_plain_scripture_text(el.text))
        is_pure_title = is_scripture_title(el.text)
        # Apply unambiguous slide title/version only to substantive passage blocks.
        applicable_slide_title = (
            slide_title
            if (not is_pure_title and plain_len >= _MIN_OVERLAY_PLAIN_LEN)
            else None
        )
        applicable_slide_version = (
            slide_version
            if (not is_pure_title and plain_len >= _MIN_OVERLAY_PLAIN_LEN)
            else None
        )

        meta = build_scripture_meta(
            el,
            slide_title=applicable_slide_title,
            slide_version=applicable_slide_version,
            total_scripture_words=total_words if not is_pure_title else None,
            scripture_block_count=scripture_block_count,
            has_competing_svg=has_svg,
        )
        if local_idx in overlay_map:
            hint, pens = overlay_map[local_idx]
            meta = meta.model_copy(update={"overlay_hint": hint, "pens": pens})

        updated[global_idx] = el.model_copy(update={"scripture": meta})

    return updated


__all__ = [
    "KNOWN_BIBLE_VERSIONS",
    "SCRIPTURE_REFERENCE_PLUS_TEXT_RE",
    "SCRIPTURE_TITLE_RE",
    "annotate_slide_scripture_elements",
    "build_scripture_meta",
    "detect_scripture_overlays",
    "estimate_scripture_scale",
    "extract_inline_title",
    "extract_inline_version",
    "extract_standalone_version",
    "has_scripture_verse_superscript",
    "has_superscript_run_in_txbody",
    "is_scripture_title",
    "is_title_placeholder_or_label",
    "looks_like_scripture_reference_with_text",
    "normalize_plain_scripture_text",
    "parse_scripture_title",
    "sanitize_scripture_block_font",
    "sanitize_scripture_font",
    "strip_html_tags",
]
