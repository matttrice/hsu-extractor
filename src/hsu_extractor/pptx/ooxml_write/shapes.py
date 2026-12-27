"""Pure lxml PresentationML slide, background, transition, shape, picture, and table builder."""

from __future__ import annotations

import math
import posixpath
import re
from collections.abc import Mapping
from dataclasses import dataclass, field
from typing import Any, cast

from lxml import etree

from hsu_extractor.domain.assets import MediaBlob
from hsu_extractor.domain.diagnostics import Diagnostic
from hsu_extractor.domain.document import CustomShowDef, SlideBackground, SlideNode
from hsu_extractor.domain.elements import (
    ExitEvent,
    Hyperlink,
    PictureElement,
    ShapeElement,
    SlideElement,
    TableCell,
    TableElement,
)
from hsu_extractor.domain.geometry import ArcPath, BoundingBox, Point2D
from hsu_extractor.domain.styles import (
    ArrowEnds,
    CircleMarker,
    RectStroke,
    SlideTransition,
    StrokeLineCap,
    StrokeSpec,
)
from hsu_extractor.pptx.geometry import rotate_point
from hsu_extractor.pptx.namespaces import (
    A_NS,
    P14_NS,
    P_NS,
    R_NS,
    REL_NS,
    REL_TYPE_IMAGE,
    REL_TYPE_SLIDE,
    REL_TYPE_SLIDE_LAYOUT,
    XmlElement,
    qn,
)
from hsu_extractor.pptx.ooxml_write.text import (
    SlideMetrics,
    build_cell_txbody,
    build_solid_fill,
    build_txbody,
    collect_stepped_pen_groups,
    resolve_color,
    sanitize_xml_text,
    should_prepend_scripture_title,
)
from hsu_extractor.pptx.ooxml_write.timing import (
    ScheduledOverlayEvent,
    ShapeAnimationBinding,
    build_slide_timing,
)
from hsu_extractor.pptx.paths import BLOCK_ARROW_PRESETS, CURVED_BLOCK_ARROWS
from hsu_extractor.pptx.scripture import is_scripture_title, parse_scripture_title
from hsu_extractor.pptx.theme import ThemeColorMap

REL_TYPE_HYPERLINK = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"
TABLE_GRAPHIC_URI = "http://schemas.openxmlformats.org/drawingml/2006/table"

_SVG_TOKEN_RE = re.compile(
    r"[MmLlHhVvCcSsQqTtAaZz]|[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?"
)
_DASH_NUM_RE = re.compile(r"\d+(?:\.\d+)?")

_DASH_TO_PRST: dict[str, str] = {
    "solid": "solid",
    "dash": "dash",
    "dashDot": "dashDot",
    "dashDotDot": "lgDashDotDot",
    "lgDash": "lgDash",
    "lgDashDot": "lgDashDot",
    "lgDashDotDot": "lgDashDotDot",
    "sysDash": "sysDash",
    "sysDashDot": "sysDashDot",
    "sysDashDotDot": "sysDashDotDot",
    "dot": "dot",
    "sysDot": "sysDot",
}

_DASH_LOWER_TO_PRST: dict[str, str] = {k.lower(): v for k, v in _DASH_TO_PRST.items()}

_CAP_TO_OOXML: dict[StrokeLineCap, str] = {
    "butt": "flat",
    "round": "rnd",
    "square": "sq",
}

_VALID_ARROW_TYPES: frozenset[str] = frozenset(
    {"none", "triangle", "stealth", "diamond", "oval", "arrow"}
)

_VALID_TRANSITION_TAGS: frozenset[str] = frozenset(
    {
        "blinds",
        "checker",
        "circle",
        "comb",
        "cover",
        "cut",
        "diamond",
        "dissolve",
        "fade",
        "newsflash",
        "plus",
        "pull",
        "push",
        "random",
        "randomBar",
        "split",
        "strips",
        "uncover",
        "wedge",
        "wheel",
        "wipe",
        "zoom",
    }
)

_DIR_WORD_TO_CODE: dict[str, str] = {
    "left": "l",
    "right": "r",
    "up": "u",
    "down": "d",
    "l": "l",
    "r": "r",
    "u": "u",
    "d": "d",
}

_CELL_ANCHOR_TO_OOXML: dict[str, str] = {
    "top": "t",
    "middle": "ctr",
    "bottom": "b",
}


class SlideRelationshipBuilder:
    """Manages OPC relationships for a single emitted slide part."""

    def __init__(self, layout_target: str = "../slideLayouts/slideLayout1.xml") -> None:
        self._rels: list[tuple[str, str, str, str | None]] = []
        self._lookup: dict[tuple[str, str, str | None], str] = {}
        self._next_id = 1
        self._add(REL_TYPE_SLIDE_LAYOUT, layout_target, None)

    def _add(self, rel_type: str, target: str, target_mode: str | None) -> str:
        key = (rel_type, target, target_mode)
        if key in self._lookup:
            return self._lookup[key]
        r_id = f"rId{self._next_id}"
        self._next_id += 1
        self._rels.append((r_id, rel_type, target, target_mode))
        self._lookup[key] = r_id
        return r_id

    def add_image(self, filename: str) -> str:
        """Register an internal relationship to ``../media/<filename>`` and return its rId."""
        return self._add(REL_TYPE_IMAGE, f"../media/{filename}", None)

    def add_slide_link(self, emitted_slide_index: int) -> str:
        """Register an internal slide-jump relationship to ``slide<N>.xml`` and return its rId."""
        return self._add(REL_TYPE_SLIDE, f"slide{emitted_slide_index}.xml", None)

    def add_external_url(self, url: str) -> str:
        """Register an external hyperlink relationship and return its rId."""
        return self._add(REL_TYPE_HYPERLINK, url, "External")

    def to_xml_bytes(self) -> bytes:
        """Serialize the relationships into UTF-8 OPC ``.rels`` XML bytes."""
        default_nsmap: Any = cast(Any, {None: REL_NS})
        root = etree.Element(f"{{{REL_NS}}}Relationships", nsmap=default_nsmap)
        for r_id, rel_type, target, target_mode in self._rels:
            attrib = {"Id": r_id, "Type": rel_type, "Target": target}
            if target_mode is not None:
                attrib["TargetMode"] = target_mode
            etree.SubElement(root, f"{{{REL_NS}}}Relationship", attrib=attrib)
        return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


@dataclass
class SlideBuildContext:
    """Mutable per-slide state shared across background, shape, and timing builders."""

    slide: SlideNode
    emitted_slide_index: int
    hidden: bool
    metrics: SlideMetrics
    theme_map: ThemeColorMap
    custom_shows: Mapping[str, CustomShowDef]
    orig_slide_num_to_emitted: Mapping[int, int]
    media_by_key: Mapping[str, MediaBlob]
    diagnostics: list[Diagnostic]
    rels: SlideRelationshipBuilder = field(default_factory=SlideRelationshipBuilder)
    _next_spid: int = 2
    existing_slide_titles: set[str] = field(default_factory=set)
    bindings_by_elem_id: dict[int, ShapeAnimationBinding] = field(default_factory=dict)
    spids_by_shape_id: dict[str, list[str]] = field(default_factory=dict)
    spids_by_shape_name: dict[str, list[str]] = field(default_factory=dict)
    overlay_events: list[ScheduledOverlayEvent] = field(default_factory=list)

    def alloc_spid(self) -> str:
        """Allocate the next unique positive integer shape ID on this slide (starting at 2)."""
        spid = str(self._next_spid)
        self._next_spid += 1
        return spid

    def lookup_media(
        self,
        image_ref_name: str | None,
        fallback_filename: str | None = None,
    ) -> MediaBlob | None:
        """Find an embedded MediaBlob by filename, basename, or archive-relative path."""
        candidates: list[str] = []
        for raw in (image_ref_name, fallback_filename):
            if not raw:
                continue
            candidates.append(raw)
            base = posixpath.basename(raw)
            if base and base != raw:
                candidates.append(base)
        for key in candidates:
            if key in self.media_by_key:
                return self.media_by_key[key]
        return None

    def register_binding(
        self,
        elem: SlideElement,
        primary_spid: str,
        *,
        companion_spids: tuple[str, ...] = (),
        draw_direction: str | None = None,
    ) -> None:
        """Record assigned OOXML spid(s) for animation and exit-event resolution."""
        binding = ShapeAnimationBinding(
            primary_spid=primary_spid,
            companion_spids=companion_spids,
            draw_direction=draw_direction,
        )
        self.bindings_by_elem_id[id(elem)] = binding
        all_ids = list(binding.all_spids)
        if elem.shape_id:
            self.spids_by_shape_id.setdefault(elem.shape_id, []).extend(all_ids)
        if elem.shape_name:
            self.spids_by_shape_name.setdefault(elem.shape_name, []).extend(all_ids)


def _direction_from_delta(dx: float, dy: float) -> str:
    """Return dominant cardinal direction ('left', 'right', 'up', 'down') for a vector."""
    if abs(dx) >= abs(dy):
        return "right" if dx >= 0 else "left"
    return "down" if dy >= 0 else "up"


def _build_xfrm(
    x_emu: int,
    y_emu: int,
    w_emu: int,
    h_emu: int,
    *,
    tag: str = "a:xfrm",
    rotation: float = 0.0,
    flip_h: bool = False,
    flip_v: bool = False,
) -> XmlElement:
    """Build an ``a:xfrm`` or ``p:xfrm`` element with exact EMU offset, extent, flip, and rot."""
    xfrm = etree.Element(qn(tag))
    norm_rot = float(rotation) % 360.0
    if abs(norm_rot) > 1e-6 and abs(norm_rot - 360.0) > 1e-6:
        xfrm.set("rot", str(round(norm_rot * 60000.0)))
    if flip_h:
        xfrm.set("flipH", "1")
    if flip_v:
        xfrm.set("flipV", "1")
    etree.SubElement(xfrm, qn("a:off"), x=str(x_emu), y=str(y_emu))
    etree.SubElement(xfrm, qn("a:ext"), cx=str(max(0, w_emu)), cy=str(max(0, h_emu)))
    return xfrm


def _build_xfrm_from_box(
    layout: BoundingBox | None,
    metrics: SlideMetrics,
    *,
    tag: str = "a:xfrm",
) -> XmlElement:
    """Build a transform element from a canvas BoundingBox (defaulting to 0,0,100,40)."""
    box = layout if layout is not None else BoundingBox(x=0, y=0, width=100, height=40)
    return _build_xfrm(
        metrics.x_emu(box.x),
        metrics.y_emu(box.y),
        metrics.w_emu(box.width),
        metrics.h_emu(box.height),
        tag=tag,
        rotation=float(box.rotation),
    )


def _arrow_dim_from_head_size(head_size: float | None) -> str:
    """Map numeric MBS head_size onto DrawingML arrow size token ('sm', 'med', 'lg')."""
    if head_size is None:
        return "med"
    if head_size <= 2.2:
        return "sm"
    if head_size >= 2.8:
        return "lg"
    return "med"


def _resolve_prst_dash(raw_dash: str | None, stroke_width_px: float) -> str | None:
    """Map an OOXML dash name or SVG numeric stroke-dasharray onto ST_PresetLineDashVal."""
    if not raw_dash:
        return None
    cleaned = raw_dash.strip()
    if not cleaned:
        return None

    direct = _DASH_TO_PRST.get(cleaned) or _DASH_LOWER_TO_PRST.get(cleaned.lower())
    if direct is not None:
        return None if direct == "solid" else direct

    nums = [float(tok) for tok in _DASH_NUM_RE.findall(cleaned)]
    if not nums or all(val <= 0.0 for val in nums):
        return None

    eff_w = max(stroke_width_px, 1.0)
    dashes = nums[0::2]
    gaps = nums[1::2] if len(nums) > 1 else dashes

    if len(dashes) >= 2 and max(dashes) > 1.5 * max(min(dashes), 1e-6):
        if len(dashes) >= 3:
            return "lgDashDotDot"
        if max(dashes) / eff_w >= 5.0:
            return "lgDashDot"
        return "dashDot"

    dash_len = dashes[0]
    gap_len = gaps[0]
    ratio = dash_len / eff_w
    if ratio <= 1.8:
        return "sysDot" if gap_len <= 2.0 * dash_len else "dot"
    if ratio <= 5.5:
        return "dash"
    return "lgDash"


def _arrow_dim_from_marker(marker: CircleMarker, stroke_width: float) -> str:
    """Map CircleMarker radius relative to stroke width onto DrawingML ('sm', 'med', 'lg')."""
    ratio = float(marker.radius) / max(stroke_width, 1.0)
    if ratio <= 1.2:
        return "sm"
    if ratio >= 1.9:
        return "lg"
    return "med"


def _build_ln_element(
    stroke: StrokeSpec | None,
    metrics: SlideMetrics,
    theme_map: ThemeColorMap,
    *,
    tag: str = "a:ln",
    arrow_ends: ArrowEnds | None = None,
    start_marker: CircleMarker | None = None,
    end_marker: CircleMarker | None = None,
    default_color: str | None = None,
    default_width_px: float | None = None,
) -> XmlElement | None:
    """Build an ECMA-376 ``a:ln`` (or cell border ``a:lnL/R/T/B``) element."""
    has_stroke = stroke is not None
    has_ends = arrow_ends is not None or start_marker is not None or end_marker is not None
    if not has_stroke and not has_ends and default_color is None:
        return None

    width_px: float | None = (
        float(stroke.width)
        if (stroke is not None and stroke.width is not None)
        else default_width_px
    )
    color_hex, color_opacity = resolve_color(
        stroke.color if stroke is not None else None,
        stroke.color_value if stroke is not None else None,
        theme_colors=theme_map,
        default_hex=default_color,
    )
    if color_hex is None and stroke is not None and stroke.theme_color:
        color_hex, color_opacity = resolve_color(
            stroke.theme_color,
            None,
            theme_colors=theme_map,
            default_hex=default_color,
        )

    ln = etree.Element(qn(tag))
    if width_px is not None and width_px > 0:
        ln.set("w", str(metrics.stroke_emu(width_px)))
    if stroke is not None and stroke.linecap in _CAP_TO_OOXML:
        ln.set("cap", _CAP_TO_OOXML[stroke.linecap])

    # ECMA-376 CT_LineProperties child sequence: fill -> prstDash -> join -> headEnd -> tailEnd
    if color_hex is not None:
        ln.append(build_solid_fill(color_hex, color_opacity))
    else:
        etree.SubElement(ln, qn("a:noFill"))

    eff_stroke_w = width_px if (width_px is not None and width_px > 0) else 3.0

    if stroke is not None and stroke.dash:
        dash_val = _resolve_prst_dash(stroke.dash, eff_stroke_w)
        if dash_val is not None:
            etree.SubElement(ln, qn("a:prstDash"), val=dash_val)

    if stroke is not None and stroke.linejoin:
        if stroke.linejoin == "round":
            etree.SubElement(ln, qn("a:round"))
        elif stroke.linejoin == "bevel":
            etree.SubElement(ln, qn("a:bevel"))
        elif stroke.linejoin == "miter":
            etree.SubElement(ln, qn("a:miter"))

    # Head end (start)
    head_type: str | None = None
    head_dim = "med"
    if arrow_ends is not None and arrow_ends.head_end and arrow_ends.head_end != "none":
        head_type = (
            arrow_ends.head_end if arrow_ends.head_end in _VALID_ARROW_TYPES else "triangle"
        )
        head_dim = _arrow_dim_from_head_size(
            float(arrow_ends.head_size) if arrow_ends.head_size is not None else None
        )
    elif start_marker is not None:
        head_type = "oval"
        head_dim = _arrow_dim_from_marker(start_marker, eff_stroke_w)

    if head_type is not None:
        if head_type == "oval" and start_marker is not None:
            head_dim = _arrow_dim_from_marker(start_marker, eff_stroke_w)
        etree.SubElement(ln, qn("a:headEnd"), type=head_type, w=head_dim, len=head_dim)

    # Tail end (end)
    tail_type: str | None = None
    tail_dim = "med"
    if arrow_ends is not None and arrow_ends.tail_end and arrow_ends.tail_end != "none":
        tail_type = (
            arrow_ends.tail_end if arrow_ends.tail_end in _VALID_ARROW_TYPES else "triangle"
        )
        tail_dim = _arrow_dim_from_head_size(
            float(arrow_ends.head_size) if arrow_ends.head_size is not None else None
        )
    elif end_marker is not None:
        tail_type = "oval"
        tail_dim = _arrow_dim_from_marker(end_marker, eff_stroke_w)

    if tail_type is not None:
        if tail_type == "oval" and end_marker is not None:
            tail_dim = _arrow_dim_from_marker(end_marker, eff_stroke_w)
        etree.SubElement(ln, qn("a:tailEnd"), type=tail_type, w=tail_dim, len=tail_dim)

    return ln


def _resolve_custom_show_id(
    hyperlink: Hyperlink,
    custom_shows: Mapping[str, CustomShowDef],
) -> int | None:
    """Resolve a Hyperlink's target CustomShowDef numeric id."""
    if hyperlink.id is not None:
        return hyperlink.id
    candidates = [hyperlink.name, hyperlink.drill_to, hyperlink.click_to]
    for cand in candidates:
        if not cand:
            continue
        cand_lower = cand.strip().lower()
        cand_slug = cand_lower.split("/")[-1].replace("-", "").replace("_", "")
        for show in custom_shows.values():
            show_lower = show.name.strip().lower()
            show_slug = show_lower.split("/")[-1].replace("-", "").replace("_", "")
            if show_lower == cand_lower or show_slug == cand_slug:
                return show.id
    return None


def _attach_hyperlink(
    cnvpr: XmlElement,
    hyperlink: Hyperlink | None,
    ctx: SlideBuildContext,
) -> None:
    """Append an ``a:hlinkClick`` child onto ``p:cNvPr`` when a Hyperlink is present."""
    if hyperlink is None:
        return

    if hyperlink.type == "customshow":
        show_id = _resolve_custom_show_id(hyperlink, ctx.custom_shows)
        if show_id is not None:
            use_return = hyperlink.return_here or bool(hyperlink.drill_to)
            suffix = "&return=true" if use_return else ""
            etree.SubElement(
                cnvpr,
                qn("a:hlinkClick"),
                action=f"ppaction://customshow?id={show_id}{suffix}",
            )
            return
        # Fall back to slide jump if a slide_number is available.
        if hyperlink.slide_number is not None:
            emitted_idx = ctx.orig_slide_num_to_emitted.get(
                hyperlink.slide_number, hyperlink.slide_number
            )
            r_id = ctx.rels.add_slide_link(emitted_idx)
            etree.SubElement(
                cnvpr,
                qn("a:hlinkClick"),
                attrib={qn("r:id"): r_id, "action": "ppaction://hlinksldjump"},
            )
            return
        return

    if hyperlink.type == "slide":
        if hyperlink.slide_number is None:
            return
        emitted_idx = ctx.orig_slide_num_to_emitted.get(
            hyperlink.slide_number, hyperlink.slide_number
        )
        r_id = ctx.rels.add_slide_link(emitted_idx)
        etree.SubElement(
            cnvpr,
            qn("a:hlinkClick"),
            attrib={qn("r:id"): r_id, "action": "ppaction://hlinksldjump"},
        )
        return

    if hyperlink.type == "url":
        if not hyperlink.url:
            return
        r_id = ctx.rels.add_external_url(hyperlink.url)
        etree.SubElement(cnvpr, qn("a:hlinkClick"), attrib={qn("r:id"): r_id})
        return

    if hyperlink.type == "action":
        action_str = hyperlink.action or "ppaction://hlinkshowjump?jump=nextslide"
        attrib: dict[str, str] = {"action": action_str}
        if hyperlink.url:
            attrib[qn("r:id")] = ctx.rels.add_external_url(hyperlink.url)
        etree.SubElement(cnvpr, qn("a:hlinkClick"), attrib=attrib)


def _build_slide_background(
    bg: SlideBackground | None,
    ctx: SlideBuildContext,
) -> XmlElement | None:
    """Build a ``p:bg`` element for a solid color or stretched blipFill image background."""
    if bg is None:
        return None

    if bg.image:
        fallback = bg.image_ref.filename if bg.image_ref is not None else None
        blob = ctx.lookup_media(bg.image, fallback)
        if blob is not None:
            r_id = ctx.rels.add_image(blob.filename)
            bg_el = etree.Element(qn("p:bg"))
            bg_pr = etree.SubElement(bg_el, qn("p:bgPr"))
            blip_fill = etree.SubElement(bg_pr, qn("a:blipFill"))
            etree.SubElement(blip_fill, qn("a:blip"), attrib={qn("r:embed"): r_id})
            stretch = etree.SubElement(blip_fill, qn("a:stretch"))
            etree.SubElement(stretch, qn("a:fillRect"))
            etree.SubElement(bg_pr, qn("a:effectLst"))
            return bg_el
        ctx.diagnostics.append(
            Diagnostic(
                code="MISSING_ASSET",
                severity="warning",
                slide_number=ctx.slide.slide_number,
                message=f"Missing background media asset {bg.image!r}; falling back to fill color.",
            )
        )

    hex6, opacity = resolve_color(bg.fill, bg.fill_color, theme_colors=ctx.theme_map)
    if hex6 is None:
        return None

    bg_el = etree.Element(qn("p:bg"))
    bg_pr = etree.SubElement(bg_el, qn("p:bgPr"))
    bg_pr.append(build_solid_fill(hex6, opacity))
    etree.SubElement(bg_pr, qn("a:effectLst"))
    return bg_el


def _build_slide_transition(transition: SlideTransition | None) -> XmlElement | None:
    """Build a PresentationML ``p:transition`` element honoring duration and direction."""
    if transition is None:
        return None
    if (
        transition.effect == "none"
        and transition.raw_type is None
        and transition.duration_ms is None
        and transition.advance_on_click is None
    ):
        return None

    trans_el = etree.Element(qn("p:transition"), nsmap={"p14": P14_NS})

    if transition.duration_ms is not None:
        dur = max(0, int(transition.duration_ms))
        if dur <= 350:
            trans_el.set("spd", "fast")
        elif dur >= 800:
            trans_el.set("spd", "slow")
        else:
            trans_el.set("spd", "med")
        trans_el.set(f"{{{P14_NS}}}dur", str(dur))

    if transition.advance_on_click is True:
        trans_el.set("advClick", "1")
    elif transition.advance_on_click is False:
        trans_el.set("advClick", "0")

    raw_tag = transition.raw_type if transition.raw_type in _VALID_TRANSITION_TAGS else None
    direction = _DIR_WORD_TO_CODE.get((transition.direction or "").lower())

    if raw_tag is not None:
        child = etree.SubElement(trans_el, qn(f"p:{raw_tag}"))
        if direction:
            child.set("dir", direction)
        return trans_el

    eff = transition.effect
    if eff == "fade":
        etree.SubElement(trans_el, qn("p:fade"))
    elif eff == "wipe":
        child = etree.SubElement(trans_el, qn("p:wipe"))
        if direction:
            child.set("dir", direction)
    elif eff.startswith("wipe-"):
        dir_code = _DIR_WORD_TO_CODE.get(eff.removeprefix("wipe-"), "r")
        etree.SubElement(trans_el, qn("p:wipe"), dir=dir_code)
    elif eff.startswith("fly-"):
        dir_code = _DIR_WORD_TO_CODE.get(eff.removeprefix("fly-"), "l")
        etree.SubElement(trans_el, qn("p:push"), dir=dir_code)
    elif eff == "scale":
        etree.SubElement(trans_el, qn("p:zoom"))
    elif eff == "draw":
        etree.SubElement(trans_el, qn("p:wipe"), dir="r")
    else:
        etree.SubElement(trans_el, qn("p:cut"))

    return trans_el


def _build_connector_element(
    spid: str,
    name: str,
    start: Point2D,
    end: Point2D,
    stroke: StrokeSpec | None,
    ctx: SlideBuildContext,
    *,
    arrow_ends: ArrowEnds | None = None,
    start_marker: CircleMarker | None = None,
    end_marker: CircleMarker | None = None,
    hyperlink: Hyperlink | None = None,
) -> XmlElement:
    """Emit a ``p:cxnSp`` straightConnector1 whose xfrm flips exactly match ``start -> end``."""
    sx, sy = float(start.x), float(start.y)
    ex, ey = float(end.x), float(end.y)
    min_x = min(sx, ex)
    min_y = min(sy, ey)
    w = abs(ex - sx)
    h = abs(ey - sy)
    flip_h = ex < sx
    flip_v = ey < sy

    cxn = etree.Element(qn("p:cxnSp"))
    nv = etree.SubElement(cxn, qn("p:nvCxnSpPr"))
    cnvpr = etree.SubElement(nv, qn("p:cNvPr"), id=spid, name=sanitize_xml_text(name))
    _attach_hyperlink(cnvpr, hyperlink, ctx)
    etree.SubElement(nv, qn("p:cNvCxnSpPr"))
    etree.SubElement(nv, qn("p:nvPr"))

    sp_pr = etree.SubElement(cxn, qn("p:spPr"))
    sp_pr.append(
        _build_xfrm(
            ctx.metrics.x_emu(min_x),
            ctx.metrics.y_emu(min_y),
            ctx.metrics.w_emu(w),
            ctx.metrics.h_emu(h),
            flip_h=flip_h,
            flip_v=flip_v,
        )
    )
    prst = etree.SubElement(sp_pr, qn("a:prstGeom"), prst="straightConnector1")
    etree.SubElement(prst, qn("a:avLst"))

    ln = _build_ln_element(
        stroke,
        ctx.metrics,
        ctx.theme_map,
        arrow_ends=arrow_ends,
        start_marker=start_marker,
        end_marker=end_marker,
        default_color="#000000",
        default_width_px=2.0,
    )
    if ln is not None:
        sp_pr.append(ln)
    return cxn


_CubicSegment = tuple[
    tuple[float, float],
    tuple[float, float],
    tuple[float, float],
    tuple[float, float],
]


def _elliptical_arc_to_cubics(
    start: tuple[float, float],
    end: tuple[float, float],
    rx_in: float,
    ry_in: float,
    large_arc_flag: int,
    sweep_flag: int,
    x_axis_rotation_deg: float = 0.0,
) -> list[_CubicSegment]:
    """Convert a W3C SVG elliptical arc into 1..4 smooth cubic Bezier segments (<= 90 deg each)."""
    x1, y1 = start
    x2, y2 = end
    if math.hypot(x2 - x1, y2 - y1) < 1e-6:
        return []

    rx = abs(rx_in)
    ry = abs(ry_in)
    if rx < 1e-6 or ry < 1e-6:
        c1 = (x1 + (x2 - x1) / 3.0, y1 + (y2 - y1) / 3.0)
        c2 = (x1 + 2.0 * (x2 - x1) / 3.0, y1 + 2.0 * (y2 - y1) / 3.0)
        return [(start, c1, c2, end)]

    phi = math.radians(x_axis_rotation_deg % 360.0)
    cos_phi = math.cos(phi)
    sin_phi = math.sin(phi)

    # W3C F.6.5.1
    dx2 = (x1 - x2) / 2.0
    dy2 = (y1 - y2) / 2.0
    x1p = cos_phi * dx2 + sin_phi * dy2
    y1p = -sin_phi * dx2 + cos_phi * dy2

    # W3C F.6.6.3 radius scaling
    lam = (x1p * x1p) / (rx * rx) + (y1p * y1p) / (ry * ry)
    if lam > 1.0:
        scale = math.sqrt(lam)
        rx *= scale
        ry *= scale

    # W3C F.6.5.2 center in prime space
    rx2 = rx * rx
    ry2 = ry * ry
    x1p2 = x1p * x1p
    y1p2 = y1p * y1p
    num = max(0.0, rx2 * ry2 - rx2 * y1p2 - ry2 * x1p2)
    den = rx2 * y1p2 + ry2 * x1p2
    coef = math.sqrt(num / den) if den > 1e-12 else 0.0
    if large_arc_flag == sweep_flag:
        coef = -coef

    cxp = coef * (rx * y1p / ry)
    cyp = coef * (-ry * x1p / rx)

    # W3C F.6.5.3 center in canvas space
    cx = cos_phi * cxp - sin_phi * cyp + (x1 + x2) / 2.0
    cy = sin_phi * cxp + cos_phi * cyp + (y1 + y2) / 2.0

    # W3C F.6.5.5 start angle and sweep angle
    def _vec_angle(ux: float, uy: float, vx: float, vy: float) -> float:
        dot = ux * vx + uy * vy
        mag = math.hypot(ux, uy) * math.hypot(vx, vy)
        if mag < 1e-12:
            return 0.0
        cos_val = max(-1.0, min(1.0, dot / mag))
        ang = math.acos(cos_val)
        if ux * vy - uy * vx < 0:
            ang = -ang
        return ang

    ux = (x1p - cxp) / rx
    uy = (y1p - cyp) / ry
    vx = (-x1p - cxp) / rx
    vy = (-y1p - cyp) / ry

    theta1 = _vec_angle(1.0, 0.0, ux, uy)
    dtheta = _vec_angle(ux, uy, vx, vy)

    if sweep_flag == 0 and dtheta > 0:
        dtheta -= 2.0 * math.pi
    elif sweep_flag == 1 and dtheta < 0:
        dtheta += 2.0 * math.pi

    # Split into 2..4 segments when large_arc_flag == 1 (<= 90 deg each).
    seg_count = max(1, math.ceil(abs(dtheta) / (math.pi / 2.0)))
    if large_arc_flag == 1 and seg_count < 2:
        seg_count = 2
    seg_count = min(seg_count, 4) if abs(dtheta) <= 2.0 * math.pi + 1e-6 else seg_count

    step_dt = dtheta / seg_count
    alpha = (4.0 / 3.0) * math.tan(step_dt / 4.0)

    def _to_canvas(ex_local: float, ey_local: float) -> tuple[float, float]:
        return (
            cx + cos_phi * ex_local - sin_phi * ey_local,
            cy + sin_phi * ex_local + cos_phi * ey_local,
        )

    cubics: list[
        tuple[tuple[float, float], tuple[float, float], tuple[float, float], tuple[float, float]]
    ] = []
    for idx in range(seg_count):
        t1 = theta1 + idx * step_dt
        t2 = t1 + step_dt
        c1_t, s1_t = math.cos(t1), math.sin(t1)
        c2_t, s2_t = math.cos(t2), math.sin(t2)

        p0 = _to_canvas(rx * c1_t, ry * s1_t)
        p3 = _to_canvas(rx * c2_t, ry * s2_t)
        cp1 = _to_canvas(rx * (c1_t - alpha * s1_t), ry * (s1_t + alpha * c1_t))
        cp2 = _to_canvas(rx * (c2_t + alpha * s2_t), ry * (s2_t - alpha * c2_t))
        cubics.append((p0, cp1, cp2, p3))

    return cubics


def _build_arc_shape(
    spid: str,
    elem: ShapeElement,
    arc: ArcPath,
    ctx: SlideBuildContext,
) -> XmlElement:
    """Emit a ``p:sp`` with ``a:custGeom`` cubic Bezier curve(s) for an ArcPath."""
    p0 = (float(arc.start.x), float(arc.start.y))
    p_end = (float(arc.end.x), float(arc.end.y))
    dx = p_end[0] - p0[0]
    dy = p_end[1] - p0[1]
    chord = math.hypot(dx, dy)

    cubics: list[
        tuple[tuple[float, float], tuple[float, float], tuple[float, float], tuple[float, float]]
    ]

    if arc.large_arc:
        if arc.rx is not None:
            rx = abs(float(arc.rx))
            ry = abs(float(arc.ry)) if arc.ry is not None else rx
            large_flag = 1
        elif arc.ry is not None:
            ry = abs(float(arc.ry))
            rx = ry
            large_flag = 1
        else:
            sag = abs(float(arc.curve))
            radius = (chord * chord + 4.0 * sag * sag) / (8.0 * sag) if sag > 1e-6 else chord / 2.0
            rx = max(radius, 1.0)
            ry = rx
            large_flag = 1 if sag > chord / 2.0 else 0
        sweep_flag = 1 if float(arc.curve) >= 0.0 else 0
        cubics = _elliptical_arc_to_cubics(p0, p_end, rx, ry, large_flag, sweep_flag)
    else:
        mid = ((p0[0] + p_end[0]) / 2.0, (p0[1] + p_end[1]) / 2.0)
        if chord > 1e-6:
            perp_x, perp_y = -dy / chord, dx / chord
            unit_x, unit_y = dx / chord, dy / chord
            curve_val = float(arc.curve)
            shift_val = float(arc.shift or 0.0)
            ctrl = (
                mid[0] + perp_x * curve_val + unit_x * shift_val,
                mid[1] + perp_y * curve_val + unit_y * shift_val,
            )
        else:
            ctrl = mid
        # Exact degree elevation from quadratic (P0, C, P2) to cubic (P0, C1, C2, P2).
        c1 = (p0[0] + (2.0 / 3.0) * (ctrl[0] - p0[0]), p0[1] + (2.0 / 3.0) * (ctrl[1] - p0[1]))
        c2 = (
            p_end[0] + (2.0 / 3.0) * (ctrl[0] - p_end[0]),
            p_end[1] + (2.0 / 3.0) * (ctrl[1] - p_end[1]),
        )
        cubics = [(p0, c1, c2, p_end)]

    all_pts: list[tuple[float, float]] = [p0, p_end]
    for seg_p0, seg_c1, seg_c2, seg_p3 in cubics:
        all_pts.extend((seg_p0, seg_c1, seg_c2, seg_p3))

    min_x = min(pt[0] for pt in all_pts)
    max_x = max(pt[0] for pt in all_pts)
    min_y = min(pt[1] for pt in all_pts)
    max_y = max(pt[1] for pt in all_pts)
    box_w = max(max_x - min_x, 1.0)
    box_h = max(max_y - min_y, 1.0)

    path_w = max(100, round(box_w * 100.0))
    path_h = max(100, round(box_h * 100.0))

    def _to_path(pt: tuple[float, float]) -> tuple[str, str]:
        px = round(((pt[0] - min_x) / box_w) * path_w)
        py = round(((pt[1] - min_y) / box_h) * path_h)
        return str(max(0, min(path_w, px))), str(max(0, min(path_h, py)))

    fill_hex, fill_opacity = resolve_color(elem.fill, elem.fill_color, theme_colors=ctx.theme_map)

    sp = etree.Element(qn("p:sp"))
    nv = etree.SubElement(sp, qn("p:nvSpPr"))
    cnvpr = etree.SubElement(nv, qn("p:cNvPr"), id=spid, name=sanitize_xml_text(elem.shape_name))
    _attach_hyperlink(cnvpr, elem.hyperlink, ctx)
    etree.SubElement(nv, qn("p:cNvSpPr"))
    etree.SubElement(nv, qn("p:nvPr"))

    sp_pr = etree.SubElement(sp, qn("p:spPr"))
    sp_pr.append(
        _build_xfrm(
            ctx.metrics.x_emu(min_x),
            ctx.metrics.y_emu(min_y),
            ctx.metrics.w_emu(box_w),
            ctx.metrics.h_emu(box_h),
        )
    )

    cust = etree.SubElement(sp_pr, qn("a:custGeom"))
    etree.SubElement(cust, qn("a:avLst"))
    etree.SubElement(cust, qn("a:gdLst"))
    etree.SubElement(cust, qn("a:ahLst"))
    etree.SubElement(cust, qn("a:cxnLst"))
    path_lst = etree.SubElement(cust, qn("a:pathLst"))
    path_attrib = {"w": str(path_w), "h": str(path_h)}
    if fill_hex is None:
        path_attrib["fill"] = "none"
    path_el = etree.SubElement(path_lst, qn("a:path"), attrib=path_attrib)

    move_el = etree.SubElement(path_el, qn("a:moveTo"))
    mx, my = _to_path(p0)
    etree.SubElement(move_el, qn("a:pt"), x=mx, y=my)

    for _seg_p0, seg_c1, seg_c2, seg_p3 in cubics:
        bez = etree.SubElement(path_el, qn("a:cubicBezTo"))
        for pt in (seg_c1, seg_c2, seg_p3):
            px, py = _to_path(pt)
            etree.SubElement(bez, qn("a:pt"), x=px, y=py)

    if fill_hex is not None:
        sp_pr.append(build_solid_fill(fill_hex, fill_opacity))
    else:
        etree.SubElement(sp_pr, qn("a:noFill"))

    ln = _build_ln_element(
        elem.line,
        ctx.metrics,
        ctx.theme_map,
        arrow_ends=elem.arrow_ends,
        start_marker=elem.start_marker,
        end_marker=elem.end_marker,
        default_color="#0000CC",
        default_width_px=4.0,
    )
    if ln is not None:
        sp_pr.append(ln)

    return sp


_SvgCmd = tuple[str, tuple[tuple[float, float], ...]]


def _parse_svg_path_commands(svg_d: str) -> list[_SvgCmd]:
    """Parse an SVG path ``d`` string into absolute DrawingML-ready path commands."""
    tokens = _SVG_TOKEN_RE.findall(svg_d)
    if not tokens:
        return []

    cmds: list[_SvgCmd] = []
    idx = 0
    n = len(tokens)
    cur_cmd = ""
    cur_x, cur_y = 0.0, 0.0
    sub_start_x, sub_start_y = 0.0, 0.0
    prev_cmd = ""
    prev_cp_x, prev_cp_y = 0.0, 0.0

    def _is_num(pos: int) -> bool:
        return pos < n and not tokens[pos][0].isalpha()

    def _read_num() -> float:
        nonlocal idx
        val = float(tokens[idx])
        idx += 1
        return val

    while idx < n:
        tok = tokens[idx]
        if tok[0].isalpha():
            cur_cmd = tok
            idx += 1
            if cur_cmd in ("Z", "z"):
                cmds.append(("Z", ()))
                cur_x, cur_y = sub_start_x, sub_start_y
                prev_cmd = cur_cmd
                continue
        elif not cur_cmd:
            idx += 1
            continue

        rel = cur_cmd.islower()
        upper = cur_cmd.upper()

        if upper == "M":
            if not _is_num(idx) or not _is_num(idx + 1):
                break
            x = _read_num() + (cur_x if rel else 0.0)
            y = _read_num() + (cur_y if rel else 0.0)
            cmds.append(("M", ((x, y),)))
            cur_x, cur_y = x, y
            sub_start_x, sub_start_y = x, y
            prev_cmd = cur_cmd
            cur_cmd = "l" if rel else "L"
        elif upper == "L":
            if not _is_num(idx) or not _is_num(idx + 1):
                break
            x = _read_num() + (cur_x if rel else 0.0)
            y = _read_num() + (cur_y if rel else 0.0)
            cmds.append(("L", ((x, y),)))
            cur_x, cur_y = x, y
            prev_cmd = cur_cmd
        elif upper == "H":
            if not _is_num(idx):
                break
            x = _read_num() + (cur_x if rel else 0.0)
            cmds.append(("L", ((x, cur_y),)))
            cur_x = x
            prev_cmd = cur_cmd
        elif upper == "V":
            if not _is_num(idx):
                break
            y = _read_num() + (cur_y if rel else 0.0)
            cmds.append(("L", ((cur_x, y),)))
            cur_y = y
            prev_cmd = cur_cmd
        elif upper == "C":
            if idx + 5 >= n or not all(_is_num(idx + k) for k in range(6)):
                break
            ox, oy = (cur_x, cur_y) if rel else (0.0, 0.0)
            x1, y1 = _read_num() + ox, _read_num() + oy
            x2, y2 = _read_num() + ox, _read_num() + oy
            x, y = _read_num() + ox, _read_num() + oy
            cmds.append(("C", ((x1, y1), (x2, y2), (x, y))))
            prev_cp_x, prev_cp_y = x2, y2
            cur_x, cur_y = x, y
            prev_cmd = cur_cmd
        elif upper == "S":
            if idx + 3 >= n or not all(_is_num(idx + k) for k in range(4)):
                break
            ox, oy = (cur_x, cur_y) if rel else (0.0, 0.0)
            if prev_cmd.upper() in ("C", "S"):
                x1, y1 = 2.0 * cur_x - prev_cp_x, 2.0 * cur_y - prev_cp_y
            else:
                x1, y1 = cur_x, cur_y
            x2, y2 = _read_num() + ox, _read_num() + oy
            x, y = _read_num() + ox, _read_num() + oy
            cmds.append(("C", ((x1, y1), (x2, y2), (x, y))))
            prev_cp_x, prev_cp_y = x2, y2
            cur_x, cur_y = x, y
            prev_cmd = cur_cmd
        elif upper == "Q":
            if idx + 3 >= n or not all(_is_num(idx + k) for k in range(4)):
                break
            ox, oy = (cur_x, cur_y) if rel else (0.0, 0.0)
            x1, y1 = _read_num() + ox, _read_num() + oy
            x, y = _read_num() + ox, _read_num() + oy
            cmds.append(("Q", ((x1, y1), (x, y))))
            prev_cp_x, prev_cp_y = x1, y1
            cur_x, cur_y = x, y
            prev_cmd = cur_cmd
        elif upper == "T":
            if idx + 1 >= n or not _is_num(idx) or not _is_num(idx + 1):
                break
            ox, oy = (cur_x, cur_y) if rel else (0.0, 0.0)
            if prev_cmd.upper() in ("Q", "T"):
                x1, y1 = 2.0 * cur_x - prev_cp_x, 2.0 * cur_y - prev_cp_y
            else:
                x1, y1 = cur_x, cur_y
            x, y = _read_num() + ox, _read_num() + oy
            cmds.append(("Q", ((x1, y1), (x, y))))
            prev_cp_x, prev_cp_y = x1, y1
            cur_x, cur_y = x, y
            prev_cmd = cur_cmd
        elif upper == "A":
            if idx + 6 >= n or not all(_is_num(idx + k) for k in range(7)):
                break
            rx_a, ry_a = _read_num(), _read_num()
            rot_a = _read_num()
            large_a = int(round(_read_num()))
            sweep_a = int(round(_read_num()))
            ox, oy = (cur_x, cur_y) if rel else (0.0, 0.0)
            x, y = _read_num() + ox, _read_num() + oy
            for _sp0, sc1, sc2, sp3 in _elliptical_arc_to_cubics(
                (cur_x, cur_y), (x, y), rx_a, ry_a, large_a, sweep_a, rot_a
            ):
                cmds.append(("C", (sc1, sc2, sp3)))
            cur_x, cur_y = x, y
            prev_cmd = cur_cmd
        else:
            break

    return cmds


def _build_cust_geom_shape(
    spid: str,
    elem: ShapeElement,
    cmds: list[_SvgCmd],
    ctx: SlideBuildContext,
    *,
    is_closed: bool = False,
) -> XmlElement:
    """Emit a freeform ``p:sp`` with ``a:custGeom`` from parsed path commands."""
    all_pts = [pt for _, pts in cmds for pt in pts]
    layout = elem.layout

    if layout is not None and float(layout.width) > 0 and float(layout.height) > 0:
        lw = float(layout.width)
        lh = float(layout.height)
        if all_pts:
            pt_min_x = min(p[0] for p in all_pts)
            pt_min_y = min(p[1] for p in all_pts)
            pt_max_x = max(p[0] for p in all_pts)
            pt_max_y = max(p[1] for p in all_pts)
            fits_local = (
                pt_min_x >= -1.0
                and pt_min_y >= -1.0
                and pt_max_x <= lw + 1.0
                and pt_max_y <= lh + 1.0
            )
            if fits_local:
                origin_x, origin_y = 0.0, 0.0
                box_x, box_y = float(layout.x), float(layout.y)
                box_w, box_h = lw, lh
            else:
                origin_x, origin_y = pt_min_x, pt_min_y
                box_x = float(layout.x) + pt_min_x
                box_y = float(layout.y) + pt_min_y
                box_w = max(pt_max_x - pt_min_x, 1.0)
                box_h = max(pt_max_y - pt_min_y, 1.0)
        else:
            origin_x, origin_y = 0.0, 0.0
            box_x, box_y, box_w, box_h = float(layout.x), float(layout.y), lw, lh
        rotation = float(layout.rotation)
    elif all_pts:
        pt_min_x = min(p[0] for p in all_pts)
        pt_min_y = min(p[1] for p in all_pts)
        pt_max_x = max(p[0] for p in all_pts)
        pt_max_y = max(p[1] for p in all_pts)
        origin_x, origin_y = pt_min_x, pt_min_y
        box_x, box_y = pt_min_x, pt_min_y
        box_w = max(pt_max_x - pt_min_x, 1.0)
        box_h = max(pt_max_y - pt_min_y, 1.0)
        rotation = 0.0
    else:
        origin_x, origin_y, box_x, box_y, box_w, box_h, rotation = (
            0.0,
            0.0,
            0.0,
            0.0,
            100.0,
            100.0,
            0.0,
        )

    path_w = max(100, round(box_w * 100.0))
    path_h = max(100, round(box_h * 100.0))

    def _map(pt: tuple[float, float]) -> tuple[str, str]:
        px = round(((pt[0] - origin_x) / box_w) * path_w)
        py = round(((pt[1] - origin_y) / box_h) * path_h)
        return str(max(0, min(path_w, px))), str(max(0, min(path_h, py)))

    fill_hex, fill_opacity = resolve_color(elem.fill, elem.fill_color, theme_colors=ctx.theme_map)

    sp = etree.Element(qn("p:sp"))
    nv = etree.SubElement(sp, qn("p:nvSpPr"))
    cnvpr = etree.SubElement(nv, qn("p:cNvPr"), id=spid, name=sanitize_xml_text(elem.shape_name))
    _attach_hyperlink(cnvpr, elem.hyperlink, ctx)
    etree.SubElement(nv, qn("p:cNvSpPr"))
    etree.SubElement(nv, qn("p:nvPr"))

    sp_pr = etree.SubElement(sp, qn("p:spPr"))
    sp_pr.append(
        _build_xfrm(
            ctx.metrics.x_emu(box_x),
            ctx.metrics.y_emu(box_y),
            ctx.metrics.w_emu(box_w),
            ctx.metrics.h_emu(box_h),
            rotation=rotation,
        )
    )

    cust = etree.SubElement(sp_pr, qn("a:custGeom"))
    etree.SubElement(cust, qn("a:avLst"))
    etree.SubElement(cust, qn("a:gdLst"))
    etree.SubElement(cust, qn("a:ahLst"))
    etree.SubElement(cust, qn("a:cxnLst"))
    path_lst = etree.SubElement(cust, qn("a:pathLst"))
    path_attrib = {"w": str(path_w), "h": str(path_h)}
    if fill_hex is None and not is_closed:
        path_attrib["fill"] = "none"
    path_el = etree.SubElement(path_lst, qn("a:path"), attrib=path_attrib)

    for cmd_type, pts in cmds:
        if cmd_type == "M":
            node = etree.SubElement(path_el, qn("a:moveTo"))
            px, py = _map(pts[0])
            etree.SubElement(node, qn("a:pt"), x=px, y=py)
        elif cmd_type == "L":
            node = etree.SubElement(path_el, qn("a:lnTo"))
            px, py = _map(pts[0])
            etree.SubElement(node, qn("a:pt"), x=px, y=py)
        elif cmd_type == "C":
            node = etree.SubElement(path_el, qn("a:cubicBezTo"))
            for pt in pts:
                px, py = _map(pt)
                etree.SubElement(node, qn("a:pt"), x=px, y=py)
        elif cmd_type == "Q":
            node = etree.SubElement(path_el, qn("a:quadBezTo"))
            for pt in pts:
                px, py = _map(pt)
                etree.SubElement(node, qn("a:pt"), x=px, y=py)
        elif cmd_type == "Z":
            etree.SubElement(path_el, qn("a:close"))

    if fill_hex is not None:
        sp_pr.append(build_solid_fill(fill_hex, fill_opacity))
    else:
        etree.SubElement(sp_pr, qn("a:noFill"))

    ln = _build_ln_element(
        elem.line,
        ctx.metrics,
        ctx.theme_map,
        arrow_ends=elem.arrow_ends,
        start_marker=elem.start_marker,
        end_marker=elem.end_marker,
    )
    if ln is not None:
        sp_pr.append(ln)
    else:
        ln_none = etree.SubElement(sp_pr, qn("a:ln"))
        etree.SubElement(ln_none, qn("a:noFill"))

    return sp


def _resolve_preset_geometry(elem: ShapeElement) -> str:
    """Resolve the DrawingML ``a:prstGeom@prst`` name for a standard ShapeElement."""
    has_radius = elem.corner_radius is not None and float(elem.corner_radius) > 0.0
    if elem.preset_geometry:
        if has_radius and elem.preset_geometry == "rect":
            return "roundRect"
        return elem.preset_geometry

    st = (elem.shape_type or "").strip().lower()
    if st in ("oval", "ellipse", "circle") or st.startswith("oval"):
        return "ellipse"
    if "rounded_rectangle" in st or st == "roundrect":
        return "roundRect"
    if "right_triangle" in st:
        return "rtTriangle"
    if "triangle" in st:
        return "triangle"
    if "diamond" in st:
        return "diamond"
    if "parallelogram" in st:
        return "parallelogram"
    if "trapezoid" in st:
        return "trapezoid"
    if "pentagon" in st:
        return "pentagon"
    if "hexagon" in st:
        return "hexagon"
    if "octagon" in st:
        return "octagon"
    if st in ("plus", "cross"):
        return "plus"
    return "roundRect" if has_radius else "rect"


def _has_distinct_rect_sides(rect_stroke: RectStroke | None) -> bool:
    """Return True when RectStroke specifies per-side overrides."""
    if rect_stroke is None:
        return False
    return any(
        side is not None
        for side in (rect_stroke.top, rect_stroke.right, rect_stroke.bottom, rect_stroke.left)
    )


def _merge_rect_side_stroke(rect_stroke: RectStroke, side: StrokeSpec | None) -> StrokeSpec | None:
    """Resolve a single RectStroke side falling back to base RectStroke defaults."""
    if side is None:
        if rect_stroke.width is not None and float(rect_stroke.width) > 0:
            return StrokeSpec(
                width=rect_stroke.width,
                color=rect_stroke.color,
                color_value=rect_stroke.color_value,
                dash=rect_stroke.dash,
                linecap=rect_stroke.linecap,
                linejoin=rect_stroke.linejoin,
            )
        return None
    eff_width = side.width if side.width is not None else rect_stroke.width
    if eff_width is not None and float(eff_width) <= 0:
        return None
    return StrokeSpec(
        width=eff_width,
        color=side.color if side.color is not None else rect_stroke.color,
        color_value=side.color_value if side.color_value is not None else rect_stroke.color_value,
        theme_color=side.theme_color,
        dash=side.dash if side.dash is not None else rect_stroke.dash,
        linecap=side.linecap if side.linecap is not None else rect_stroke.linecap,
        linejoin=side.linejoin if side.linejoin is not None else rect_stroke.linejoin,
    )


def _emit_rect_side_connectors(
    elem: ShapeElement,
    rect_stroke: RectStroke,
    ctx: SlideBuildContext,
    sp_tree: XmlElement,
) -> tuple[str, ...]:
    """Emit individual ``p:cxnSp`` edge lines for each non-zero side of a RectStroke."""
    layout = elem.layout
    if layout is None:
        return ()

    x, y = float(layout.x), float(layout.y)
    w, h = float(layout.width), float(layout.height)
    rot = float(layout.rotation)
    cx, cy = x + w / 2.0, y + h / 2.0

    def _pt(px: float, py: float) -> Point2D:
        rx, ry = rotate_point(px, py, cx, cy, rot) if rot else (px, py)
        return Point2D(x=rx, y=ry)

    edges: tuple[tuple[str, StrokeSpec | None, Point2D, Point2D], ...] = (
        ("top", _merge_rect_side_stroke(rect_stroke, rect_stroke.top), _pt(x, y), _pt(x + w, y)),
        (
            "right",
            _merge_rect_side_stroke(rect_stroke, rect_stroke.right),
            _pt(x + w, y),
            _pt(x + w, y + h),
        ),
        (
            "bottom",
            _merge_rect_side_stroke(rect_stroke, rect_stroke.bottom),
            _pt(x, y + h),
            _pt(x + w, y + h),
        ),
        ("left", _merge_rect_side_stroke(rect_stroke, rect_stroke.left), _pt(x, y), _pt(x, y + h)),
    )

    companion_spids: list[str] = []
    for side_name, side_stroke, p1, p2 in edges:
        if side_stroke is None:
            continue
        if side_stroke.width is not None and float(side_stroke.width) <= 0:
            continue
        edge_spid = ctx.alloc_spid()
        edge_el = _build_connector_element(
            edge_spid,
            f"{elem.shape_name} ({side_name} border)",
            p1,
            p2,
            side_stroke,
            ctx,
        )
        sp_tree.append(edge_el)
        companion_spids.append(edge_spid)
    return tuple(companion_spids)


def _build_standard_shape(
    spid: str,
    elem: ShapeElement,
    ctx: SlideBuildContext,
    *,
    suppress_border: bool = False,
    prepend_scripture_title: bool = False,
) -> XmlElement:
    """Emit a preset ``p:sp`` shape (text box, rect, roundRect, ellipse, block arrow, etc.)."""
    preset = _resolve_preset_geometry(elem)
    fill_hex, fill_opacity = resolve_color(elem.fill, elem.fill_color, theme_colors=ctx.theme_map)

    effective_stroke: StrokeSpec | None = None
    if not suppress_border:
        if elem.line is not None:
            effective_stroke = elem.line
        elif elem.rect_stroke is not None and not _has_distinct_rect_sides(elem.rect_stroke):
            rs = elem.rect_stroke
            if rs.width is None or float(rs.width) > 0:
                effective_stroke = StrokeSpec(
                    width=rs.width,
                    color=rs.color,
                    color_value=rs.color_value,
                    dash=rs.dash,
                    linecap=rs.linecap,
                    linejoin=rs.linejoin,
                )

    is_textbox = elem.shape_type == "text_box" or (
        preset == "rect"
        and elem.shape_type in (None, "fragment")
        and fill_hex is None
        and effective_stroke is None
        and not suppress_border
        and bool(elem.text or elem.paragraphs or prepend_scripture_title)
    )

    sp = etree.Element(qn("p:sp"))
    nv = etree.SubElement(sp, qn("p:nvSpPr"))
    cnvpr = etree.SubElement(nv, qn("p:cNvPr"), id=spid, name=sanitize_xml_text(elem.shape_name))
    _attach_hyperlink(cnvpr, elem.hyperlink, ctx)
    cnvsppr = etree.SubElement(nv, qn("p:cNvSpPr"))
    if is_textbox:
        cnvsppr.set("txBox", "1")
    etree.SubElement(nv, qn("p:nvPr"))

    sp_pr = etree.SubElement(sp, qn("p:spPr"))
    sp_pr.append(_build_xfrm_from_box(elem.layout, ctx.metrics))

    prst_el = etree.SubElement(sp_pr, qn("a:prstGeom"), prst=preset)
    av_lst = etree.SubElement(prst_el, qn("a:avLst"))
    if preset == "roundRect" and elem.corner_radius is not None and float(elem.corner_radius) > 0:
        min_dim = 100.0
        if elem.layout is not None:
            min_dim = max(min(float(elem.layout.width), float(elem.layout.height)), 1.0)
        adj_val = round(min(float(elem.corner_radius) / min_dim, 0.5) * 100000.0)
        etree.SubElement(av_lst, qn("a:gd"), name="adj", fmla=f"val {adj_val}")

    # Always emit explicit fill so PowerPoint never applies theme accent defaults.
    if fill_hex is not None:
        sp_pr.append(build_solid_fill(fill_hex, fill_opacity))
    else:
        etree.SubElement(sp_pr, qn("a:noFill"))

    if effective_stroke is not None:
        ln = _build_ln_element(
            effective_stroke,
            ctx.metrics,
            ctx.theme_map,
            arrow_ends=elem.arrow_ends if preset not in BLOCK_ARROW_PRESETS else None,
        )
        if ln is not None:
            sp_pr.append(ln)
    else:
        ln_none = etree.SubElement(sp_pr, qn("a:ln"))
        etree.SubElement(ln_none, qn("a:noFill"))

    has_text_content = bool(elem.text or elem.paragraphs or prepend_scripture_title)
    if has_text_content or is_textbox:
        sp.append(
            build_txbody(
                elem,
                ctx.metrics,
                theme_colors=ctx.theme_map,
                prepend_scripture_title=prepend_scripture_title,
            )
        )

    return sp


def _is_heavy_straight_arrow(elem: ShapeElement) -> bool:
    """Return True for bold straight MBS Arrows rendered best as native block arrows."""
    if elem.shape_type != "arrow" or elem.line_endpoints is None or elem.arc_path is not None:
        return False
    if elem.preset_geometry in BLOCK_ARROW_PRESETS:
        return False
    if elem.arrow_ends is None or elem.arrow_ends.tail_end != "triangle":
        return False
    if elem.arrow_ends.head_end and elem.arrow_ends.head_end != "none":
        return False
    if elem.start_marker is not None or elem.end_marker is not None:
        return False
    if elem.line is None or elem.line.width is None or elem.line.dash:
        return False
    return float(elem.line.width) >= 8.0


def _build_heavy_block_arrow(
    spid: str,
    elem: ShapeElement,
    ctx: SlideBuildContext,
) -> XmlElement:
    """Emit a rotated native ``rightArrow`` matching Arrow.svelte shaft and head geometry."""
    assert elem.line_endpoints is not None
    assert elem.line is not None and elem.line.width is not None

    sx, sy = float(elem.line_endpoints.start.x), float(elem.line_endpoints.start.y)
    ex, ey = float(elem.line_endpoints.end.x), float(elem.line_endpoints.end.y)
    dx, dy = ex - sx, ey - sy
    length = max(math.hypot(dx, dy), 1.0)
    angle_deg = math.degrees(math.atan2(dy, dx)) % 360.0

    stroke_w = float(elem.line.width)
    head_size = (
        float(elem.arrow_ends.head_size)
        if (elem.arrow_ends is not None and elem.arrow_ends.head_size is not None)
        else 3.0
    )
    head_len = min(stroke_w * head_size, length * 0.85)
    head_full_w = max(stroke_w * head_size * 1.2, stroke_w * 1.5)

    ss = max(min(length, head_full_w), 1e-6)
    adj1 = max(5000, min(100000, round((stroke_w / head_full_w) * 100000.0)))
    max_adj2 = round((length / ss) * 100000.0)
    adj2 = max(0, min(max_adj2, round((head_len / ss) * 100000.0)))

    mx, my = (sx + ex) / 2.0, (sy + ey) / 2.0
    box_x = mx - length / 2.0
    box_y = my - head_full_w / 2.0

    fill_hex, fill_opacity = resolve_color(
        elem.line.color,
        elem.line.color_value,
        theme_colors=ctx.theme_map,
        default_hex="#000000",
    )

    sp = etree.Element(qn("p:sp"))
    nv = etree.SubElement(sp, qn("p:nvSpPr"))
    cnvpr = etree.SubElement(nv, qn("p:cNvPr"), id=spid, name=sanitize_xml_text(elem.shape_name))
    _attach_hyperlink(cnvpr, elem.hyperlink, ctx)
    etree.SubElement(nv, qn("p:cNvSpPr"))
    etree.SubElement(nv, qn("p:nvPr"))

    sp_pr = etree.SubElement(sp, qn("p:spPr"))
    sp_pr.append(
        _build_xfrm(
            ctx.metrics.x_emu(box_x),
            ctx.metrics.y_emu(box_y),
            ctx.metrics.w_emu(length),
            ctx.metrics.h_emu(head_full_w),
            rotation=angle_deg,
        )
    )
    prst = etree.SubElement(sp_pr, qn("a:prstGeom"), prst="rightArrow")
    av_lst = etree.SubElement(prst, qn("a:avLst"))
    etree.SubElement(av_lst, qn("a:gd"), name="adj1", fmla=f"val {adj1}")
    etree.SubElement(av_lst, qn("a:gd"), name="adj2", fmla=f"val {adj2}")

    if fill_hex is not None:
        sp_pr.append(build_solid_fill(fill_hex, fill_opacity))
    else:
        etree.SubElement(sp_pr, qn("a:noFill"))

    ln_none = etree.SubElement(sp_pr, qn("a:ln"))
    etree.SubElement(ln_none, qn("a:noFill"))
    return sp


def _resolve_pen_overlay_fill(
    elem: ShapeElement,
    ctx: SlideBuildContext,
) -> tuple[str | None, float | None]:
    """Resolve opaque backing fill for cumulative Pen overlays (None on photo backgrounds)."""
    elem_hex, elem_op = resolve_color(elem.fill, elem.fill_color, theme_colors=ctx.theme_map)
    if elem_hex is not None and (elem_op is None or elem_op >= 0.99):
        return elem_hex, None

    bg = ctx.slide.background
    if bg is not None and bg.image:
        return None, None
    if bg is not None:
        bg_hex, bg_op = resolve_color(bg.fill, bg.fill_color, theme_colors=ctx.theme_map)
        if bg_hex is not None and (bg_op is None or bg_op >= 0.99):
            return bg_hex, None

    lt1_hex, _ = resolve_color(
        ctx.theme_map.resolve("lt1"),
        None,
        theme_colors=ctx.theme_map,
        default_hex="#FFFFFF",
    )
    return lt1_hex, None


def _emit_stepped_pen_overlays(
    base_spid: str,
    elem: ShapeElement,
    ctx: SlideBuildContext,
    sp_tree: XmlElement,
    *,
    prepend_scripture_title: bool,
    base_is_animated: bool = False,
) -> None:
    """Emit cumulative full-state overlay shapes for stepped PenSpans and schedule handoffs."""
    groups = collect_stepped_pen_groups(elem)
    if not groups:
        return

    ov_fill_hex, ov_fill_op = _resolve_pen_overlay_fill(elem, ctx)
    prev_ov_spid: str | None = None

    for idx, grp in enumerate(groups, start=1):
        ov_spid = ctx.alloc_spid()
        ov_name = f"{elem.shape_name} Pen Overlay {idx}"
        sp = etree.Element(qn("p:sp"))
        nv = etree.SubElement(sp, qn("p:nvSpPr"))
        etree.SubElement(nv, qn("p:cNvPr"), id=ov_spid, name=sanitize_xml_text(ov_name))
        etree.SubElement(nv, qn("p:cNvSpPr"), txBox="1")
        etree.SubElement(nv, qn("p:nvPr"))

        sp_pr = etree.SubElement(sp, qn("p:spPr"))
        sp_pr.append(_build_xfrm_from_box(elem.layout, ctx.metrics))
        prst = etree.SubElement(sp_pr, qn("a:prstGeom"), prst="rect")
        etree.SubElement(prst, qn("a:avLst"))
        if ov_fill_hex is not None:
            sp_pr.append(build_solid_fill(ov_fill_hex, ov_fill_op))
        else:
            etree.SubElement(sp_pr, qn("a:noFill"))
        ln_none = etree.SubElement(sp_pr, qn("a:ln"))
        etree.SubElement(ln_none, qn("a:noFill"))

        sp.append(
            build_txbody(
                elem,
                ctx.metrics,
                theme_colors=ctx.theme_map,
                prepend_scripture_title=prepend_scripture_title,
                active_pens=grp.pens,
                transparent_non_active=False,
            )
        )
        sp_tree.append(sp)

        hide_spid: str | None = None
        if grp.hide_previous and prev_ov_spid is not None:
            hide_spid = prev_ov_spid
        elif idx == 1 and (ov_fill_hex is None or base_is_animated):
            hide_spid = base_spid

        ctx.overlay_events.append(
            ScheduledOverlayEvent(
                spid=ov_spid,
                step=grp.step,
                exit_step=grp.exit_step,
                hide_spid=hide_spid,
            )
        )
        prev_ov_spid = ov_spid


def _emit_shape_element(
    elem: ShapeElement,
    ctx: SlideBuildContext,
    sp_tree: XmlElement,
    *,
    is_animated: bool = False,
) -> None:
    """Dispatch a ShapeElement to the appropriate OOXML geometry builder and append to spTree."""
    spid = ctx.alloc_spid()
    preset = elem.preset_geometry
    is_block_arrow = preset in BLOCK_ARROW_PRESETS
    is_curved_block_arrow = preset in CURVED_BLOCK_ARROWS

    # 1. Heavy straight MBS <Arrow> (width >= 8, no markers/dash) -> native rotated rightArrow
    if _is_heavy_straight_arrow(elem):
        assert elem.line_endpoints is not None
        start = elem.line_endpoints.start
        end = elem.line_endpoints.end
        node = _build_heavy_block_arrow(spid, elem, ctx)
        sp_tree.append(node)
        ctx.register_binding(
            elem,
            spid,
            draw_direction=_direction_from_delta(
                float(end.x) - float(start.x), float(end.y) - float(start.y)
            ),
        )
        return

    # 2. Connectors / straight lines (not block arrows)
    if elem.line_endpoints is not None and not is_block_arrow and elem.arc_path is None:
        start = elem.line_endpoints.start
        end = elem.line_endpoints.end
        node = _build_connector_element(
            spid,
            elem.shape_name,
            start,
            end,
            elem.line,
            ctx,
            arrow_ends=elem.arrow_ends,
            start_marker=elem.start_marker,
            end_marker=elem.end_marker,
            hyperlink=elem.hyperlink,
        )
        sp_tree.append(node)
        ctx.register_binding(
            elem,
            spid,
            draw_direction=_direction_from_delta(
                float(end.x) - float(start.x), float(end.y) - float(start.y)
            ),
        )
        return

    # 2. Curved arcs (quadratic Bezier or elliptical large_arc), excluding curved block arrows
    if elem.arc_path is not None and not is_curved_block_arrow:
        node = _build_arc_shape(spid, elem, elem.arc_path, ctx)
        sp_tree.append(node)
        ctx.register_binding(
            elem,
            spid,
            draw_direction=_direction_from_delta(
                float(elem.arc_path.end.x) - float(elem.arc_path.start.x),
                float(elem.arc_path.end.y) - float(elem.arc_path.start.y),
            ),
        )
        return

    # 3. Freeform SVG paths
    if elem.svg_path:
        cmds = _parse_svg_path_commands(elem.svg_path)
        if cmds:
            closed = any(cmd == "Z" for cmd, _ in cmds)
            node = _build_cust_geom_shape(spid, elem, cmds, ctx, is_closed=closed)
            sp_tree.append(node)
            ctx.register_binding(elem, spid)
            return

    # 4. Polygons
    if elem.polygon_points:
        first_pt = (float(elem.polygon_points[0].x), float(elem.polygon_points[0].y))
        poly_cmds: list[_SvgCmd] = [("M", (first_pt,))]
        for pt in elem.polygon_points[1:]:
            poly_cmds.append(("L", ((float(pt.x), float(pt.y)),)))
        poly_cmds.append(("Z", ()))
        node = _build_cust_geom_shape(spid, elem, poly_cmds, ctx, is_closed=True)
        sp_tree.append(node)
        ctx.register_binding(elem, spid)
        return

    # 5. Standard preset shapes, text boxes, block arrows, and per-side RectStroke
    per_side = _has_distinct_rect_sides(elem.rect_stroke)
    prepend_title = should_prepend_scripture_title(elem, ctx.existing_slide_titles)
    node = _build_standard_shape(
        spid,
        elem,
        ctx,
        suppress_border=per_side,
        prepend_scripture_title=prepend_title,
    )
    sp_tree.append(node)

    companion_spids: tuple[str, ...] = ()
    if per_side and elem.rect_stroke is not None:
        companion_spids = _emit_rect_side_connectors(elem, elem.rect_stroke, ctx, sp_tree)

    ctx.register_binding(elem, spid, companion_spids=companion_spids)

    # 6. Synthesize stepped <Pen> overlays when applicable
    _emit_stepped_pen_overlays(
        spid,
        elem,
        ctx,
        sp_tree,
        prepend_scripture_title=prepend_title,
        base_is_animated=is_animated,
    )


def _emit_picture_element(
    elem: PictureElement,
    ctx: SlideBuildContext,
    sp_tree: XmlElement,
) -> None:
    """Emit a ``p:pic`` element or a clean placeholder frame + Diagnostic when media is missing."""
    spid = ctx.alloc_spid()
    fallback_name = elem.asset_ref.filename if elem.asset_ref is not None else None
    blob = ctx.lookup_media(elem.image, fallback_name)

    if blob is None:
        ctx.diagnostics.append(
            Diagnostic(
                code="MISSING_ASSET",
                severity="warning",
                slide_number=ctx.slide.slide_number,
                shape_name=elem.shape_name,
                shape_id=elem.shape_id,
                message=f"Missing media asset {elem.image!r} for picture {elem.shape_name!r}.",
            )
        )
        placeholder = ShapeElement(
            shape_id=elem.shape_id,
            shape_name=elem.shape_name,
            shape_type="rectangle",
            preset_geometry="rect",
            layout=elem.layout,
            text=f"[Missing image: {elem.image}]",
            fill="#E8E8E8",
            line=StrokeSpec(width=1, color="#969696", dash="dash"),
            hyperlink=elem.hyperlink,
        )
        sp_tree.append(_build_standard_shape(spid, placeholder, ctx))
        ctx.register_binding(elem, spid)
        return

    r_id = ctx.rels.add_image(blob.filename)
    pic = etree.Element(qn("p:pic"))
    nv = etree.SubElement(pic, qn("p:nvPicPr"))
    cnv_attrib = {"id": spid, "name": sanitize_xml_text(elem.shape_name)}
    if elem.description:
        cnv_attrib["descr"] = sanitize_xml_text(elem.description)
    cnvpr = etree.SubElement(nv, qn("p:cNvPr"), attrib=cnv_attrib)
    _attach_hyperlink(cnvpr, elem.hyperlink, ctx)
    cnv_pic_pr = etree.SubElement(nv, qn("p:cNvPicPr"))
    etree.SubElement(cnv_pic_pr, qn("a:picLocks"), noChangeAspect="1")
    etree.SubElement(nv, qn("p:nvPr"))

    blip_fill = etree.SubElement(pic, qn("p:blipFill"))
    etree.SubElement(blip_fill, qn("a:blip"), attrib={qn("r:embed"): r_id})
    stretch = etree.SubElement(blip_fill, qn("a:stretch"))
    etree.SubElement(stretch, qn("a:fillRect"))

    sp_pr = etree.SubElement(pic, qn("p:spPr"))
    sp_pr.append(_build_xfrm_from_box(elem.layout, ctx.metrics))
    prst = etree.SubElement(sp_pr, qn("a:prstGeom"), prst="rect")
    etree.SubElement(prst, qn("a:avLst"))
    if elem.line is not None:
        ln = _build_ln_element(elem.line, ctx.metrics, ctx.theme_map)
        if ln is not None:
            sp_pr.append(ln)

    sp_tree.append(pic)
    ctx.register_binding(elem, spid)


def _emit_table_element(
    elem: TableElement,
    ctx: SlideBuildContext,
    sp_tree: XmlElement,
) -> None:
    """Emit a ``p:graphicFrame`` containing an ECMA-376 ``a:tbl`` table grid."""
    data = elem.table
    cols = max(data.cols, max((len(row) for row in data.cells), default=0))
    rows = max(data.rows, len(data.cells))
    if cols <= 0 or rows <= 0:
        return

    spid = ctx.alloc_spid()
    layout = (
        elem.layout
        if elem.layout is not None
        else BoundingBox(x=0, y=0, width=400, height=200)
    )
    default_col_w = float(layout.width) / cols if float(layout.width) > 0 else 100.0
    default_row_h = float(layout.height) / rows if float(layout.height) > 0 else 40.0

    frame = etree.Element(qn("p:graphicFrame"))
    nv = etree.SubElement(frame, qn("p:nvGraphicFramePr"))
    etree.SubElement(nv, qn("p:cNvPr"), id=spid, name=sanitize_xml_text(elem.shape_name))
    cnv_gf = etree.SubElement(nv, qn("p:cNvGraphicFramePr"))
    etree.SubElement(cnv_gf, qn("a:graphicFrameLocks"), noGrp="1")
    etree.SubElement(nv, qn("p:nvPr"))

    frame.append(_build_xfrm_from_box(layout, ctx.metrics, tag="p:xfrm"))

    graphic = etree.SubElement(frame, qn("a:graphic"))
    graphic_data = etree.SubElement(graphic, qn("a:graphicData"), uri=TABLE_GRAPHIC_URI)
    tbl = etree.SubElement(graphic_data, qn("a:tbl"))
    etree.SubElement(tbl, qn("a:tblPr"), firstRow="0", bandRow="0")

    tbl_grid = etree.SubElement(tbl, qn("a:tblGrid"))
    for c_idx in range(cols):
        raw_w = data.col_widths[c_idx] if c_idx < len(data.col_widths) else None
        col_w = float(raw_w) if raw_w is not None and raw_w > 0 else default_col_w
        etree.SubElement(tbl_grid, qn("a:gridCol"), w=str(ctx.metrics.w_emu(col_w)))

    for r_idx in range(rows):
        raw_h = data.row_heights[r_idx] if r_idx < len(data.row_heights) else None
        row_h = float(raw_h) if raw_h is not None and raw_h > 0 else default_row_h
        tr = etree.SubElement(tbl, qn("a:tr"), h=str(ctx.metrics.h_emu(row_h)))
        row_cells = data.cells[r_idx] if r_idx < len(data.cells) else []

        for c_idx in range(cols):
            cell = row_cells[c_idx] if c_idx < len(row_cells) else TableCell()
            tc_attrib: dict[str, str] = {}
            if cell.col_span is not None and cell.col_span > 1:
                tc_attrib["gridSpan"] = str(cell.col_span)
            if cell.row_span is not None and cell.row_span > 1:
                tc_attrib["rowSpan"] = str(cell.row_span)
            if cell.h_merge:
                tc_attrib["hMerge"] = "1"
            if cell.v_merge:
                tc_attrib["vMerge"] = "1"

            tc = etree.SubElement(tr, qn("a:tc"), attrib=tc_attrib)
            tc.append(build_cell_txbody(cell, ctx.metrics, theme_colors=ctx.theme_map))

            tc_pr_attrib: dict[str, str] = {}
            if cell.font is not None and cell.font.v_align in _CELL_ANCHOR_TO_OOXML:
                tc_pr_attrib["anchor"] = _CELL_ANCHOR_TO_OOXML[cell.font.v_align]
            tc_pr = etree.SubElement(tc, qn("a:tcPr"), attrib=tc_pr_attrib)

            # ECMA-376 CT_TableCellProperties child order: lnL, lnR, lnT, lnB, solidFill
            if cell.borders is not None:
                for side_spec, tag in (
                    (cell.borders.left, "a:lnL"),
                    (cell.borders.right, "a:lnR"),
                    (cell.borders.top, "a:lnT"),
                    (cell.borders.bottom, "a:lnB"),
                ):
                    if side_spec is not None:
                        ln = _build_ln_element(side_spec, ctx.metrics, ctx.theme_map, tag=tag)
                        if ln is not None:
                            tc_pr.append(ln)

            fill_hex, fill_opacity = resolve_color(
                cell.fill, cell.fill_color, theme_colors=ctx.theme_map
            )
            if fill_hex is not None:
                tc_pr.append(build_solid_fill(fill_hex, fill_opacity))

    sp_tree.append(frame)
    ctx.register_binding(elem, spid)


def _emit_slide_element(
    elem: SlideElement,
    ctx: SlideBuildContext,
    sp_tree: XmlElement,
    *,
    is_animated: bool = False,
) -> None:
    """Emit any visual SlideElement (ShapeElement, PictureElement, or TableElement)."""
    if isinstance(elem, ShapeElement):
        _emit_shape_element(elem, ctx, sp_tree, is_animated=is_animated)
    elif isinstance(elem, PictureElement):
        _emit_picture_element(elem, ctx, sp_tree)
    elif isinstance(elem, TableElement):
        _emit_table_element(elem, ctx, sp_tree)


def _collect_existing_slide_titles(slide: SlideNode) -> set[str]:
    """Collect normalized standalone scripture title strings already present on the slide."""
    titles: set[str] = set()
    candidates: list[SlideElement] = [
        *(slide.background.elements if slide.background is not None else ()),
        *slide.static_content,
        *slide.animation_sequence,
    ]
    for el in candidates:
        if not isinstance(el, ShapeElement) or not el.text:
            continue
        if is_scripture_title(el.text):
            parsed, _ = parse_scripture_title(el.text)
            if parsed:
                titles.add(" ".join(parsed.split()).lower())
            titles.add(" ".join(el.text.split()).lower())
    return titles


def build_slide_xml(ctx: SlideBuildContext) -> tuple[XmlElement, SlideRelationshipBuilder]:
    """Build a complete ``p:sld`` XML tree and its relationship builder for one SlideNode."""
    ctx.existing_slide_titles = _collect_existing_slide_titles(ctx.slide)

    sld_attrib: dict[str, str] = {}
    if ctx.hidden:
        sld_attrib["show"] = "0"
    sld = etree.Element(
        qn("p:sld"),
        attrib=sld_attrib,
        nsmap={"a": A_NS, "r": R_NS, "p": P_NS},
    )

    c_sld = etree.SubElement(sld, qn("p:cSld"))

    bg_el = _build_slide_background(ctx.slide.background, ctx)
    if bg_el is not None:
        c_sld.append(bg_el)

    sp_tree = etree.SubElement(c_sld, qn("p:spTree"))
    nv_grp = etree.SubElement(sp_tree, qn("p:nvGrpSpPr"))
    etree.SubElement(nv_grp, qn("p:cNvPr"), id="1", name="")
    etree.SubElement(nv_grp, qn("p:cNvGrpSpPr"))
    etree.SubElement(nv_grp, qn("p:nvPr"))
    grp_sp_pr = etree.SubElement(sp_tree, qn("p:grpSpPr"))
    grp_xfrm = etree.SubElement(grp_sp_pr, qn("a:xfrm"))
    etree.SubElement(grp_xfrm, qn("a:off"), x="0", y="0")
    etree.SubElement(grp_xfrm, qn("a:ext"), cx="0", cy="0")
    etree.SubElement(grp_xfrm, qn("a:chOff"), x="0", y="0")
    etree.SubElement(grp_xfrm, qn("a:chExt"), cx="0", cy="0")

    # 1. Nested background elements sit at the bottom of p:spTree (lowest z-order).
    if ctx.slide.background is not None and ctx.slide.background.elements:
        bg_visuals = [
            (el.z_index if el.z_index is not None else 0, idx, el)
            for idx, el in enumerate(ctx.slide.background.elements)
            if not isinstance(el, ExitEvent)
        ]
        bg_visuals.sort(key=lambda item: (item[0], item[1]))
        for _, _, bg_el_item in bg_visuals:
            _emit_slide_element(bg_el_item, ctx, sp_tree)

    # 2. Regular slide elements (static + animated) sorted stably by (z_index or 0, original_order).
    visual_items: list[tuple[int, int, SlideElement, bool]] = []
    order_idx = 0
    for el in ctx.slide.static_content:
        visual_items.append((el.z_index if el.z_index is not None else 0, order_idx, el, False))
        order_idx += 1
    for el in ctx.slide.animation_sequence:
        if isinstance(el, ExitEvent):
            continue
        visual_items.append((el.z_index if el.z_index is not None else 0, order_idx, el, True))
        order_idx += 1

    visual_items.sort(key=lambda item: (item[0], item[1]))
    for _, _, item_el, item_is_animated in visual_items:
        _emit_slide_element(item_el, ctx, sp_tree, is_animated=item_is_animated)

    # 3. Color map override (mandatory before p:transition / p:timing in ECMA-376)
    clr_map_ovr = etree.SubElement(sld, qn("p:clrMapOvr"))
    etree.SubElement(clr_map_ovr, qn("a:masterClrMapping"))

    # 4. Optional slide-entry transition
    effective_transition = ctx.slide.transition or (
        ctx.slide.background.transition if ctx.slide.background is not None else None
    )
    trans_el = _build_slide_transition(effective_transition)
    if trans_el is not None:
        sld.append(trans_el)

    # 5. Optional p:timing mainSeq timeline
    timing_el = build_slide_timing(
        ctx.slide,
        bindings_by_elem_id=ctx.bindings_by_elem_id,
        spids_by_shape_id=ctx.spids_by_shape_id,
        spids_by_shape_name=ctx.spids_by_shape_name,
        overlay_events=ctx.overlay_events,
        canvas_width=ctx.metrics.canvas_width,
        canvas_height=ctx.metrics.canvas_height,
    )
    if timing_el is not None:
        sld.append(timing_el)

    return sld, ctx.rels


__all__ = [
    "REL_TYPE_HYPERLINK",
    "SlideBuildContext",
    "SlideRelationshipBuilder",
    "build_slide_xml",
]
