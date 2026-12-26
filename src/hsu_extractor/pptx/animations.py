"""Pure lxml PresentationML p:timing parser for click order, presets, exits, and motion paths."""

from __future__ import annotations

from collections.abc import Iterator
from dataclasses import dataclass, field
from typing import Literal

from hsu_extractor.domain.diagnostics import Diagnostic
from hsu_extractor.domain.document import TARGET_CANVAS_HEIGHT, TARGET_CANVAS_WIDTH
from hsu_extractor.domain.elements import ExitEvent
from hsu_extractor.domain.geometry import MotionPath, Number
from hsu_extractor.domain.styles import AnimationPreset, AnimationSpec, TimingMode
from hsu_extractor.pptx.archive import SlideXmlContext
from hsu_extractor.pptx.namespaces import (
    XmlElement,
    elem_find_child,
    find,
    findall,
    get_cnvpr,
    get_shape_id,
)

AnimationKind = Literal["entry", "exit"]
_Direction = Literal["up", "down", "left", "right"]

EMU_PER_PIXEL = 9525
DEFAULT_MOTION_DURATION_MS = 500

_TIMING_BY_NODE_TYPE: dict[str, TimingMode] = {
    "clickEffect": "click",
    "withEffect": "with",
    "afterEffect": "after",
}

_VISUAL_BEHAVIOR_TAGS: tuple[str, ...] = (
    "p:animEffect",
    "p:anim",
    "p:animScale",
    "p:animRot",
    "p:animClr",
)

# PowerPoint OOXML entrance presetSubtype encodes the origin edge (bitmask).
# Each origin edge maps to the direction of travel or reveal on the MBS canvas.
_ENTRANCE_DIRECTION_FOR_SUBTYPE: dict[str, _Direction] = {
    "1": "down",   # From top -> moves/wipes downward
    "2": "left",   # From right -> moves/wipes leftward
    "3": "down",   # From top-right
    "4": "up",     # From bottom -> moves/wipes upward
    "6": "up",     # From bottom-right
    "8": "right",  # From left -> moves/wipes rightward
    "9": "down",   # From top-left
    "12": "up",    # From bottom-left
}

_FLY_PRESET_BY_DIR: dict[_Direction, AnimationPreset] = {
    "up": "fly-up",
    "down": "fly-down",
    "left": "fly-left",
    "right": "fly-right",
}

_WIPE_PRESET_BY_DIR: dict[_Direction, AnimationPreset] = {
    "up": "wipe-up",
    "down": "wipe-down",
    "left": "wipe-left",
    "right": "wipe-right",
}

# PowerPoint SMIL filter names encode the starting edge (e.g. wipe(left) sweeps left-to-right).
_FILTER_TO_PRESET: dict[str, AnimationPreset] = {
    "wipe(up)": "wipe-down",
    "wipe(down)": "wipe-up",
    "wipe(left)": "wipe-right",
    "wipe(right)": "wipe-left",
    "slide(fromtop)": "fly-down",
    "slide(frombottom)": "fly-up",
    "slide(fromleft)": "fly-right",
    "slide(fromright)": "fly-left",
    "fade": "fade",
    "dissolve": "fade",
}

# Static entrance presetID -> MBS AnimationPreset lookup for non-directional effects.
_ENTRANCE_STATIC_PRESETS: dict[str, AnimationPreset] = {
    "1": "none",       # Appear (instant visibility toggle)
    "3": "wipe",       # Blinds
    "4": "scale",      # Box
    "5": "fade",       # Checkerboard
    "6": "scale",      # Circle
    "8": "scale",      # Diamond
    "9": "fade",       # Dissolve In
    "10": "fade",      # Fade
    "11": "fade",      # Flash Once
    "13": "scale",     # Plus
    "14": "wipe",      # Random Bars
    "16": "wipe",      # Split
    "17": "scale",     # Stretch
    "18": "wipe",      # Strips
    "19": "scale",     # Swivel
    "20": "wipe",      # Wedge
    "21": "fade",      # Wheel
    "23": "scale",     # Zoom
    "26": "fly-right", # Bounce (slides rightward into place)
    "29": "fly-right", # Ease In / Glide right
    "30": "fade",      # Spinner / Spiral
    "37": "fly-up",    # Rise Up
    "40": "fly-right", # Float / Glide right
    "42": "fly-up",    # Float Up / Ascend
    "47": "fly-down",  # Float Down / Descend
    "53": "scale",     # Basic Zoom / Grow & Turn
    "54": "scale",     # Expand / Compress
    "55": "scale",     # Grow & Turn
    "58": "scale",     # Center Revolve
}

# PowerPoint exit presetSubtype -> MBS exit animation direction.
_EXIT_DIRECTION_FOR_SUBTYPE: dict[str, _Direction] = {
    "1": "down",
    "2": "right",
    "3": "right",
    "4": "up",
    "8": "left",
    "10": "down",
    "12": "up",
}

_CURVE_PATH_COMMANDS: frozenset[str] = frozenset({"C", "Q", "A", "S", "T"})


@dataclass(frozen=True)
class RawMotionPath:
    """Raw OOXML p:animMotion payload prior to 960x540 canvas delta scaling."""

    path: str
    duration: int = DEFAULT_MOTION_DURATION_MS
    path_edit_mode: str = "relative"
    easing: str | None = None


@dataclass
class AnimationEntry:
    """Single parsed animation event in mainSeq presentation order."""

    sequence: int
    shape_id: str
    kind: AnimationKind
    timing: TimingMode
    delay: int = 0
    preset_class: str | None = None
    entrance_effect: AnimationPreset | None = None
    entrance_preset_id: str | None = None
    entrance_preset_subtype: str | None = None
    duration: int | None = None
    easing: str | None = None
    exit_effect: AnimationPreset | None = None
    exit_preset_id: str | None = None
    exit_preset_subtype: str | None = None
    motion_path: MotionPath | None = None
    is_group: bool = False
    child_shape_ids: tuple[str, ...] = ()

    def to_animation_spec(
        self,
        *,
        sequence: int | None = None,
        step: Number | None = None,
    ) -> AnimationSpec:
        """Convert this entry into a domain AnimationSpec model."""
        return AnimationSpec(
            sequence=self.sequence if sequence is None else sequence,
            step=step,
            timing=self.timing,
            delay=self.delay,
            entrance_effect=self.entrance_effect,
            entrance_preset_id=self.entrance_preset_id,
            entrance_preset_subtype=self.entrance_preset_subtype,
            duration=self.duration,
            easing=self.easing,
            exit_effect=self.exit_effect,
            exit_preset_id=self.exit_preset_id,
            exit_preset_subtype=self.exit_preset_subtype,
            motion_path=self.motion_path,
        )

    def to_exit_event(
        self,
        *,
        shape_name: str,
        sequence: int | None = None,
    ) -> ExitEvent:
        """Convert an exit entry into a domain ExitEvent model."""
        return ExitEvent(
            shape_id=self.shape_id,
            shape_name=shape_name,
            sequence=self.sequence if sequence is None else sequence,
            timing=self.timing,
            delay=self.delay,
            exit_effect=self.exit_effect or "fade",
            exit_preset_id=self.exit_preset_id,
            exit_preset_subtype=self.exit_preset_subtype,
        )


@dataclass
class SlideAnimationPlan:
    """Structured animation sequence, animated target set, group map, and diagnostics."""

    entries: list[AnimationEntry] = field(default_factory=list)
    animated_shape_ids: set[str] = field(default_factory=set)
    group_children: dict[str, list[str]] = field(default_factory=dict)
    diagnostics: list[Diagnostic] = field(default_factory=list)

    def is_animated(self, shape_id: str) -> bool:
        """Return True if a shape ID is targeted directly or via an animated group."""
        return shape_id in self.animated_shape_ids

    def get_group_children(self, group_id: str) -> list[str] | None:
        """Return the ordered direct child shape IDs for a group ID, or None."""
        return self.group_children.get(group_id)

    def iter_expanded_entries(self) -> Iterator[tuple[AnimationEntry, str, str | None]]:
        """Yield (entry, target_shape_id, group_id) tuples expanding animated groups."""
        for entry in self.entries:
            if entry.kind == "entry" and entry.child_shape_ids:
                for child_id in entry.child_shape_ids:
                    yield entry, child_id, entry.shape_id
            else:
                yield entry, entry.shape_id, None


def _parse_non_negative_int(value: str | None) -> int | None:
    """Parse a non-negative integer attribute string, ignoring 'indefinite' and invalid values."""
    if not value or value == "indefinite":
        return None
    try:
        parsed = int(value)
    except ValueError:
        return None
    return parsed if parsed >= 0 else None


def resolve_easing(accel: str | None, decel: str | None) -> str | None:
    """Map OOXML cTn accel/decel percentages (0..100000) to a CSS timing function."""
    accel_val = _parse_non_negative_int(accel) or 0
    decel_val = _parse_non_negative_int(decel) or 0
    if accel_val > 0 and decel_val > 0:
        return "ease-in-out"
    if accel_val > 0:
        return "ease-in"
    if decel_val > 0:
        return "ease-out"
    return None


def map_entrance_preset(
    preset_id: str | None,
    preset_subtype: str | None = None,
    *,
    anim_effect_filter: str | None = None,
    has_scale_behavior: bool = False,
) -> AnimationPreset:
    """Map PowerPoint entrance presetID/presetSubtype and filter metadata to AnimationPreset."""
    if preset_id:
        if preset_id in ("2", "7"):
            direction = _ENTRANCE_DIRECTION_FOR_SUBTYPE.get(preset_subtype or "", "up")
            return _FLY_PRESET_BY_DIR[direction]
        if preset_id == "22":
            direction = _ENTRANCE_DIRECTION_FOR_SUBTYPE.get(preset_subtype or "")
            if direction is not None:
                return _WIPE_PRESET_BY_DIR[direction]
            return "wipe"
        if preset_id == "12":
            direction = _ENTRANCE_DIRECTION_FOR_SUBTYPE.get(preset_subtype or "", "up")
            return _WIPE_PRESET_BY_DIR[direction]
        static_match = _ENTRANCE_STATIC_PRESETS.get(preset_id)
        if static_match is not None:
            return static_match

    if anim_effect_filter:
        normalized_filter = anim_effect_filter.strip().lower()
        exact = _FILTER_TO_PRESET.get(normalized_filter)
        if exact is not None:
            return exact
        if normalized_filter.startswith("wipe"):
            return "wipe"

    if has_scale_behavior:
        return "scale"

    return "fade"


def map_exit_preset(
    preset_id: str | None,
    preset_subtype: str | None = None,
) -> tuple[AnimationPreset, bool]:
    """Map a PowerPoint exit presetID/presetSubtype to (AnimationPreset, is_known)."""
    if not preset_id:
        return "fade", True
    direction = _EXIT_DIRECTION_FOR_SUBTYPE.get(preset_subtype or "", "up")
    if preset_id in ("1", "10", "30"):
        return "fade", True
    if preset_id == "2":
        return _FLY_PRESET_BY_DIR[direction], True
    if preset_id == "12":
        return _WIPE_PRESET_BY_DIR[direction], True
    if preset_id == "6":
        return "scale", True
    return "fade", False


def build_group_children_map(slide_root: XmlElement) -> dict[str, list[str]]:
    """Build a mapping from p:grpSp ID to ordered direct child p:sp and p:cxnSp IDs."""
    group_map: dict[str, list[str]] = {}
    for grp in findall(slide_root, ".//p:grpSp"):
        group_id = get_shape_id(grp)
        if not group_id:
            continue
        child_ids: list[str] = []
        for sp in findall(grp, "./p:sp"):
            child_id = get_shape_id(sp)
            if child_id:
                child_ids.append(child_id)
        for cxn in findall(grp, "./p:cxnSp"):
            child_id = get_shape_id(cxn)
            if child_id:
                child_ids.append(child_id)
        if child_ids:
            group_map[group_id] = child_ids
    return group_map


def get_group_child_ids(slide_root: XmlElement, group_id: str) -> list[str] | None:
    """Return ordered direct child p:sp and p:cxnSp IDs for a given group ID, or None."""
    return build_group_children_map(slide_root).get(str(group_id))


def _build_shape_name_map(slide_root: XmlElement) -> dict[str, str]:
    """Index p:cNvPr id -> name across all shapes, groups, pictures, and graphic frames."""
    names: dict[str, str] = {}
    for tag in ("p:sp", "p:cxnSp", "p:pic", "p:grpSp", "p:graphicFrame"):
        for elem in findall(slide_root, f".//{tag}"):
            cnv = get_cnvpr(elem)
            if cnv is None:
                continue
            spid = cnv.get("id")
            if spid:
                names[spid] = cnv.get("name") or ""
    return names


def parse_motion_path_delta(path_str: str) -> tuple[float, float, int, bool] | None:
    """Parse a PPTX motion path string into (norm_dx, norm_dy, point_count, has_curves).

    Coordinates are in slide-normalized units (0..1 of slide width/height), computed as
    last_point - first_point. Returns None when fewer than 2 points can be parsed.
    """
    if not path_str:
        return None
    tokens = path_str.replace(",", " ").split()
    points: list[tuple[float, float]] = []
    has_curves = False
    idx = 0
    count = len(tokens)
    while idx < count:
        tok = tokens[idx]
        if tok.isalpha():
            cmd = tok.upper()
            idx += 1
            if cmd in ("Z", "E"):
                continue
            if cmd in _CURVE_PATH_COMMANDS:
                has_curves = True
            while idx + 1 < count and not tokens[idx].isalpha():
                try:
                    x = float(tokens[idx])
                    y = float(tokens[idx + 1])
                except ValueError:
                    idx += 1
                    break
                points.append((x, y))
                idx += 2
        else:
            try:
                x = float(tokens[idx])
                y = float(tokens[idx + 1])
            except (ValueError, IndexError):
                idx += 1
                continue
            points.append((x, y))
            idx += 2

    if len(points) < 2:
        return None
    first = points[0]
    last = points[-1]
    return last[0] - first[0], last[1] - first[1], len(points), has_curves


def scale_motion_path_delta(
    norm_dx: float,
    norm_dy: float,
    *,
    slide_width_emu: int | None = None,
    slide_height_emu: int | None = None,
    canvas_width: int = TARGET_CANVAS_WIDTH,
    canvas_height: int = TARGET_CANVAS_HEIGHT,
) -> tuple[int, int]:
    """Scale slide-normalized (0..1) motion deltas to target 960x540 canvas pixels."""
    if slide_width_emu and slide_height_emu and slide_width_emu > 0 and slide_height_emu > 0:
        slide_width_px = round(slide_width_emu / EMU_PER_PIXEL)
        slide_height_px = round(slide_height_emu / EMU_PER_PIXEL)
        if slide_width_px > 0 and slide_height_px > 0:
            scale = min(canvas_width / slide_width_px, canvas_height / slide_height_px)
            return (
                round(norm_dx * slide_width_px * scale),
                round(norm_dy * slide_height_px * scale),
            )
    return round(norm_dx * canvas_width), round(norm_dy * canvas_height)


def _extract_raw_motion_path(ctn: XmlElement) -> RawMotionPath | None:
    """Extract raw p:animMotion path, duration, edit mode, and easing from a cTn subtree."""
    anim_motion = find(ctn, ".//p:animMotion")
    if anim_motion is None:
        return None
    path = anim_motion.get("path", "")
    if not path:
        return None
    edit_mode = anim_motion.get("pathEditMode") or "relative"
    inner_ctn = find(anim_motion, ".//p:cBhvr/p:cTn")

    duration = DEFAULT_MOTION_DURATION_MS
    for candidate in (inner_ctn, ctn):
        if candidate is None:
            continue
        parsed_dur = _parse_non_negative_int(candidate.get("dur"))
        if parsed_dur is not None:
            duration = parsed_dur
            break

    easing: str | None = None
    for candidate in (inner_ctn, ctn):
        if candidate is None:
            continue
        easing = resolve_easing(candidate.get("accel"), candidate.get("decel"))
        if easing is not None:
            break

    return RawMotionPath(
        path=path,
        duration=duration,
        path_edit_mode=edit_mode,
        easing=easing,
    )


def _build_motion_path(
    raw: RawMotionPath,
    *,
    spid: str,
    shape_name: str | None,
    slide_number: int | None,
    slide_width_emu: int | None,
    slide_height_emu: int | None,
    canvas_width: int,
    canvas_height: int,
    diagnostics: list[Diagnostic],
) -> MotionPath | None:
    """Parse and scale a RawMotionPath into a domain MotionPath, emitting diagnostics."""
    parsed = parse_motion_path_delta(raw.path)
    if parsed is None:
        diagnostics.append(
            Diagnostic(
                code="MOTION_PATH_UNPARSEABLE",
                severity="warning",
                slide_number=slide_number,
                shape_id=spid,
                shape_name=shape_name,
                message=f"Could not parse motion path string {raw.path!r}",
            )
        )
        return None

    norm_dx, norm_dy, point_count, has_curves = parsed

    if raw.path_edit_mode != "relative":
        diagnostics.append(
            Diagnostic(
                code="MOTION_PATH_EDIT_MODE",
                severity="warning",
                slide_number=slide_number,
                shape_id=spid,
                shape_name=shape_name,
                message=(
                    f"Motion path uses pathEditMode={raw.path_edit_mode!r}; "
                    "treating delta as endpoint difference"
                ),
            )
        )

    if has_curves or point_count > 2:
        diagnostics.append(
            Diagnostic(
                code="MOTION_PATH_APPROXIMATED",
                severity="warning",
                slide_number=slide_number,
                shape_id=spid,
                shape_name=shape_name,
                message=(
                    f"Non-linear or multi-segment motion path ({point_count} points"
                    f"{', curved' if has_curves else ''}); "
                    "using straight-line endpoint approximation"
                ),
            )
        )

    dx, dy = scale_motion_path_delta(
        norm_dx,
        norm_dy,
        slide_width_emu=slide_width_emu,
        slide_height_emu=slide_height_emu,
        canvas_width=canvas_width,
        canvas_height=canvas_height,
    )
    return MotionPath(
        dx=dx,
        dy=dy,
        duration=raw.duration,
        easing=raw.easing,
        path_edit_mode=raw.path_edit_mode,
    )


def _extract_entrance_duration_and_easing(ctn: XmlElement) -> tuple[int | None, str | None]:
    """Extract effective visual duration (ms) and CSS easing from an entrance cTn subtree."""
    visual_durations: list[int] = []
    easing: str | None = None

    for tag in _VISUAL_BEHAVIOR_TAGS:
        for behavior in findall(ctn, f".//{tag}"):
            inner_ctn = find(behavior, "p:cBhvr/p:cTn")
            if inner_ctn is None:
                continue
            parsed_dur = _parse_non_negative_int(inner_ctn.get("dur"))
            if parsed_dur is not None:
                visual_durations.append(parsed_dur)
            if easing is None:
                easing = resolve_easing(inner_ctn.get("accel"), inner_ctn.get("decel"))

    if visual_durations:
        return max(visual_durations), easing

    outer_dur = _parse_non_negative_int(ctn.get("dur"))
    if easing is None:
        easing = resolve_easing(ctn.get("accel"), ctn.get("decel"))
    return outer_dur, easing


def _extract_local_delay(ctn: XmlElement) -> int:
    """Read the numeric start condition delay (in ms) from a cTn's direct p:stCondLst."""
    st_cond_lst = elem_find_child(ctn, "p:stCondLst")
    if st_cond_lst is None:
        return 0
    cond = elem_find_child(st_cond_lst, "p:cond")
    if cond is None:
        return 0
    return _parse_non_negative_int(cond.get("delay")) or 0


def _walk_animation_group(
    group_elem: XmlElement,
    *,
    entries: list[AnimationEntry],
    seen_shapes: set[tuple[str, AnimationKind]],
    parent_delay: int,
    group_children: dict[str, list[str]],
    shape_names: dict[str, str],
    slide_number: int | None,
    slide_width_emu: int | None,
    slide_height_emu: int | None,
    canvas_width: int,
    canvas_height: int,
    diagnostics: list[Diagnostic],
) -> None:
    """Recursively traverse a p:par timing container and populate AnimationEntry records."""
    ctn = elem_find_child(group_elem, "p:cTn")
    if ctn is None:
        return

    node_type = ctn.get("nodeType", "")
    preset_class = ctn.get("presetClass", "")
    preset_id = ctn.get("presetID", "")
    preset_subtype = ctn.get("presetSubtype", "")
    local_delay = _extract_local_delay(ctn)

    timing = _TIMING_BY_NODE_TYPE.get(node_type)
    kind: AnimationKind = "exit" if preset_class == "exit" else "entry"

    if timing is not None:
        for sp_tgt in findall(ctn, ".//p:spTgt"):
            spid = sp_tgt.get("spid")
            if not spid:
                continue

            shape_name = shape_names.get(spid) or None
            raw_motion = _extract_raw_motion_path(ctn) if kind == "entry" else None
            dedup_key: tuple[str, AnimationKind] = (spid, kind)

            if dedup_key not in seen_shapes:
                seen_shapes.add(dedup_key)
                total_delay = parent_delay + local_delay
                motion_path = (
                    _build_motion_path(
                        raw_motion,
                        spid=spid,
                        shape_name=shape_name,
                        slide_number=slide_number,
                        slide_width_emu=slide_width_emu,
                        slide_height_emu=slide_height_emu,
                        canvas_width=canvas_width,
                        canvas_height=canvas_height,
                        diagnostics=diagnostics,
                    )
                    if raw_motion is not None
                    else None
                )

                entrance_effect: AnimationPreset | None = None
                entrance_preset_id: str | None = None
                entrance_preset_subtype: str | None = None
                duration: int | None = None
                easing: str | None = None
                exit_effect: AnimationPreset | None = None
                exit_preset_id: str | None = None
                exit_preset_subtype: str | None = None

                if kind == "exit":
                    mapped_exit, is_known = map_exit_preset(
                        preset_id or None,
                        preset_subtype or None,
                    )
                    exit_effect = mapped_exit
                    exit_preset_id = preset_id or None
                    exit_preset_subtype = preset_subtype or None
                    if not is_known:
                        diagnostics.append(
                            Diagnostic(
                                code="UNKNOWN_EXIT_PRESET",
                                severity="info",
                                slide_number=slide_number,
                                shape_id=spid,
                                shape_name=shape_name,
                                message=(
                                    f"Unknown exit presetID={preset_id!r} "
                                    f"presetSubtype={preset_subtype!r}; falling back to 'fade'"
                                ),
                            )
                        )
                elif preset_class == "entr":
                    anim_effect_elem = find(ctn, ".//p:animEffect")
                    anim_filter = (
                        anim_effect_elem.get("filter") if anim_effect_elem is not None else None
                    )
                    has_scale = find(ctn, ".//p:animScale") is not None
                    entrance_effect = map_entrance_preset(
                        preset_id or None,
                        preset_subtype or None,
                        anim_effect_filter=anim_filter,
                        has_scale_behavior=has_scale,
                    )
                    entrance_preset_id = preset_id or None
                    entrance_preset_subtype = preset_subtype or None
                    duration, easing = _extract_entrance_duration_and_easing(ctn)

                children = group_children.get(spid) if kind == "entry" else None
                entries.append(
                    AnimationEntry(
                        sequence=len(entries) + 1,
                        shape_id=spid,
                        kind=kind,
                        timing=timing,
                        delay=total_delay,
                        preset_class=preset_class or None,
                        entrance_effect=entrance_effect,
                        entrance_preset_id=entrance_preset_id,
                        entrance_preset_subtype=entrance_preset_subtype,
                        duration=duration,
                        easing=easing,
                        exit_effect=exit_effect,
                        exit_preset_id=exit_preset_id,
                        exit_preset_subtype=exit_preset_subtype,
                        motion_path=motion_path,
                        is_group=bool(children),
                        child_shape_ids=tuple(children) if children else (),
                    )
                )
            elif raw_motion is not None and kind == "entry":
                # Attach sibling p:animMotion onto the shape's existing entry when absent.
                for existing in entries:
                    if existing.shape_id == spid and existing.kind == "entry":
                        if existing.motion_path is None:
                            existing.motion_path = _build_motion_path(
                                raw_motion,
                                spid=spid,
                                shape_name=shape_name,
                                slide_number=slide_number,
                                slide_width_emu=slide_width_emu,
                                slide_height_emu=slide_height_emu,
                                canvas_width=canvas_width,
                                canvas_height=canvas_height,
                                diagnostics=diagnostics,
                            )
                        else:
                            diagnostics.append(
                                Diagnostic(
                                    code="MULTIPLE_MOTION_PATHS",
                                    severity="info",
                                    slide_number=slide_number,
                                    shape_id=spid,
                                    shape_name=shape_name,
                                    message=(
                                        "Shape has multiple motion paths; "
                                        "retaining the first motion path delta"
                                    ),
                                )
                            )
                        break
            break  # One target shape per animation effect node

    accumulated_delay = parent_delay + local_delay if node_type == "afterGroup" else parent_delay

    child_list = elem_find_child(ctn, "p:childTnLst")
    if child_list is not None:
        for child_par in findall(child_list, "p:par"):
            _walk_animation_group(
                child_par,
                entries=entries,
                seen_shapes=seen_shapes,
                parent_delay=accumulated_delay,
                group_children=group_children,
                shape_names=shape_names,
                slide_number=slide_number,
                slide_width_emu=slide_width_emu,
                slide_height_emu=slide_height_emu,
                canvas_width=canvas_width,
                canvas_height=canvas_height,
                diagnostics=diagnostics,
            )


def parse_slide_animations(
    slide_root: XmlElement,
    *,
    slide_number: int | None = None,
    slide_width_emu: int | None = None,
    slide_height_emu: int | None = None,
    canvas_width: int = TARGET_CANVAS_WIDTH,
    canvas_height: int = TARGET_CANVAS_HEIGHT,
) -> SlideAnimationPlan:
    """Parse p:timing mainSeq animations, group children, exits, and motion paths from slide XML."""
    group_children = build_group_children_map(slide_root)
    shape_names = _build_shape_name_map(slide_root)
    entries: list[AnimationEntry] = []
    seen_shapes: set[tuple[str, AnimationKind]] = set()
    diagnostics: list[Diagnostic] = []

    main_seq = find(slide_root, './/p:cTn[@nodeType="mainSeq"]')
    if main_seq is not None:
        child_list = elem_find_child(main_seq, "p:childTnLst")
        if child_list is not None:
            for click_group in findall(child_list, "p:par"):
                _walk_animation_group(
                    click_group,
                    entries=entries,
                    seen_shapes=seen_shapes,
                    parent_delay=0,
                    group_children=group_children,
                    shape_names=shape_names,
                    slide_number=slide_number,
                    slide_width_emu=slide_width_emu,
                    slide_height_emu=slide_height_emu,
                    canvas_width=canvas_width,
                    canvas_height=canvas_height,
                    diagnostics=diagnostics,
                )

    animated_shape_ids: set[str] = set()
    for entry in entries:
        animated_shape_ids.add(entry.shape_id)
        if entry.shape_id in group_children:
            animated_shape_ids.update(group_children[entry.shape_id])

    return SlideAnimationPlan(
        entries=entries,
        animated_shape_ids=animated_shape_ids,
        group_children=group_children,
        diagnostics=diagnostics,
    )


def extract_slide_animations(
    slide_ctx: SlideXmlContext,
    *,
    slide_width_emu: int | None = None,
    slide_height_emu: int | None = None,
    canvas_width: int = TARGET_CANVAS_WIDTH,
    canvas_height: int = TARGET_CANVAS_HEIGHT,
) -> SlideAnimationPlan:
    """Convenience wrapper extracting SlideAnimationPlan from a SlideXmlContext."""
    return parse_slide_animations(
        slide_ctx.root,
        slide_number=slide_ctx.slide_number,
        slide_width_emu=slide_width_emu,
        slide_height_emu=slide_height_emu,
        canvas_width=canvas_width,
        canvas_height=canvas_height,
    )


__all__ = [
    "AnimationEntry",
    "AnimationKind",
    "DEFAULT_MOTION_DURATION_MS",
    "EMU_PER_PIXEL",
    "RawMotionPath",
    "SlideAnimationPlan",
    "build_group_children_map",
    "extract_slide_animations",
    "get_group_child_ids",
    "map_entrance_preset",
    "map_exit_preset",
    "parse_motion_path_delta",
    "parse_slide_animations",
    "resolve_easing",
    "scale_motion_path_delta",
]
