"""Pure lxml PresentationML p:timing mainSeq builder for entrances, exits, paths, and keyframes."""

from __future__ import annotations

import math
from collections.abc import Mapping, Sequence
from dataclasses import dataclass
from typing import Literal

from lxml import etree

from hsu_extractor.domain.document import (
    TARGET_CANVAS_HEIGHT,
    TARGET_CANVAS_WIDTH,
    SlideNode,
)
from hsu_extractor.domain.elements import ExitEvent, PictureElement, ShapeElement, TableElement
from hsu_extractor.domain.geometry import MotionPath
from hsu_extractor.domain.styles import AnimationPreset, TimingMode
from hsu_extractor.pptx.namespaces import XmlElement, qn

DEFAULT_EFFECT_DURATION_MS = 500
DEFAULT_MOTION_DURATION_MS = 500

_EventKind = Literal["entr", "exit", "path"]
_BehaviorKind = Literal["appear", "animEffect", "anim", "animScale"]

# Inverse mapping of pptx/animations.py map_entrance_preset() -> (id, subtype, kind, filter).
_ENTRANCE_PRESET_MAP: dict[AnimationPreset, tuple[str, str, _BehaviorKind, str | None]] = {
    "none": ("1", "0", "appear", None),
    "fade": ("10", "0", "animEffect", "fade"),
    "fly-down": ("2", "1", "anim", None),
    "fly-left": ("2", "2", "anim", None),
    "fly-up": ("2", "4", "anim", None),
    "fly-right": ("2", "8", "anim", None),
    "wipe": ("22", "0", "animEffect", "wipe(down)"),
    "wipe-down": ("22", "1", "animEffect", "wipe(up)"),
    "wipe-left": ("22", "2", "animEffect", "wipe(right)"),
    "wipe-up": ("22", "4", "animEffect", "wipe(down)"),
    "wipe-right": ("22", "8", "animEffect", "wipe(left)"),
    "scale": ("23", "16", "animScale", None),
    "draw": ("22", "8", "animEffect", "wipe(left)"),
}

# Inverse mapping of pptx/animations.py map_exit_preset() -> (id, subtype, kind, filter).
_EXIT_PRESET_MAP: dict[AnimationPreset, tuple[str, str, _BehaviorKind, str | None]] = {
    "none": ("1", "0", "appear", None),
    "fade": ("10", "0", "animEffect", "fade"),
    "draw": ("10", "0", "animEffect", "fade"),
    "fly-down": ("2", "1", "anim", None),
    "fly-right": ("2", "2", "anim", None),
    "fly-up": ("2", "4", "anim", None),
    "fly-left": ("2", "8", "anim", None),
    "wipe": ("12", "1", "animEffect", "wipe(up)"),
    "wipe-down": ("12", "1", "animEffect", "wipe(up)"),
    "wipe-right": ("12", "2", "animEffect", "wipe(left)"),
    "wipe-up": ("12", "4", "animEffect", "wipe(down)"),
    "wipe-left": ("12", "8", "animEffect", "wipe(right)"),
    "scale": ("6", "16", "animScale", None),
}

_DRAW_DIRECTION_TO_WIPE: dict[str, AnimationPreset] = {
    "up": "wipe-up",
    "down": "wipe-down",
    "left": "wipe-left",
    "right": "wipe-right",
}

_TIMING_TO_NODE_TYPE: dict[TimingMode, str] = {
    "click": "clickEffect",
    "with": "withEffect",
    "after": "afterEffect",
}


@dataclass(frozen=True)
class ShapeAnimationBinding:
    """Assigned OOXML spid(s) and draw direction hint for one emitted slide element."""

    primary_spid: str
    companion_spids: tuple[str, ...] = ()
    draw_direction: str | None = None

    @property
    def all_spids(self) -> tuple[str, ...]:
        """Return the primary spid followed by any companion spids (e.g. per-side borders)."""
        return (self.primary_spid, *self.companion_spids)


@dataclass(frozen=True)
class ScheduledOverlayEvent:
    """Step-triggered animation registration for a cumulative stepped Pen overlay shape."""

    spid: str
    step: float
    exit_step: float | None = None
    hide_spid: str | None = None
    effect: AnimationPreset = "none"
    duration: int = DEFAULT_EFFECT_DURATION_MS


@dataclass(frozen=True)
class _TimelineAction:
    """Normalized animation event ready for click-group partitioning and XML emission."""

    spids: tuple[str, ...]
    kind: _EventKind
    timing: TimingMode
    delay: int = 0
    effect: AnimationPreset = "fade"
    preset_id: str | None = None
    preset_subtype: str | None = None
    duration: int | None = None
    easing: str | None = None
    motion_path: MotionPath | None = None
    draw_direction: str | None = None
    step: float | None = None
    order: int = 0


class _CtnIdCounter:
    """Monotonic positive integer generator for OOXML ``p:cTn@id`` attributes."""

    def __init__(self, start: int = 1) -> None:
        self._value = start

    def next(self) -> str:
        """Return the next sequential cTn id as a decimal string."""
        current = self._value
        self._value += 1
        return str(current)


def _apply_easing_attrs(ctn: XmlElement, easing: str | None) -> None:
    """Write ``accel`` and/or ``decel`` attributes matching a CSS easing keyword."""
    if not easing:
        return
    lower = easing.strip().lower()
    if "ease-in-out" in lower:
        ctn.set("accel", "50000")
        ctn.set("decel", "50000")
    elif "ease-in" in lower:
        ctn.set("accel", "100000")
    elif "ease-out" in lower:
        ctn.set("decel", "100000")


def _resolve_entrance_spec(
    effect: AnimationPreset | None,
    preset_id: str | None,
    preset_subtype: str | None,
    draw_direction: str | None,
) -> tuple[str, str, _BehaviorKind, str | None]:
    """Resolve entrance OOXML presetID, presetSubtype, behavior tag kind, and filter."""
    effective: AnimationPreset = effect or "fade"
    if effective == "draw" and draw_direction in _DRAW_DIRECTION_TO_WIPE:
        effective = _DRAW_DIRECTION_TO_WIPE[draw_direction]
    default_id, default_sub, behavior, flt = _ENTRANCE_PRESET_MAP.get(
        effective, ("10", "0", "animEffect", "fade")
    )
    if preset_id:
        eff_sub = preset_subtype if preset_subtype is not None else default_sub
        return preset_id, eff_sub, behavior, flt
    return default_id, default_sub, behavior, flt


def _resolve_exit_spec(
    effect: AnimationPreset | None,
    preset_id: str | None,
    preset_subtype: str | None,
) -> tuple[str, str, _BehaviorKind, str | None]:
    """Resolve exit OOXML presetID, presetSubtype, behavior tag kind, and filter."""
    effective: AnimationPreset = effect or "fade"
    default_id, default_sub, behavior, flt = _EXIT_PRESET_MAP.get(
        effective, ("10", "0", "animEffect", "fade")
    )
    if preset_id:
        eff_sub = preset_subtype if preset_subtype is not None else default_sub
        return preset_id, eff_sub, behavior, flt
    return default_id, default_sub, behavior, flt


def _build_visibility_set(
    ids: _CtnIdCounter,
    spid: str,
    *,
    visible: bool,
    delay: str = "0",
) -> XmlElement:
    """Build a ``p:set`` behavior toggling ``style.visibility`` to visible or hidden."""
    set_el = etree.Element(qn("p:set"))
    bhvr = etree.SubElement(set_el, qn("p:cBhvr"))
    ctn = etree.SubElement(bhvr, qn("p:cTn"), id=ids.next(), dur="1", fill="hold")
    st_cond = etree.SubElement(ctn, qn("p:stCondLst"))
    etree.SubElement(st_cond, qn("p:cond"), delay=delay)
    tgt = etree.SubElement(bhvr, qn("p:tgtEl"))
    etree.SubElement(tgt, qn("p:spTgt"), spid=spid)
    attr_lst = etree.SubElement(bhvr, qn("p:attrNameLst"))
    attr = etree.SubElement(attr_lst, qn("p:attrName"))
    attr.text = "style.visibility"
    to_el = etree.SubElement(set_el, qn("p:to"))
    etree.SubElement(to_el, qn("p:strVal"), val="visible" if visible else "hidden")
    return set_el


def _build_behavior_node(
    ids: _CtnIdCounter,
    spid: str,
    *,
    kind: _EventKind,
    behavior: _BehaviorKind,
    filter_str: str | None,
    duration_ms: int,
    easing: str | None,
) -> XmlElement | None:
    """Build the visual behavior element (p:animEffect, p:anim, or p:animScale)."""
    if behavior == "appear":
        return None

    dur_str = str(max(1, duration_ms))
    if behavior == "animEffect":
        eff = etree.Element(
            qn("p:animEffect"),
            transition="out" if kind == "exit" else "in",
            filter=filter_str or "fade",
        )
        bhvr = etree.SubElement(eff, qn("p:cBhvr"))
        ctn = etree.SubElement(bhvr, qn("p:cTn"), id=ids.next(), dur=dur_str)
        _apply_easing_attrs(ctn, easing)
        tgt = etree.SubElement(bhvr, qn("p:tgtEl"))
        etree.SubElement(tgt, qn("p:spTgt"), spid=spid)
        return eff

    if behavior == "animScale":
        scale_el = etree.Element(qn("p:animScale"))
        bhvr = etree.SubElement(scale_el, qn("p:cBhvr"))
        ctn = etree.SubElement(bhvr, qn("p:cTn"), id=ids.next(), dur=dur_str)
        _apply_easing_attrs(ctn, easing)
        tgt = etree.SubElement(bhvr, qn("p:tgtEl"))
        etree.SubElement(tgt, qn("p:spTgt"), spid=spid)
        if kind == "exit":
            etree.SubElement(scale_el, qn("p:from"), x="100000", y="100000")
            etree.SubElement(scale_el, qn("p:to"), x="0", y="0")
        else:
            etree.SubElement(scale_el, qn("p:from"), x="0", y="0")
            etree.SubElement(scale_el, qn("p:to"), x="100000", y="100000")
        return scale_el

    # Directional fly-in/fly-out represented with p:anim.
    anim_el = etree.Element(qn("p:anim"), calcmode="lin", valueType="num")
    bhvr = etree.SubElement(anim_el, qn("p:cBhvr"), additive="base")
    ctn = etree.SubElement(bhvr, qn("p:cTn"), id=ids.next(), dur=dur_str, fill="hold")
    _apply_easing_attrs(ctn, easing)
    tgt = etree.SubElement(bhvr, qn("p:tgtEl"))
    etree.SubElement(tgt, qn("p:spTgt"), spid=spid)
    attr_lst = etree.SubElement(bhvr, qn("p:attrNameLst"))
    attr = etree.SubElement(attr_lst, qn("p:attrName"))
    attr.text = "ppt_y"
    return anim_el


def _build_effect_par(
    ids: _CtnIdCounter,
    spid: str,
    *,
    kind: _EventKind,
    node_type: str,
    delay: int,
    effect: AnimationPreset,
    preset_id: str | None,
    preset_subtype: str | None,
    duration: int | None,
    easing: str | None,
    motion_path: MotionPath | None,
    draw_direction: str | None,
    canvas_width: int,
    canvas_height: int,
) -> XmlElement:
    """Build a single ``p:par`` animation effect node targeting one shape spid."""
    par = etree.Element(qn("p:par"))

    if kind == "path" and motion_path is not None:
        ctn = etree.SubElement(
            par,
            qn("p:cTn"),
            id=ids.next(),
            presetID="0",
            presetClass="path",
            presetSubtype="0",
            fill="hold",
            nodeType=node_type,
        )
        st_cond = etree.SubElement(ctn, qn("p:stCondLst"))
        etree.SubElement(st_cond, qn("p:cond"), delay=str(max(0, delay)))
        child_lst = etree.SubElement(ctn, qn("p:childTnLst"))

        norm_dx = float(motion_path.dx) / max(canvas_width, 1)
        norm_dy = float(motion_path.dy) / max(canvas_height, 1)
        path_str = f"M 0 0 L {norm_dx:.6f} {norm_dy:.6f} E"
        edit_mode = motion_path.path_edit_mode or "relative"
        motion_el = etree.SubElement(
            child_lst,
            qn("p:animMotion"),
            origin="layout",
            path=path_str,
            pathEditMode=edit_mode,
            ptsTypes="AA",
        )
        bhvr = etree.SubElement(motion_el, qn("p:cBhvr"))
        dur_ms = (
            motion_path.duration
            if motion_path.duration is not None
            else DEFAULT_MOTION_DURATION_MS
        )
        inner_ctn = etree.SubElement(
            bhvr,
            qn("p:cTn"),
            id=ids.next(),
            dur=str(max(1, dur_ms)),
            fill="hold",
        )
        _apply_easing_attrs(inner_ctn, motion_path.easing or easing)
        tgt = etree.SubElement(bhvr, qn("p:tgtEl"))
        etree.SubElement(tgt, qn("p:spTgt"), spid=spid)
        return par

    if kind == "exit":
        pid, psub, behavior, flt = _resolve_exit_spec(effect, preset_id, preset_subtype)
        dur_ms = duration if duration is not None else DEFAULT_EFFECT_DURATION_MS
        ctn = etree.SubElement(
            par,
            qn("p:cTn"),
            id=ids.next(),
            presetID=pid,
            presetClass="exit",
            presetSubtype=psub,
            fill="hold",
            nodeType=node_type,
        )
        st_cond = etree.SubElement(ctn, qn("p:stCondLst"))
        etree.SubElement(st_cond, qn("p:cond"), delay=str(max(0, delay)))
        child_lst = etree.SubElement(ctn, qn("p:childTnLst"))
        beh_node = _build_behavior_node(
            ids,
            spid,
            kind="exit",
            behavior=behavior,
            filter_str=flt,
            duration_ms=dur_ms,
            easing=easing,
        )
        if beh_node is not None:
            child_lst.append(beh_node)
            hide_delay = str(max(1, dur_ms))
        else:
            hide_delay = "0"
        child_lst.append(_build_visibility_set(ids, spid, visible=False, delay=hide_delay))
        return par

    # Entrance effect
    pid, psub, behavior, flt = _resolve_entrance_spec(
        effect, preset_id, preset_subtype, draw_direction
    )
    dur_ms = duration if duration is not None else DEFAULT_EFFECT_DURATION_MS
    ctn = etree.SubElement(
        par,
        qn("p:cTn"),
        id=ids.next(),
        presetID=pid,
        presetClass="entr",
        presetSubtype=psub,
        fill="hold",
        nodeType=node_type,
    )
    st_cond = etree.SubElement(ctn, qn("p:stCondLst"))
    etree.SubElement(st_cond, qn("p:cond"), delay=str(max(0, delay)))
    child_lst = etree.SubElement(ctn, qn("p:childTnLst"))
    child_lst.append(_build_visibility_set(ids, spid, visible=True, delay="0"))
    beh_node = _build_behavior_node(
        ids,
        spid,
        kind="entr",
        behavior=behavior,
        filter_str=flt,
        duration_ms=dur_ms,
        easing=easing,
    )
    if beh_node is not None:
        child_lst.append(beh_node)
    return par


def _resolve_exit_target_spids(
    exit_event: ExitEvent,
    spids_by_shape_id: Mapping[str, list[str]],
    spids_by_shape_name: Mapping[str, list[str]],
) -> tuple[str, ...]:
    """Resolve target OOXML spid(s) for an ExitEvent by shape_id or shape_name."""
    if exit_event.shape_id and exit_event.shape_id in spids_by_shape_id:
        return tuple(spids_by_shape_id[exit_event.shape_id])
    if exit_event.shape_name and exit_event.shape_name in spids_by_shape_name:
        return tuple(spids_by_shape_name[exit_event.shape_name])
    return ()


def _collect_actions_for_slide(
    slide: SlideNode,
    *,
    bindings_by_elem_id: Mapping[int, ShapeAnimationBinding],
    spids_by_shape_id: Mapping[str, list[str]],
    spids_by_shape_name: Mapping[str, list[str]],
    overlay_events: Sequence[ScheduledOverlayEvent],
) -> tuple[list[_TimelineAction], bool]:
    """Collect base animation_sequence actions plus any step-scheduled overlays/keyframes/exits.

    Returns ``(actions, use_step_ordering)`` where ``use_step_ordering`` is True when
    step-based events (overlays, keyframes, or exit_step) must be merged chronologically by step.
    """
    actions: list[_TimelineAction] = []
    explicit_exit_spids: set[str] = set()
    order = 0
    click_counter = 0

    for item in slide.animation_sequence:
        if isinstance(item, ExitEvent):
            target_spids = _resolve_exit_target_spids(
                item, spids_by_shape_id, spids_by_shape_name
            )
            if not target_spids:
                continue
            explicit_exit_spids.update(target_spids)
            if item.timing == "click" or click_counter == 0:
                click_counter += 1
            actions.append(
                _TimelineAction(
                    spids=target_spids,
                    kind="exit",
                    timing=item.timing,
                    delay=item.delay,
                    effect=item.exit_effect,
                    preset_id=item.exit_preset_id,
                    preset_subtype=item.exit_preset_subtype,
                    step=float(click_counter),
                    order=order,
                )
            )
            order += 1
            continue

        binding = bindings_by_elem_id.get(id(item))
        if binding is None:
            continue
        anim = item.animation
        timing: TimingMode = anim.timing if anim is not None else "click"
        delay = anim.delay if anim is not None else 0
        if anim is not None and anim.step is not None:
            step_val: float | None = float(anim.step)
            click_counter = max(click_counter, int(math.floor(step_val)))
        else:
            if timing == "click" or click_counter == 0:
                click_counter += 1
            step_val = float(click_counter)

        eff_dur = (
            anim.duration
            if (anim is not None and anim.duration is not None)
            else (
                anim.transition.duration
                if (anim is not None and anim.transition is not None)
                else None
            )
        )
        eff_easing = (
            anim.easing
            if (anim is not None and anim.easing is not None)
            else (
                anim.transition.easing
                if (anim is not None and anim.transition is not None)
                else None
            )
        )

        has_translating_keyframes = bool(
            anim is not None
            and any(kf.x is not None or kf.y is not None for kf in anim.keyframes)
        )
        entrance_motion = (
            None
            if has_translating_keyframes
            else (anim.motion_path if anim is not None else None)
        )

        has_entrance = (
            anim is None
            or anim.entrance_effect is not None
            or entrance_motion is None
        )
        if has_entrance:
            actions.append(
                _TimelineAction(
                    spids=binding.all_spids,
                    kind="entr",
                    timing=timing,
                    delay=delay,
                    effect=(
                        anim.entrance_effect
                        if (anim is not None and anim.entrance_effect is not None)
                        else "fade"
                    ),
                    preset_id=anim.entrance_preset_id if anim is not None else None,
                    preset_subtype=anim.entrance_preset_subtype if anim is not None else None,
                    duration=eff_dur,
                    easing=eff_easing,
                    motion_path=entrance_motion,
                    draw_direction=binding.draw_direction,
                    step=step_val,
                    order=order,
                )
            )
            order += 1
        elif entrance_motion is not None:
            actions.append(
                _TimelineAction(
                    spids=binding.all_spids,
                    kind="path",
                    timing=timing,
                    delay=delay,
                    duration=entrance_motion.duration,
                    easing=entrance_motion.easing or eff_easing,
                    motion_path=entrance_motion,
                    step=step_val,
                    order=order,
                )
            )
            order += 1

    # Gather step-triggered extras: keyframes, AnimationSpec.exit_step, and stepped Pen overlays.
    extra_actions: list[_TimelineAction] = []
    all_elements: list[ShapeElement | PictureElement | TableElement] = [
        *[
            el
            for el in slide.animation_sequence
            if isinstance(el, (ShapeElement, PictureElement, TableElement))
        ],
        *slide.static_content,
    ]
    for el in all_elements:
        anim = el.animation
        if anim is None:
            continue
        binding = bindings_by_elem_id.get(id(el))
        if binding is None:
            continue

        if anim.keyframes:
            prev_x = 0.0
            prev_y = 0.0
            for kf in sorted(anim.keyframes, key=lambda item: float(item.step)):
                target_x = float(kf.x) if kf.x is not None else prev_x
                target_y = float(kf.y) if kf.y is not None else prev_y
                dx = target_x - prev_x
                dy = target_y - prev_y
                prev_x, prev_y = target_x, target_y
                if abs(dx) > 1e-6 or abs(dy) > 1e-6:
                    extra_actions.append(
                        _TimelineAction(
                            spids=binding.all_spids,
                            kind="path",
                            timing="click",
                            delay=0,
                            duration=kf.duration or DEFAULT_MOTION_DURATION_MS,
                            easing=kf.easing,
                            motion_path=MotionPath(
                                dx=dx,
                                dy=dy,
                                duration=kf.duration or DEFAULT_MOTION_DURATION_MS,
                                easing=kf.easing,
                                path_edit_mode="relative",
                            ),
                            step=float(kf.step),
                            order=order,
                        )
                    )
                    order += 1

        if anim.exit_step is not None and binding.primary_spid not in explicit_exit_spids:
            extra_actions.append(
                _TimelineAction(
                    spids=binding.all_spids,
                    kind="exit",
                    timing="click",
                    delay=0,
                    effect=anim.exit_effect or "fade",
                    preset_id=anim.exit_preset_id,
                    preset_subtype=anim.exit_preset_subtype,
                    step=float(anim.exit_step),
                    order=order,
                )
            )
            order += 1

    for ov in overlay_events:
        extra_actions.append(
            _TimelineAction(
                spids=(ov.spid,),
                kind="entr",
                timing="click",
                delay=0,
                effect=ov.effect,
                duration=ov.duration,
                step=float(ov.step),
                order=order,
            )
        )
        order += 1
        if ov.hide_spid is not None:
            extra_actions.append(
                _TimelineAction(
                    spids=(ov.hide_spid,),
                    kind="exit",
                    timing="with",
                    delay=0,
                    effect="none",
                    duration=1,
                    step=float(ov.step),
                    order=order,
                )
            )
            order += 1
        if ov.exit_step is not None:
            extra_actions.append(
                _TimelineAction(
                    spids=(ov.spid,),
                    kind="exit",
                    timing="click",
                    delay=0,
                    effect="none",
                    duration=1,
                    step=float(ov.exit_step),
                    order=order,
                )
            )
            order += 1

    if not extra_actions:
        return actions, False

    combined = [*actions, *extra_actions]
    combined.sort(
        key=lambda act: (
            int(math.floor(act.step)) if act.step is not None else 0,
            act.step if act.step is not None else 0.0,
            act.order,
        )
    )
    return combined, True


def _partition_click_groups(
    actions: Sequence[_TimelineAction],
    *,
    use_step_ordering: bool,
) -> list[list[tuple[_TimelineAction, TimingMode]]]:
    """Partition normalized timeline actions into ordered click groups."""
    groups: list[list[tuple[_TimelineAction, TimingMode]]] = []
    if not actions:
        return groups

    if not use_step_ordering:
        for action in actions:
            if not groups or action.timing == "click":
                groups.append([(action, "click")])
            else:
                groups[-1].append((action, action.timing))
        return groups

    current_int_step: int | None = None
    prev_step: float | None = None
    for action in actions:
        step_val = action.step if action.step is not None else 1.0
        int_step = int(math.floor(step_val))
        if current_int_step is None or int_step != current_int_step:
            groups.append([(action, "click")])
            current_int_step = int_step
            prev_step = step_val
        else:
            if prev_step is not None and step_val > prev_step + 1e-9:
                eff_timing: TimingMode = "after"
            elif action.timing == "after":
                eff_timing = "after"
            else:
                eff_timing = "with"
            groups[-1].append((action, eff_timing))
            prev_step = step_val
    return groups


def build_slide_timing(
    slide: SlideNode,
    *,
    bindings_by_elem_id: Mapping[int, ShapeAnimationBinding],
    spids_by_shape_id: Mapping[str, list[str]],
    spids_by_shape_name: Mapping[str, list[str]],
    overlay_events: Sequence[ScheduledOverlayEvent] = (),
    canvas_width: int = TARGET_CANVAS_WIDTH,
    canvas_height: int = TARGET_CANVAS_HEIGHT,
) -> XmlElement | None:
    """Build a PresentationML ``p:timing`` element from slide animations, paths, and overlays."""
    actions, use_step_ordering = _collect_actions_for_slide(
        slide,
        bindings_by_elem_id=bindings_by_elem_id,
        spids_by_shape_id=spids_by_shape_id,
        spids_by_shape_name=spids_by_shape_name,
        overlay_events=overlay_events,
    )
    if not actions:
        return None

    click_groups = _partition_click_groups(actions, use_step_ordering=use_step_ordering)
    if not click_groups:
        return None

    ids = _CtnIdCounter(1)
    timing_el = etree.Element(qn("p:timing"))
    tn_lst = etree.SubElement(timing_el, qn("p:tnLst"))
    root_par = etree.SubElement(tn_lst, qn("p:par"))
    root_ctn = etree.SubElement(
        root_par,
        qn("p:cTn"),
        id=ids.next(),
        dur="indefinite",
        restart="never",
        nodeType="tmRoot",
    )
    root_children = etree.SubElement(root_ctn, qn("p:childTnLst"))

    seq_el = etree.SubElement(root_children, qn("p:seq"), concurrent="1", nextAc="seek")
    seq_ctn = etree.SubElement(
        seq_el,
        qn("p:cTn"),
        id=ids.next(),
        dur="indefinite",
        nodeType="mainSeq",
    )
    main_children = etree.SubElement(seq_ctn, qn("p:childTnLst"))

    for group in click_groups:
        click_par = etree.SubElement(main_children, qn("p:par"))
        click_ctn = etree.SubElement(click_par, qn("p:cTn"), id=ids.next(), fill="hold")
        click_st = etree.SubElement(click_ctn, qn("p:stCondLst"))
        etree.SubElement(click_st, qn("p:cond"), delay="indefinite")
        click_children = etree.SubElement(click_ctn, qn("p:childTnLst"))

        for action, eff_timing in group:
            primary_node_type = _TIMING_TO_NODE_TYPE[eff_timing]
            for spid_idx, spid in enumerate(action.spids):
                node_type = primary_node_type if spid_idx == 0 else "withEffect"
                item_delay = action.delay if spid_idx == 0 else 0

                if action.kind == "entr":
                    click_children.append(
                        _build_effect_par(
                            ids,
                            spid,
                            kind="entr",
                            node_type=node_type,
                            delay=item_delay,
                            effect=action.effect,
                            preset_id=action.preset_id,
                            preset_subtype=action.preset_subtype,
                            duration=action.duration,
                            easing=action.easing,
                            motion_path=None,
                            draw_direction=action.draw_direction,
                            canvas_width=canvas_width,
                            canvas_height=canvas_height,
                        )
                    )
                    if action.motion_path is not None:
                        click_children.append(
                            _build_effect_par(
                                ids,
                                spid,
                                kind="path",
                                node_type="withEffect",
                                delay=0,
                                effect="none",
                                preset_id=None,
                                preset_subtype=None,
                                duration=action.motion_path.duration,
                                easing=action.motion_path.easing or action.easing,
                                motion_path=action.motion_path,
                                draw_direction=None,
                                canvas_width=canvas_width,
                                canvas_height=canvas_height,
                            )
                        )
                else:
                    click_children.append(
                        _build_effect_par(
                            ids,
                            spid,
                            kind=action.kind,
                            node_type=node_type,
                            delay=item_delay,
                            effect=action.effect,
                            preset_id=action.preset_id,
                            preset_subtype=action.preset_subtype,
                            duration=action.duration,
                            easing=action.easing,
                            motion_path=action.motion_path,
                            draw_direction=action.draw_direction,
                            canvas_width=canvas_width,
                            canvas_height=canvas_height,
                        )
                    )

    # Standard slide-show next/prev navigation trigger bindings on mainSeq.
    prev_cond_lst = etree.SubElement(seq_el, qn("p:prevCondLst"))
    prev_cond = etree.SubElement(prev_cond_lst, qn("p:cond"), evt="onPrev", delay="0")
    prev_tgt = etree.SubElement(prev_cond, qn("p:tgtEl"))
    etree.SubElement(prev_tgt, qn("p:sldTgt"))

    next_cond_lst = etree.SubElement(seq_el, qn("p:nextCondLst"))
    next_cond = etree.SubElement(next_cond_lst, qn("p:cond"), evt="onNext", delay="0")
    next_tgt = etree.SubElement(next_cond, qn("p:tgtEl"))
    etree.SubElement(next_tgt, qn("p:sldTgt"))

    return timing_el


__all__ = [
    "DEFAULT_EFFECT_DURATION_MS",
    "DEFAULT_MOTION_DURATION_MS",
    "ScheduledOverlayEvent",
    "ShapeAnimationBinding",
    "build_slide_timing",
]
