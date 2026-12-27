"""Unit and corpus tests for the pure lxml OOXML p:timing animations parser."""

from __future__ import annotations

import ast
from pathlib import Path

import pytest
from lxml import etree

from hsu_extractor.domain.elements import ExitEvent
from hsu_extractor.domain.styles import AnimationSpec
from hsu_extractor.pptx.animations import (
    DEFAULT_MOTION_DURATION_MS,
    AnimationEntry,
    SlideAnimationPlan,
    build_group_children_map,
    extract_slide_animations,
    get_group_child_ids,
    map_entrance_preset,
    map_exit_preset,
    parse_motion_path_delta,
    parse_slide_animations,
    resolve_easing,
    scale_motion_path_delta,
)
from hsu_extractor.pptx.archive import PptxArchive
from hsu_extractor.pptx.namespaces import A_NS, P_NS, R_NS, XmlElement

_SLIDE_OPEN = f'<p:sld xmlns:p="{P_NS}" xmlns:a="{A_NS}" xmlns:r="{R_NS}">'
_SLIDE_CLOSE = "</p:sld>"


def _make_slide(*, shapes_xml: str = "", timing_xml: str = "") -> XmlElement:
    """Build a minimal PresentationML p:sld XML element for unit tests."""
    xml = (
        f"{_SLIDE_OPEN}"
        f"<p:cSld><p:spTree>"
        f'<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        f"<p:grpSpPr/>"
        f"{shapes_xml}"
        f"</p:spTree></p:cSld>"
        f"{timing_xml}"
        f"{_SLIDE_CLOSE}"
    )
    return etree.fromstring(xml.encode("utf-8"))


def _wrap_main_seq(click_pars_xml: str) -> str:
    """Wrap clickPar elements inside a standard p:timing/mainSeq hierarchy."""
    return (
        "<p:timing><p:tnLst><p:par>"
        '<p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">'
        "<p:childTnLst><p:seq concurrent=\"1\" nextAc=\"seek\">"
        '<p:cTn id="2" dur="indefinite" nodeType="mainSeq">'
        f"<p:childTnLst>{click_pars_xml}</p:childTnLst>"
        "</p:cTn></p:seq></p:childTnLst>"
        "</p:cTn></p:par></p:tnLst></p:timing>"
    )


def _sp_xml(shape_id: str, name: str) -> str:
    return (
        "<p:sp><p:nvSpPr>"
        f'<p:cNvPr id="{shape_id}" name="{name}"/>'
        "<p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp>"
    )


def _cxn_xml(shape_id: str, name: str) -> str:
    return (
        "<p:cxnSp><p:nvCxnSpPr>"
        f'<p:cNvPr id="{shape_id}" name="{name}"/>'
        "<p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr/></p:cxnSp>"
    )


def _pic_xml(shape_id: str, name: str) -> str:
    return (
        "<p:pic><p:nvPicPr>"
        f'<p:cNvPr id="{shape_id}" name="{name}"/>'
        "<p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill/><p:spPr/></p:pic>"
    )


def _effect_par(
    *,
    spid: str,
    node_type: str = "clickEffect",
    preset_class: str = "entr",
    preset_id: str = "10",
    preset_subtype: str = "0",
    delay: str = "0",
    outer_dur: str | None = None,
    body_xml: str | None = None,
) -> str:
    dur_attr = f' dur="{outer_dur}"' if outer_dur is not None else ""
    if body_xml is None:
        body_xml = (
            '<p:set><p:cBhvr><p:cTn id="10" dur="1" fill="hold"/>'
            f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:set>'
            '<p:animEffect transition="in" filter="fade"><p:cBhvr>'
            '<p:cTn id="11" dur="500"/>'
            f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>'
            "</p:cBhvr></p:animEffect>"
        )
    return (
        "<p:par>"
        f'<p:cTn id="5" presetID="{preset_id}" presetClass="{preset_class}" '
        f'presetSubtype="{preset_subtype}" nodeType="{node_type}"{dur_attr}>'
        f'<p:stCondLst><p:cond delay="{delay}"/></p:stCondLst>'
        f"<p:childTnLst>{body_xml}</p:childTnLst>"
        "</p:cTn></p:par>"
    )


class TestPureLxmlBoundary:
    """Verify animations.py uses pure lxml and stdlib with zero python-pptx imports."""

    def test_zero_pptx_imports(self, repo_root: Path) -> None:
        target = repo_root / "src" / "hsu_extractor" / "pptx" / "animations.py"
        tree = ast.parse(target.read_text(encoding="utf-8"), filename=str(target))
        imported: list[str] = []
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                imported.extend(alias.name for alias in node.names)
            elif isinstance(node, ast.ImportFrom) and node.module:
                imported.append(node.module)
        assert not any(name == "pptx" or name.startswith("pptx.") for name in imported)


class TestTimingTraversalAndDelays:
    """Verify mainSeq click/with/after ordering and afterGroup delay accumulation."""

    def test_slide_without_timing_returns_empty_plan(self) -> None:
        slide = _make_slide(shapes_xml=_sp_xml("2", "Title 1"))
        plan = parse_slide_animations(slide)
        assert plan.entries == []
        assert plan.animated_shape_ids == set()
        assert plan.diagnostics == []
        assert not plan.is_animated("2")

    def test_timing_without_main_seq_or_child_list(self) -> None:
        no_main_seq = _make_slide(
            timing_xml=(
                "<p:timing><p:tnLst><p:par>"
                '<p:cTn id="1" nodeType="tmRoot"/>'
                "</p:par></p:tnLst></p:timing>"
            )
        )
        assert parse_slide_animations(no_main_seq).entries == []

        empty_main_seq = _make_slide(
            timing_xml=(
                "<p:timing><p:tnLst><p:par>"
                '<p:cTn id="2" nodeType="mainSeq"/>'
                "</p:par></p:tnLst></p:timing>"
            )
        )
        assert parse_slide_animations(empty_main_seq).entries == []

    def test_click_with_after_and_after_group_delay_accumulation(self) -> None:
        shapes = _sp_xml("2", "A") + _sp_xml("3", "B") + _sp_xml("4", "C") + _sp_xml("5", "D")
        click1 = (
            '<p:par><p:cTn id="3" nodeType="clickPar"><p:childTnLst>'
            '<p:par><p:cTn id="4" nodeType="withGroup"><p:childTnLst>'
            + _effect_par(spid="2", node_type="clickEffect")
            + _effect_par(spid="3", node_type="withEffect")
            + "</p:childTnLst></p:cTn></p:par>"
            '<p:par><p:cTn id="20" nodeType="afterGroup">'
            '<p:stCondLst><p:cond delay="500"/></p:stCondLst>'
            "<p:childTnLst>"
            + _effect_par(spid="4", node_type="afterEffect", delay="250")
            + '<p:par><p:cTn id="21" nodeType="afterGroup">'
            '<p:stCondLst><p:cond delay="300"/></p:stCondLst>'
            "<p:childTnLst>"
            + _effect_par(spid="5", node_type="afterEffect", delay="indefinite")
            + "</p:childTnLst></p:cTn></p:par>"
            "</p:childTnLst></p:cTn></p:par>"
            "</p:childTnLst></p:cTn></p:par>"
        )
        slide = _make_slide(shapes_xml=shapes, timing_xml=_wrap_main_seq(click1))
        plan = parse_slide_animations(slide, slide_number=1)

        assert [(e.sequence, e.shape_id, e.timing, e.delay) for e in plan.entries] == [
            (1, "2", "click", 0),
            (2, "3", "with", 0),
            (3, "4", "after", 750),
            (4, "5", "after", 800),
        ]
        assert plan.animated_shape_ids == {"2", "3", "4", "5"}

    def test_malformed_par_and_empty_spid_ignored(self) -> None:
        bad_click = (
            "<p:par/>"  # missing p:cTn
            '<p:par><p:cTn id="3" nodeType="clickEffect"><p:childTnLst>'
            '<p:set><p:cBhvr><p:cTn id="4" dur="1"/>'
            '<p:tgtEl><p:spTgt spid=""/></p:tgtEl></p:cBhvr></p:set>'
            "</p:childTnLst></p:cTn></p:par>"
        )
        slide = _make_slide(timing_xml=_wrap_main_seq(bad_click))
        plan = parse_slide_animations(slide)
        assert plan.entries == []


class TestDeduplicationAndExits:
    """Verify (spid, kind) deduplication and exit preset mapping."""

    def test_entrance_and_exit_both_preserved_while_duplicates_deduped(self) -> None:
        shapes = _sp_xml("10", "Banner") + _sp_xml("11", "Ghost")
        click_pars = (
            '<p:par><p:cTn id="3" nodeType="clickPar"><p:childTnLst>'
            + _effect_par(spid="10", node_type="clickEffect", preset_class="entr", preset_id="10")
            # Duplicate entrance for spid=10 should be skipped
            + _effect_par(spid="10", node_type="withEffect", preset_class="entr", preset_id="22")
            # Exit for spid=10 should be kept
            + _effect_par(
                spid="10",
                node_type="clickEffect",
                preset_class="exit",
                preset_id="12",
                preset_subtype="4",
                delay="200",
            )
            # Duplicate exit for spid=10 should be skipped
            + _effect_par(
                spid="10",
                node_type="withEffect",
                preset_class="exit",
                preset_id="10",
                preset_subtype="0",
            )
            # Exit-only shape spid=11 with unknown presetID=42
            + _effect_par(
                spid="11",
                node_type="withEffect",
                preset_class="exit",
                preset_id="42",
                preset_subtype="0",
            )
            + "</p:childTnLst></p:cTn></p:par>"
        )
        slide = _make_slide(shapes_xml=shapes, timing_xml=_wrap_main_seq(click_pars))
        plan = parse_slide_animations(slide, slide_number=3)

        assert len(plan.entries) == 3
        e0, e1, e2 = plan.entries

        assert (e0.shape_id, e0.kind, e0.timing, e0.entrance_effect) == (
            "10",
            "entry",
            "click",
            "fade",
        )
        assert (e1.shape_id, e1.kind, e1.timing, e1.delay, e1.exit_effect) == (
            "10",
            "exit",
            "click",
            200,
            "wipe-up",
        )
        assert (e1.exit_preset_id, e1.exit_preset_subtype) == ("12", "4")

        assert (e2.shape_id, e2.kind, e2.exit_effect, e2.exit_preset_id) == (
            "11",
            "exit",
            "fade",
            "42",
        )
        assert plan.animated_shape_ids == {"10", "11"}

        assert len(plan.diagnostics) == 1
        diag = plan.diagnostics[0]
        assert diag.code == "UNKNOWN_EXIT_PRESET"
        assert diag.severity == "info"
        assert diag.slide_number == 3
        assert diag.shape_id == "11"
        assert diag.shape_name == "Ghost"

        exit_event = e1.to_exit_event(shape_name="Banner", sequence=9)
        assert isinstance(exit_event, ExitEvent)
        assert exit_event.sequence == 9
        assert exit_event.shape_name == "Banner"
        assert exit_event.exit_effect == "wipe-up"
        assert exit_event.exit_preset_id == "12"
        assert exit_event.exit_preset_subtype == "4"
        assert exit_event.delay == 200

    @pytest.mark.parametrize(
        ("preset_id", "preset_subtype", "expected_preset", "expected_known"),
        [
            (None, None, "fade", True),
            ("1", "0", "fade", True),
            ("10", "0", "fade", True),
            ("30", "0", "fade", True),
            ("2", "1", "fly-down", True),
            ("2", "2", "fly-right", True),
            ("2", "4", "fly-up", True),
            ("2", "8", "fly-left", True),
            ("2", None, "fly-up", True),
            ("12", "1", "wipe-down", True),
            ("12", "4", "wipe-up", True),
            ("12", "8", "wipe-left", True),
            ("12", "2", "wipe-right", True),
            ("6", "0", "scale", True),
            ("42", "0", "fade", False),
            ("99", "1", "fade", False),
        ],
    )
    def test_map_exit_preset_matrix(
        self,
        preset_id: str | None,
        preset_subtype: str | None,
        expected_preset: str,
        expected_known: bool,
    ) -> None:
        preset, is_known = map_exit_preset(preset_id, preset_subtype)
        assert preset == expected_preset
        assert is_known is expected_known


class TestEntrancePresetsDurationsAndEasing:
    """Verify entrance preset mapping, effective duration extraction, and CSS easing."""

    @pytest.mark.parametrize(
        ("preset_id", "preset_subtype", "anim_filter", "has_scale", "expected"),
        [
            ("1", "0", None, False, "none"),
            ("10", "0", "fade", False, "fade"),
            ("9", "0", "dissolve", False, "fade"),
            ("22", "1", "wipe(up)", False, "wipe-down"),
            ("22", "2", "wipe(right)", False, "wipe-left"),
            ("22", "4", "wipe(down)", False, "wipe-up"),
            ("22", "8", "wipe(left)", False, "wipe-right"),
            ("22", "0", None, False, "wipe"),
            ("2", "1", None, False, "fly-down"),
            ("2", "2", None, False, "fly-left"),
            ("2", "4", None, False, "fly-up"),
            ("2", "8", None, False, "fly-right"),
            ("2", "0", None, False, "fly-up"),
            ("7", "8", None, False, "fly-right"),
            ("12", "4", None, False, "wipe-up"),
            ("3", "10", "blinds(horizontal)", False, "wipe"),
            ("23", "16", None, False, "scale"),
            ("17", "10", None, False, "scale"),
            ("19", "5", None, False, "scale"),
            ("53", "0", "fade", False, "scale"),
            ("54", "0", "fade", False, "scale"),
            ("55", "0", "fade", False, "scale"),
            ("58", "0", "fade", False, "scale"),
            ("26", "0", "wipe(down)", False, "fly-right"),
            ("29", "0", "wipe(right)", False, "fly-right"),
            ("37", "0", "fade", False, "fly-up"),
            ("40", "0", "fade", False, "fly-right"),
            ("42", "0", "fade", False, "fly-up"),
            ("47", "0", "fade", False, "fly-down"),
            ("999", "0", "wipe(left)", False, "wipe-right"),
            ("999", "0", "wipe(diagonal)", False, "wipe"),
            ("999", "0", "slide(fromBottom)", False, "fly-up"),
            ("999", "0", None, True, "scale"),
            ("999", "0", None, False, "fade"),
            (None, None, None, False, "fade"),
        ],
    )
    def test_map_entrance_preset_matrix(
        self,
        preset_id: str | None,
        preset_subtype: str | None,
        anim_filter: str | None,
        has_scale: bool,
        expected: str,
    ) -> None:
        assert (
            map_entrance_preset(
                preset_id,
                preset_subtype,
                anim_effect_filter=anim_filter,
                has_scale_behavior=has_scale,
            )
            == expected
        )

    @pytest.mark.parametrize(
        ("accel", "decel", "expected"),
        [
            ("50000", "50000", "ease-in-out"),
            ("100000", None, "ease-in"),
            (None, "50000", "ease-out"),
            ("0", "0", None),
            ("indefinite", "bad", None),
            (None, None, None),
        ],
    )
    def test_resolve_easing(
        self,
        accel: str | None,
        decel: str | None,
        expected: str | None,
    ) -> None:
        assert resolve_easing(accel, decel) == expected

    def test_entrance_duration_ignores_set_and_indefinite(self) -> None:
        appear_body = (
            '<p:set><p:cBhvr><p:cTn id="10" dur="1" fill="hold"/>'
            '<p:tgtEl><p:spTgt spid="2"/></p:tgtEl></p:cBhvr></p:set>'
        )
        multi_beh_body = (
            '<p:set><p:cBhvr><p:cTn id="10" dur="1" fill="hold"/>'
            '<p:tgtEl><p:spTgt spid="3"/></p:tgtEl></p:cBhvr></p:set>'
            '<p:animEffect transition="in" filter="wipe(left)"><p:cBhvr>'
            '<p:cTn id="11" dur="500"/>'
            '<p:tgtEl><p:spTgt spid="3"/></p:tgtEl></p:cBhvr></p:animEffect>'
            '<p:anim><p:cBhvr><p:cTn id="12" dur="1200" decel="50000"/>'
            '<p:tgtEl><p:spTgt spid="3"/></p:tgtEl></p:cBhvr></p:anim>'
        )
        outer_fallback_body = (
            '<p:set><p:cBhvr><p:cTn id="13" dur="1" fill="hold"/>'
            '<p:tgtEl><p:spTgt spid="4"/></p:tgtEl></p:cBhvr></p:set>'
        )
        indefinite_only_body = (
            '<p:animEffect transition="in" filter="fade"><p:cBhvr>'
            '<p:cTn id="14" dur="indefinite"/>'
            '<p:tgtEl><p:spTgt spid="5"/></p:tgtEl></p:cBhvr></p:animEffect>'
        )
        click_pars = (
            '<p:par><p:cTn id="3" nodeType="clickPar"><p:childTnLst>'
            + _effect_par(spid="2", preset_id="1", preset_subtype="0", body_xml=appear_body)
            + _effect_par(
                spid="3",
                node_type="withEffect",
                preset_id="22",
                preset_subtype="8",
                outer_dur="indefinite",
                body_xml=multi_beh_body,
            )
            + _effect_par(
                spid="4",
                node_type="withEffect",
                preset_id="10",
                preset_subtype="0",
                outer_dur="750",
                body_xml=outer_fallback_body,
            )
            + _effect_par(
                spid="5",
                node_type="withEffect",
                preset_id="10",
                preset_subtype="0",
                outer_dur="indefinite",
                body_xml=indefinite_only_body,
            )
            + "</p:childTnLst></p:cTn></p:par>"
        )
        slide = _make_slide(timing_xml=_wrap_main_seq(click_pars))
        plan = parse_slide_animations(slide)

        e2, e3, e4, e5 = plan.entries
        assert (e2.entrance_effect, e2.duration, e2.easing) == ("none", None, None)
        assert (e3.entrance_effect, e3.duration, e3.easing) == ("wipe-right", 1200, "ease-out")
        assert (e3.entrance_preset_id, e3.entrance_preset_subtype) == ("22", "8")
        assert (e4.entrance_effect, e4.duration) == ("fade", 750)
        assert (e5.entrance_effect, e5.duration) == ("fade", None)

        spec = e3.to_animation_spec(sequence=4, step=2.1)
        assert isinstance(spec, AnimationSpec)
        assert spec.sequence == 4
        assert spec.step == 2.1
        assert spec.entrance_effect == "wipe-right"
        assert spec.duration == 1200
        assert spec.easing == "ease-out"


class TestMotionPathsAndDiagnostics:
    """Verify sibling p:animMotion attachment, canvas scaling, and diagnostics."""

    def test_parse_motion_path_delta_variants(self) -> None:
        assert parse_motion_path_delta("") is None
        assert parse_motion_path_delta("M 0.1 0.2") is None
        assert parse_motion_path_delta("Z E") is None

        linear = parse_motion_path_delta("M 0 0 L 0.25 -0.5 E")
        assert linear is not None
        assert linear[0] == pytest.approx(0.25)
        assert linear[1] == pytest.approx(-0.5)
        assert linear[2] == 2
        assert linear[3] is False

        curved = parse_motion_path_delta("M 0,0 C 0.1,0.1 0.2,0.2 0.3,-0.4 Z")
        assert curved is not None
        assert curved[0] == pytest.approx(0.3)
        assert curved[1] == pytest.approx(-0.4)
        assert curved[2] == 4
        assert curved[3] is True

        stray_numeric = parse_motion_path_delta("0.1 0.2 0.4 0.7 bad")
        assert stray_numeric is not None
        assert stray_numeric[0] == pytest.approx(0.3)
        assert stray_numeric[1] == pytest.approx(0.5)

        bad_after_cmd = parse_motion_path_delta("M 0 0 L nope 0.5 L 0.2 0.3")
        assert bad_after_cmd is not None
        assert bad_after_cmd[0] == pytest.approx(0.2)
        assert bad_after_cmd[1] == pytest.approx(0.3)

    def test_scale_motion_path_delta_aspects(self) -> None:
        # Default 960x540 canvas
        assert scale_motion_path_delta(0.5, -0.5) == (480, -270)
        # 16:9 widescreen (12192000 x 6858000 EMU -> 1280 x 720 px -> 960 x 540)
        assert scale_motion_path_delta(
            0.5,
            -0.5,
            slide_width_emu=12192000,
            slide_height_emu=6858000,
        ) == (480, -270)
        # 4:3 standard (9144000 x 6858000 EMU -> 960 x 720 px -> contain 720 x 540)
        assert scale_motion_path_delta(
            0.5,
            -0.5,
            slide_width_emu=9144000,
            slide_height_emu=6858000,
        ) == (360, -270)

    def test_sibling_motion_path_fixed_mode_curve_and_duplicate_diagnostics(self) -> None:
        shapes = _sp_xml("20", "Mover") + _sp_xml("21", "CurveBox") + _sp_xml("22", "Broken")
        motion_fixed = (
            '<p:animMotion path="M 0 0 L -0.25 0.5" pathEditMode="fixed">'
            '<p:cBhvr><p:cTn id="30" dur="1000" accel="50000" decel="50000"/>'
            '<p:tgtEl><p:spTgt spid="20"/></p:tgtEl></p:cBhvr></p:animMotion>'
        )
        motion_second = (
            '<p:animMotion path="M 0 0 L 0.1 0.1" pathEditMode="relative">'
            '<p:cBhvr><p:cTn id="31" dur="500"/>'
            '<p:tgtEl><p:spTgt spid="20"/></p:tgtEl></p:cBhvr></p:animMotion>'
        )
        motion_curve = (
            '<p:animMotion path="M 0 0 C 0.1 0.1 0.2 0.2 0.5 -0.25" pathEditMode="relative">'
            '<p:cBhvr><p:cTn id="32" dur="indefinite"/>'
            '<p:tgtEl><p:spTgt spid="21"/></p:tgtEl></p:cBhvr></p:animMotion>'
        )
        motion_bad = (
            '<p:animMotion path="M 0.1 0.2" pathEditMode="relative">'
            '<p:cBhvr><p:cTn id="33"/>'
            '<p:tgtEl><p:spTgt spid="22"/></p:tgtEl></p:cBhvr></p:animMotion>'
        )
        click_pars = (
            '<p:par><p:cTn id="3" nodeType="clickPar"><p:childTnLst>'
            + _effect_par(spid="20", node_type="clickEffect", preset_class="entr", preset_id="10")
            + _effect_par(
                spid="20",
                node_type="withEffect",
                preset_class="path",
                preset_id="0",
                body_xml=motion_fixed,
            )
            + _effect_par(
                spid="20",
                node_type="withEffect",
                preset_class="path",
                preset_id="0",
                body_xml=motion_second,
            )
            + _effect_par(
                spid="21",
                node_type="clickEffect",
                preset_class="path",
                preset_id="0",
                outer_dur="800",
                body_xml=motion_curve,
            )
            + _effect_par(
                spid="22",
                node_type="clickEffect",
                preset_class="path",
                preset_id="0",
                body_xml=motion_bad,
            )
            + "</p:childTnLst></p:cTn></p:par>"
        )
        slide = _make_slide(shapes_xml=shapes, timing_xml=_wrap_main_seq(click_pars))
        plan = parse_slide_animations(slide, slide_number=2)

        assert len(plan.entries) == 3
        e20, e21, e22 = plan.entries

        # spid=20 keeps entrance metadata AND attaches first sibling motion path
        assert e20.entrance_effect == "fade"
        assert e20.duration == 500
        assert e20.motion_path is not None
        assert (e20.motion_path.dx, e20.motion_path.dy, e20.motion_path.duration) == (
            -240,
            270,
            1000,
        )
        assert e20.motion_path.easing == "ease-in-out"
        assert e20.motion_path.path_edit_mode == "fixed"

        # spid=21 is standalone path (no entrance effect), outer dur fallback 800ms
        assert e21.entrance_effect is None
        assert e21.duration is None
        assert e21.motion_path is not None
        assert (e21.motion_path.dx, e21.motion_path.dy, e21.motion_path.duration) == (
            480,
            -135,
            800,
        )

        # spid=22 unparseable path -> motion_path is None
        assert e22.motion_path is None

        codes = [d.code for d in plan.diagnostics]
        assert codes == [
            "MOTION_PATH_EDIT_MODE",
            "MULTIPLE_MOTION_PATHS",
            "MOTION_PATH_APPROXIMATED",
            "MOTION_PATH_UNPARSEABLE",
        ]
        assert plan.diagnostics[0].shape_name == "Mover"
        assert plan.diagnostics[2].shape_name == "CurveBox"
        assert plan.diagnostics[3].shape_name == "Broken"

    def test_motion_path_defaults_to_500ms_when_dur_absent(self) -> None:
        motion_no_dur = (
            '<p:animMotion path="M 0 0 L 0.1 0">'
            '<p:cBhvr><p:cTn id="30" accel="100000"/>'
            '<p:tgtEl><p:spTgt spid="25"/></p:tgtEl></p:cBhvr></p:animMotion>'
        )
        motion_empty_path = (
            '<p:animMotion path="">'
            '<p:cBhvr><p:cTn id="31"/>'
            '<p:tgtEl><p:spTgt spid="26"/></p:tgtEl></p:cBhvr></p:animMotion>'
        )
        motion_no_inner_ctn = (
            '<p:animMotion path="M 0 0 L 0.25 0">'
            '<p:cBhvr><p:tgtEl><p:spTgt spid="27"/></p:tgtEl></p:cBhvr></p:animMotion>'
        )
        click_pars = (
            '<p:par><p:cTn id="3" nodeType="clickPar"><p:childTnLst>'
            + _effect_par(
                spid="25",
                node_type="clickEffect",
                preset_class="path",
                preset_id="0",
                body_xml=motion_no_dur,
            )
            + _effect_par(
                spid="26",
                node_type="withEffect",
                preset_class="path",
                preset_id="0",
                body_xml=motion_empty_path,
            )
            + (
                '<p:par><p:cTn id="5" presetID="0" presetClass="path" '
                'nodeType="withEffect" dur="600" decel="50000">'
                "<p:stCondLst/>"
                f"<p:childTnLst>{motion_no_inner_ctn}</p:childTnLst>"
                "</p:cTn></p:par>"
            )
            + "</p:childTnLst></p:cTn></p:par>"
        )
        plan = parse_slide_animations(_make_slide(timing_xml=_wrap_main_seq(click_pars)))
        assert plan.entries[0].motion_path is not None
        assert plan.entries[0].motion_path.duration == DEFAULT_MOTION_DURATION_MS
        assert plan.entries[0].motion_path.easing == "ease-in"
        assert plan.entries[1].motion_path is None
        assert plan.entries[2].motion_path is not None
        assert plan.entries[2].motion_path.duration == 600
        assert plan.entries[2].motion_path.easing == "ease-out"


class TestAnimatedGroups:
    """Verify p:grpSp child extraction, sp-before-cxnSp ordering, and plan expansion."""

    def test_group_children_sp_then_cxn_sp_and_expansion(self) -> None:
        group_xml = (
            "<p:grpSp>"
            '<p:nvGrpSpPr><p:cNvPr id="100" name="Group 1"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            "<p:grpSpPr/>"
            + _sp_xml("101", "Box A")
            + _cxn_xml("102", "Arrow 1")
            + _pic_xml("103", "Pic 1")
            + _sp_xml("104", "Box B")
            + "</p:grpSp>"
            + _sp_xml("200", "Standalone")
        )
        click_pars = (
            '<p:par><p:cTn id="3" nodeType="clickPar"><p:childTnLst>'
            + _effect_par(spid="100", node_type="clickEffect", preset_class="entr", preset_id="10")
            + _effect_par(spid="200", node_type="withEffect", preset_class="entr", preset_id="10")
            + "</p:childTnLst></p:cTn></p:par>"
        )
        slide = _make_slide(shapes_xml=group_xml, timing_xml=_wrap_main_seq(click_pars))

        assert build_group_children_map(slide) == {"100": ["101", "104", "102"]}
        assert get_group_child_ids(slide, "100") == ["101", "104", "102"]
        assert get_group_child_ids(slide, "999") is None

        plan = parse_slide_animations(slide)
        assert isinstance(plan, SlideAnimationPlan)
        assert len(plan.entries) == 2

        grp_entry = plan.entries[0]
        assert isinstance(grp_entry, AnimationEntry)
        assert grp_entry.is_group is True
        assert grp_entry.child_shape_ids == ("101", "104", "102")
        assert plan.get_group_children("100") == ["101", "104", "102"]
        assert plan.animated_shape_ids == {"100", "101", "104", "102", "200"}
        assert plan.is_animated("101")
        assert plan.is_animated("102")
        assert not plan.is_animated("103")

        expanded = [(e.sequence, tid, gid) for e, tid, gid in plan.iter_expanded_entries()]
        assert expanded == [
            (1, "101", "100"),
            (1, "104", "100"),
            (1, "102", "100"),
            (2, "200", None),
        ]


class TestCorpusSpotChecks:
    """Spot-check real PowerPoint decks in the local corpus via PptxArchive."""

    def test_exodus_motion_paths_and_entrance_presets(self, exodus_pptx: Path) -> None:
        arch = PptxArchive.from_source(exodus_pptx)
        slide3 = arch.get_slide(3)
        plan = extract_slide_animations(
            slide3,
            slide_width_emu=arch.slide_width_emu,
            slide_height_emu=arch.slide_height_emu,
        )

        by_spid = {e.shape_id: e for e in plan.entries if e.kind == "entry"}

        # Ark & Man slide upward ~293-299px over 1000ms
        ark = by_spid["23563"]
        assert ark.entrance_effect == "fade"
        assert ark.duration == 500
        assert ark.motion_path is not None
        assert (ark.motion_path.dx, ark.motion_path.dy, ark.motion_path.duration) == (
            -1,
            -299,
            1000,
        )

        man_rect = by_spid["98"]
        assert man_rect.motion_path is not None
        man_mp = man_rect.motion_path
        assert (man_mp.dx, man_mp.dy, man_mp.duration) == (-2, -293, 1000)

        # Horizontal right-pointing connectors use wipe(left) -> wipe-right
        assert by_spid["3"].entrance_effect == "wipe-right"
        # Up Arrow uses wipe(down) -> wipe-up
        assert by_spid["151"].entrance_effect == "wipe-up"
        # "Led by:" carries two emphasis motion paths -> emits MULTIPLE_MOTION_PATHS diagnostic
        assert any(
            d.code == "MULTIPLE_MOTION_PATHS" and d.shape_id == "70" for d in plan.diagnostics
        )

    def test_physical_spiritual_wipes_zoom_and_exit(self, physical_spiritual_pptx: Path) -> None:
        arch = PptxArchive.from_source(physical_spiritual_pptx)

        slide1_plan = extract_slide_animations(
            arch.get_slide(1),
            slide_width_emu=arch.slide_width_emu,
            slide_height_emu=arch.slide_height_emu,
        )
        s1_by_id = {e.shape_id: e for e in slide1_plan.entries}
        # Columns wipe downward from top (presetID=22, presetSubtype=1)
        assert s1_by_id["7324"].entrance_effect == "wipe-down"
        assert s1_by_id["7325"].entrance_effect == "wipe-down"
        # Einstein zooms in (presetID=23, presetSubtype=16 -> scale)
        assert s1_by_id["7290"].entrance_effect == "scale"
        assert s1_by_id["7290"].duration == 500

        # Locate 1Corinthians15.40 slide resiliently by custom show name rather than slide index
        cor_show = next(
            show for show in arch.custom_shows.values() if show.name == "1Corinthians15.40"
        )
        cor_plan = extract_slide_animations(
            arch.get_slide(cor_show.slide_numbers[0]),
            slide_width_emu=arch.slide_width_emu,
            slide_height_emu=arch.slide_height_emu,
        )
        exits = [e for e in cor_plan.entries if e.kind == "exit"]
        assert len(exits) == 1
        assert (exits[0].shape_id, exits[0].exit_effect, exits[0].exit_preset_id) == (
            "5",
            "fade",
            "10",
        )

    def test_corpus_exits_groups_delays_and_non_linear_motion(self, corpus_dir: Path) -> None:
        # 11-Birthrights slide 1: two exit events with unknown presetID=42 -> fade + diagnostics
        birthrights = PptxArchive.from_source(corpus_dir / "11-Birthrights.pptx")
        b_plan = extract_slide_animations(
            birthrights.get_slide(1),
            slide_width_emu=birthrights.slide_width_emu,
            slide_height_emu=birthrights.slide_height_emu,
        )
        b_exits = [e for e in b_plan.entries if e.kind == "exit"]
        assert [(e.shape_id, e.exit_effect, e.exit_preset_id) for e in b_exits] == [
            ("2141", "fade", "42"),
            ("2123", "fade", "42"),
        ]
        assert sum(1 for d in b_plan.diagnostics if d.code == "UNKNOWN_EXIT_PRESET") == 2

        # 12-Jacobs_Name slide 1: wipe-up exit (presetID=12, subtype=4) + fade exits
        jacobs = PptxArchive.from_source(corpus_dir / "12-Jacobs_Name.pptx")
        j_plan = extract_slide_animations(
            jacobs.get_slide(1),
            slide_width_emu=jacobs.slide_width_emu,
            slide_height_emu=jacobs.slide_height_emu,
        )
        j_exits = [e for e in j_plan.entries if e.kind == "exit"]
        assert [(e.shape_id, e.timing, e.exit_effect) for e in j_exits] == [
            ("49", "click", "wipe-up"),
            ("59", "click", "fade"),
            ("61", "after", "fade"),
        ]

        # 05-Law slide 1: animated group with interleaved sp + cxnSp keeps sp-then-cxnSp order
        law = PptxArchive.from_source(corpus_dir / "05-Law.pptx")
        l_plan = extract_slide_animations(
            law.get_slide(1),
            slide_width_emu=law.slide_width_emu,
            slide_height_emu=law.slide_height_emu,
        )
        assert l_plan.get_group_children("2") == ["4126", "4129", "4130", "4131", "4133", "4128"]

        # 01-Intro_Reasoning slide 3: afterGroup delays + 69-point curved motion path diagnostic
        intro = PptxArchive.from_source(corpus_dir / "01-Intro_Reasoning.pptx")
        i_plan = extract_slide_animations(
            intro.get_slide(3),
            slide_width_emu=intro.slide_width_emu,
            slide_height_emu=intro.slide_height_emu,
        )
        assert any(e.delay == 1000 and e.timing == "after" for e in i_plan.entries)
        assert any(
            d.code == "MOTION_PATH_APPROXIMATED" and d.shape_id == "17974"
            for d in i_plan.diagnostics
        )

    def test_all_corpus_decks_parse_cleanly(self, corpus_pptx_files: list[Path]) -> None:
        total_slides = 0
        total_entries = 0
        for path in corpus_pptx_files:
            arch = PptxArchive.from_source(path)
            for slide in arch.slides:
                plan = extract_slide_animations(
                    slide,
                    slide_width_emu=arch.slide_width_emu,
                    slide_height_emu=arch.slide_height_emu,
                )
                total_slides += 1
                total_entries += len(plan.entries)
                for idx, entry in enumerate(plan.entries, start=1):
                    assert entry.sequence == idx
                    assert entry.shape_id in plan.animated_shape_ids
                    for child_id in entry.child_shape_ids:
                        assert child_id in plan.animated_shape_ids
        assert total_slides > 400
        assert total_entries > 2500
