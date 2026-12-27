"""Round-trip integration tests: PPTX -> PptxDeckReader -> PptxDeckWriter -> PptxDeckReader."""

from __future__ import annotations

import io
from pathlib import Path

import pytest
from pptx import Presentation

from hsu_extractor.domain.elements import (
    ExitEvent,
    PictureElement,
    ShapeElement,
    TableElement,
)
from hsu_extractor.pptx.reader import PptxDeckReader
from hsu_extractor.pptx.writer import PptxDeckWriter
from hsu_extractor.service.ports import ExportRequest, ExtractRequest

GOLDEN_DIR = Path(__file__).resolve().parents[1] / "fixtures" / "golden"
GOLDEN_PPTX_FILES = sorted(GOLDEN_DIR.glob("*.pptx"))


def _roundtrip_pptx(pptx_path: Path):
    """Run PPTX -> Reader -> Writer -> python-pptx verify -> Reader and return all artifacts."""
    reader = PptxDeckReader()
    writer = PptxDeckWriter()

    orig_res = reader.read(ExtractRequest(source=pptx_path))
    export_res = writer.write(
        ExportRequest(document=orig_res.document, assets=orig_res.assets)
    )
    prs = Presentation(io.BytesIO(export_res.pptx_bytes))
    rt_res = reader.read(
        ExtractRequest(source=export_res.pptx_bytes, file_name=export_res.file_name)
    )
    return orig_res, export_res, prs, rt_res


@pytest.mark.integration
@pytest.mark.parametrize(
    "pptx_path",
    GOLDEN_PPTX_FILES,
    ids=[p.stem for p in GOLDEN_PPTX_FILES],
)
def test_golden_fixtures_roundtrip_structural_parity(pptx_path: Path) -> None:
    """Every golden fixture round-trips cleanly through PptxDeckWriter and python-pptx."""
    orig_res, export_res, prs, rt_res = _roundtrip_pptx(pptx_path)
    orig = orig_res.document
    rt = rt_res.document

    assert export_res.diagnostics == []
    assert [d for d in rt.diagnostics if d.severity == "error"] == []

    # Slide partition & python-pptx load count
    assert len(rt.slides) == len(orig.slides)
    assert len(rt.linked_slides) == len(orig.linked_slides)
    assert len(prs.slides) == len(orig.slides) + len(orig.linked_slides)

    # Custom shows
    assert set(rt.custom_shows.keys()) == set(orig.custom_shows.keys())
    for key, orig_cs in orig.custom_shows.items():
        rt_cs = rt.custom_shows[key]
        assert rt_cs.id == orig_cs.id
        assert rt_cs.name == orig_cs.name
        assert rt_cs.slide_numbers == orig_cs.slide_numbers

    # Element counts per visible and hidden slide
    for o_slide, r_slide in zip(orig.slides, rt.slides, strict=True):
        assert o_slide.hidden == r_slide.hidden is False
        assert len(r_slide.static_content) == len(o_slide.static_content)
        assert len(r_slide.animation_sequence) == len(o_slide.animation_sequence)
        assert (r_slide.background is None) == (o_slide.background is None)
        if o_slide.background is not None and r_slide.background is not None:
            assert r_slide.background.fill == o_slide.background.fill
            assert r_slide.background.image == o_slide.background.image
        if o_slide.transition is not None:
            assert r_slide.transition is not None
            assert r_slide.transition.effect == o_slide.transition.effect
            assert r_slide.transition.duration_ms == o_slide.transition.duration_ms

    for key, o_linked in orig.linked_slides.items():
        assert key in rt.linked_slides
        r_linked = rt.linked_slides[key]
        assert r_linked.hidden is True
        assert len(r_linked.static_content) == len(o_linked.static_content)
        assert len(r_linked.animation_sequence) == len(o_linked.animation_sequence)


@pytest.mark.integration
def test_roundtrip_golden_01_shapes_typography_scripture() -> None:
    """Golden 01 round-trips exact text, typography, mixed paragraphs, fill, stroke, scripture."""
    orig_res, _, _, rt_res = _roundtrip_pptx(GOLDEN_DIR / "01_shapes_typography_scripture.pptx")
    orig_elems = [
        *orig_res.document.slides[0].static_content,
        *orig_res.document.slides[0].animation_sequence,
    ]
    rt_elems = [
        *rt_res.document.slides[0].static_content,
        *rt_res.document.slides[0].animation_sequence,
    ]
    o_by_name = {el.shape_name: el for el in orig_elems if isinstance(el, ShapeElement)}
    r_by_name = {el.shape_name: el for el in rt_elems if isinstance(el, ShapeElement)}

    assert set(r_by_name.keys()) == set(o_by_name.keys())
    for name, o_el in o_by_name.items():
        r_el = r_by_name[name]
        assert r_el.text == o_el.text
        assert r_el.layout == o_el.layout
        assert r_el.fill == o_el.fill
        assert r_el.is_scripture == o_el.is_scripture
        if o_el.font is not None and o_el.font.font_size is not None:
            assert r_el.font is not None
            assert r_el.font.font_size == o_el.font.font_size
            assert r_el.font.font_name == o_el.font.font_name
            assert r_el.font.bold == o_el.font.bold
        assert len(r_el.paragraphs) == len(o_el.paragraphs)


@pytest.mark.integration
def test_roundtrip_golden_02_connectors_arcs_arrows() -> None:
    """Golden 02 round-trips connectors, flips, markers, quadratic/elliptical arcs, and arrows."""
    orig_res, _, _, rt_res = _roundtrip_pptx(GOLDEN_DIR / "02_connectors_arcs_arrows.pptx")
    o_by_name = {
        el.shape_name: el
        for el in orig_res.document.slides[0].static_content
        if isinstance(el, ShapeElement)
    }
    r_by_name = {
        el.shape_name: el
        for el in rt_res.document.slides[0].static_content
        if isinstance(el, ShapeElement)
    }

    assert set(r_by_name.keys()) == set(o_by_name.keys())
    checked_names = (
        "Up Arrow 1",
        "Curved Up Arrow 1",
        "Diagonal Connector FlipH",
        "Rotated Connector Markers",
    )
    for name in checked_names:
        o_el = o_by_name[name]
        r_el = r_by_name[name]
        assert r_el.line_endpoints == o_el.line_endpoints
        assert r_el.arrow_ends == o_el.arrow_ends
        assert r_el.start_marker == o_el.start_marker
        assert r_el.fill == o_el.fill

    # Quadratic bezier arc matches endpoints and curve.
    o_bez = o_by_name["Bezier Arc 1"]
    r_bez = r_by_name["Bezier Arc 1"]
    assert o_bez.arc_path is not None and r_bez.arc_path is not None
    assert r_bez.arc_path.start == o_bez.arc_path.start
    assert r_bez.arc_path.end == o_bez.arc_path.end
    assert r_bez.arc_path.curve == o_bez.arc_path.curve

    # Elliptical large arc preserves exact start/end points & stroke.
    o_larc = o_by_name["Preset Arc Large"]
    r_larc = r_by_name["Preset Arc Large"]
    assert o_larc.arc_path is not None and r_larc.arc_path is not None
    assert r_larc.arc_path.start == o_larc.arc_path.start
    assert r_larc.arc_path.end == o_larc.arc_path.end
    assert r_larc.arrow_ends == o_larc.arrow_ends


@pytest.mark.integration
def test_roundtrip_golden_03_tables_pictures_and_hidden_link() -> None:
    """Golden 03 round-trips embedded picture, description, hyperlink, and table merges/borders."""
    orig_res, _, _, rt_res = _roundtrip_pptx(GOLDEN_DIR / "03_groups_tables_pictures.pptx")
    o_static = orig_res.document.slides[0].static_content
    r_static = rt_res.document.slides[0].static_content
    o_pic = next(e for e in o_static if isinstance(e, PictureElement))
    r_pic = next(e for e in r_static if isinstance(e, PictureElement))
    assert r_pic.shape_name == o_pic.shape_name
    assert r_pic.image == o_pic.image
    assert r_pic.description == o_pic.description
    assert r_pic.layout == o_pic.layout
    assert r_pic.line == o_pic.line
    assert r_pic.hyperlink == o_pic.hyperlink

    o_tbl = next(e for e in o_static if isinstance(e, TableElement))
    r_tbl = next(e for e in r_static if isinstance(e, TableElement))
    assert r_tbl.layout == o_tbl.layout
    assert r_tbl.table.rows == o_tbl.table.rows
    assert r_tbl.table.cols == o_tbl.table.cols
    assert r_tbl.table.col_widths == o_tbl.table.col_widths
    assert r_tbl.table.row_heights == o_tbl.table.row_heights
    assert r_tbl.table.cells[0][0].text == o_tbl.table.cells[0][0].text
    assert r_tbl.table.cells[0][0].col_span == 2
    assert r_tbl.table.cells[0][1].h_merge is True
    assert r_tbl.table.cells[1][0].text == o_tbl.table.cells[1][0].text
    assert r_tbl.table.cells[1][1].text == o_tbl.table.cells[1][1].text


@pytest.mark.integration
def test_roundtrip_golden_04_animations_exits_motion_paths_and_links() -> None:
    """Golden 04 round-trips click/with/after order, delays, presets, motion path, exit, shows."""
    orig_res, _, _, rt_res = _roundtrip_pptx(GOLDEN_DIR / "04_animations_links_hidden.pptx")
    o_seq = orig_res.document.slides[0].animation_sequence
    r_seq = rt_res.document.slides[0].animation_sequence

    assert [e.shape_name for e in r_seq] == [e.shape_name for e in o_seq]
    assert [e.kind for e in r_seq] == [e.kind for e in o_seq]

    for o_item, r_item in zip(o_seq, r_seq, strict=True):
        if isinstance(o_item, ExitEvent):
            assert isinstance(r_item, ExitEvent)
            assert r_item.timing == o_item.timing
            assert r_item.exit_effect == o_item.exit_effect
        elif isinstance(o_item, ShapeElement):
            assert isinstance(r_item, ShapeElement)
            assert o_item.animation is not None and r_item.animation is not None
            assert r_item.animation.timing == o_item.animation.timing
            assert r_item.animation.delay == o_item.animation.delay
            assert r_item.animation.entrance_effect == o_item.animation.entrance_effect
            assert r_item.animation.duration == o_item.animation.duration
            assert r_item.animation.easing == o_item.animation.easing
            assert r_item.animation.motion_path == o_item.animation.motion_path
            assert r_item.hyperlink == o_item.hyperlink


@pytest.mark.integration
@pytest.mark.parametrize(
    "deck_filename",
    ["02-Physical_Spiritual.pptx", "11-Birthrights.pptx"],
)
def test_real_corpus_decks_roundtrip(corpus_dir: Path, deck_filename: str) -> None:
    """Real corpus decks round-trip with 0 errors, valid python-pptx load, and full slide parity."""
    deck_path = corpus_dir / deck_filename
    if not deck_path.is_file():
        pytest.skip(f"Corpus deck not found: {deck_path}")

    orig_res, export_res, prs, rt_res = _roundtrip_pptx(deck_path)
    orig = orig_res.document
    rt = rt_res.document

    assert [d for d in export_res.diagnostics if d.severity == "error"] == []
    assert [d for d in rt.diagnostics if d.severity == "error"] == []

    assert len(prs.slides) == len(orig.slides) + len(orig.linked_slides)
    assert len(rt.slides) == len(orig.slides)
    assert len(rt.linked_slides) == len(orig.linked_slides)
    assert len(rt.custom_shows) == len(orig.custom_shows)
    assert len(rt.assets) == len(orig.assets)

    for key, o_cs in orig.custom_shows.items():
        assert key in rt.custom_shows
        assert rt.custom_shows[key].name == o_cs.name
        assert len(rt.custom_shows[key].slide_numbers) == len(o_cs.slide_numbers)

    def _counts(doc):
        all_slides = [*doc.slides, *doc.linked_slides.values()]
        total_elems = sum(len(s.static_content) + len(s.animation_sequence) for s in all_slides)
        total_pics = sum(
            1
            for s in all_slides
            for e in [*s.static_content, *s.animation_sequence]
            if isinstance(e, PictureElement)
        )
        return total_elems, total_pics

    assert _counts(rt) == _counts(orig)
