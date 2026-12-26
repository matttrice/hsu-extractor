"""Integration tests verifying DeckService & PptxDeckReader against portable golden fixtures."""

from __future__ import annotations

import io
import json
import zipfile
from pathlib import Path

import pytest
from lxml import etree

from hsu_extractor import (
    DeckService,
    ExtractOptions,
    PptxDeckReader,
    extract_pptx,
    serialize_mbs_json,
    validate_deck_document,
)
from hsu_extractor.pptx.namespaces import A_NS, MC_NS, P_NS

GOLDEN_DIR = Path(__file__).resolve().parents[1] / "fixtures" / "golden"
GOLDEN_PPTX_FILES = sorted(GOLDEN_DIR.glob("*.pptx"))


@pytest.mark.integration
def test_golden_fixtures_directory_has_complete_triplets() -> None:
    """Every committed golden fixture has .pptx, .mbs.json, and .ir.json files."""
    assert len(GOLDEN_PPTX_FILES) >= 4
    for pptx_path in GOLDEN_PPTX_FILES:
        stem = pptx_path.stem
        assert (GOLDEN_DIR / f"{stem}.mbs.json").is_file()
        assert (GOLDEN_DIR / f"{stem}.ir.json").is_file()


@pytest.mark.integration
@pytest.mark.parametrize(
    "pptx_path",
    GOLDEN_PPTX_FILES,
    ids=[p.stem for p in GOLDEN_PPTX_FILES],
)
def test_portable_golden_fixture_exact_match(pptx_path: Path) -> None:
    """Extracting each golden .pptx matches its committed .mbs.json and .ir.json exactly."""
    stem = pptx_path.stem
    expected_mbs = json.loads((GOLDEN_DIR / f"{stem}.mbs.json").read_text(encoding="utf-8"))
    expected_ir_text = (GOLDEN_DIR / f"{stem}.ir.json").read_text(encoding="utf-8")
    expected_ir_dict = json.loads(expected_ir_text)

    # Round-trip the committed IR through validate_deck_document
    expected_doc = validate_deck_document(expected_ir_text)
    assert expected_doc.model_dump(mode="json") == expected_ir_dict

    # Stream/bytes extraction matches golden .mbs.json and .ir.json identically
    service = DeckService()
    stream_res = service.extract(io.BytesIO(pptx_path.read_bytes()), file_name=pptx_path.name)
    actual_mbs = serialize_mbs_json(stream_res.document, include_mbs_extensions=True)
    actual_ir = stream_res.document.model_dump(mode="json")

    assert actual_mbs == expected_mbs
    assert actual_ir == expected_ir_dict

    # File-path extraction matches every field except adding home-relative file_path
    path_res = extract_pptx(pptx_path)
    path_mbs = serialize_mbs_json(path_res.document, include_mbs_extensions=True)
    assert "file_path" in path_mbs
    path_mbs_without_fp = {k: v for k, v in path_mbs.items() if k != "file_path"}
    assert path_mbs_without_fp == expected_mbs

    # Confirm zero dead unscaled `path` keys exist anywhere in serialized output
    for slide in actual_mbs["slides"] + list(actual_mbs["linked_slides"].values()):
        for elem in slide.get("animation_sequence", []) + slide.get("static_content", []):
            assert "path" not in elem


@pytest.mark.integration
def test_extract_options_and_directory_output(tmp_path: Path) -> None:
    """ExtractOptions toggles assets, MBS hints, images_folder, and directory serialization."""
    fixture = GOLDEN_DIR / "03_groups_tables_pictures.pptx"
    service = DeckService()

    # Disable assets and MBS hints
    res = service.extract(
        fixture,
        options=ExtractOptions(
            include_assets=False,
            include_mbs_hints=False,
            images_folder="custom-folder",
        ),
    )
    assert res.assets == []
    assert res.document.images_folder == "custom-folder"
    # AssetRef metadata remains in IR even when binary blobs are excluded
    assert len(res.document.assets) == 1
    assert res.document.assets[0].filename == "image1.png"

    # Full directory export writes media, .json, and .ir.json cleanly
    out_dir = tmp_path / "exported_deck"
    full_res, primary_json = service.extract_to_directory(
        fixture,
        out_dir,
        write_mbs=True,
        write_ir=True,
    )
    assert primary_json == out_dir / "03_groups_tables_pictures.json"
    assert (out_dir / "03_groups_tables_pictures.ir.json").is_file()
    assert (out_dir / "image1.png").read_bytes() == full_res.assets[0].data


@pytest.mark.integration
def test_unified_xml_fallback_on_alternate_content_and_hidden_slide() -> None:
    """Shapes inside mc:AlternateContent not enumerated by python-pptx use unified XML fallback."""
    fixture = GOLDEN_DIR / "04_animations_links_hidden.pptx"
    parts: dict[str, bytes] = {}
    with zipfile.ZipFile(io.BytesIO(fixture.read_bytes()), "r") as zin:
        for name in zin.namelist():
            if not name.endswith("/"):
                parts[name] = zin.read(name)

    # Inject a shape, a straight block arrow, and a freeform arc wrapped in mc:AlternateContent
    # onto hidden slide 2 so python-pptx skips them and XML fallback exercises both shapes & arrows.
    s2_root = etree.fromstring(parts["ppt/slides/slide2.xml"])
    sp_tree = s2_root.find(f".//{{{P_NS}}}spTree")
    assert sp_tree is not None

    alt_block = etree.fromstring(f"""
    <mc:AlternateContent xmlns:mc="{MC_NS}" xmlns:p="{P_NS}" xmlns:a="{A_NS}">
      <mc:Choice Requires="v">
        <p:sp>
          <p:nvSpPr><p:cNvPr id="501" name="Alt Fallback Text"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
          <p:spPr>
            <a:xfrm><a:off x="914400" y="1828800"/><a:ext cx="2743200" cy="914400"/></a:xfrm>
            <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
            <a:solidFill><a:srgbClr val="00AAFF"/></a:solidFill>
            <a:ln w="25400"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>
          </p:spPr>
          <p:txBody>
            <a:bodyPr/>
            <a:lstStyle/>
            <a:p>
              <a:r>
                <a:rPr sz="2400" b="1">
                  <a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>
                </a:rPr>
                <a:t>Fallback Box</a:t>
              </a:r>
            </a:p>
          </p:txBody>
        </p:sp>
        <p:sp>
          <p:nvSpPr><p:cNvPr id="502" name="Alt Block Arrow"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
          <p:spPr>
            <a:xfrm><a:off x="4572000" y="1828800"/><a:ext cx="914400" cy="1828800"/></a:xfrm>
            <a:prstGeom prst="downArrow"><a:avLst/></a:prstGeom>
            <a:solidFill><a:srgbClr val="0000CC"/></a:solidFill>
          </p:spPr>
        </p:sp>
        <p:cxnSp>
          <p:nvCxnSpPr>
            <p:cNvPr id="503" name="Alt Diagonal Cxn"/><p:cNvCxnSpPr/><p:nvPr/>
          </p:nvCxnSpPr>
          <p:spPr>
            <a:xfrm flipH="1">
              <a:off x="914400" y="3657600"/><a:ext cx="1828800" cy="914400"/>
            </a:xfrm>
            <a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom>
            <a:ln w="25400">
              <a:solidFill><a:srgbClr val="000000"/></a:solidFill>
              <a:tailEnd type="triangle"/>
            </a:ln>
          </p:spPr>
        </p:cxnSp>
        <p:sp>
          <p:nvSpPr><p:cNvPr id="504" name="Alt Freeform Arc"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
          <p:spPr>
            <a:xfrm><a:off x="3657600" y="3657600"/><a:ext cx="1828800" cy="914400"/></a:xfrm>
            <a:custGeom>
              <a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>
              <a:pathLst>
                <a:path w="21600" h="21600" fill="none">
                  <a:moveTo><a:pt x="0" y="21600"/></a:moveTo>
                  <a:cubicBezTo>
                    <a:pt x="5400" y="0"/>
                    <a:pt x="16200" y="0"/>
                    <a:pt x="21600" y="21600"/>
                  </a:cubicBezTo>
                </a:path>
              </a:pathLst>
            </a:custGeom>
            <a:ln w="25400"><a:solidFill><a:srgbClr val="FD8017"/></a:solidFill></a:ln>
          </p:spPr>
        </p:sp>
      </mc:Choice>
    </mc:AlternateContent>
    """)
    sp_tree.append(alt_block)
    parts["ppt/slides/slide2.xml"] = etree.tostring(
        s2_root, xml_declaration=True, encoding="UTF-8", standalone=True
    )

    mutated = io.BytesIO()
    with zipfile.ZipFile(mutated, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, data in parts.items():
            zout.writestr(name, data)

    res = DeckService().extract(mutated.getvalue(), file_name="alt_fallback.pptx")
    linked_s2 = res.document.linked_slides["2"]
    by_name = {el.shape_name: el for el in linked_s2.static_content}

    assert "Alt Fallback Text" in by_name
    fb_text = by_name["Alt Fallback Text"]
    assert fb_text.kind == "shape"
    assert fb_text.text == "Fallback Box"
    assert fb_text.font is not None and fb_text.font.font_size == 24.0
    assert fb_text.fill == "#00AAFF"
    assert fb_text.fill_color is not None and fb_text.fill_color.mbs_token == "--bg-level-2"

    assert "Alt Block Arrow" in by_name
    fb_arrow = by_name["Alt Block Arrow"]
    assert fb_arrow.kind == "shape"
    assert fb_arrow.line_endpoints is not None
    assert fb_arrow.arrow_ends is not None and fb_arrow.arrow_ends.tail_end == "triangle"

    assert "Alt Diagonal Cxn" in by_name
    fb_cxn = by_name["Alt Diagonal Cxn"]
    assert fb_cxn.kind == "shape"
    assert fb_cxn.line_endpoints is not None
    assert fb_cxn.line_endpoints.start.x > fb_cxn.line_endpoints.end.x

    assert "Alt Freeform Arc" in by_name
    fb_arc = by_name["Alt Freeform Arc"]
    assert fb_arc.kind == "shape"
    assert fb_arc.arc_path is not None and fb_arc.svg_path is not None


@pytest.mark.integration
def test_slide_extraction_error_isolation(monkeypatch: pytest.MonkeyPatch) -> None:
    """A single-slide exception yields a SlideNode error + Diagnostic without crashing the deck."""
    fixture = GOLDEN_DIR / "01_shapes_typography_scripture.pptx"
    reader = PptxDeckReader()

    from hsu_extractor.pptx import reader as reader_mod

    def _boom(*_args: object, **_kwargs: object) -> object:
        raise ValueError("synthetic slide failure")

    monkeypatch.setattr(reader_mod.SlideExtractor, "extract_slide", _boom)

    res = DeckService(reader=reader).extract(fixture)
    assert len(res.document.slides) == 1
    assert res.document.slides[0].error == "synthetic slide failure"
    assert any(d.code == "SLIDE_EXTRACTION_ERROR" for d in res.document.diagnostics)
