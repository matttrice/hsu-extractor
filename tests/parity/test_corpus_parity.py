"""22-deck corpus invariants and categorized parity diff auditor against frozen _oracle.py."""

from __future__ import annotations

import contextlib
import importlib.util
import io
import json
import re
import tempfile
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import pytest

from hsu_extractor.formats.mbs_json import serialize_mbs_json
from hsu_extractor.formats.schema import validate_deck_document
from hsu_extractor.pptx.archive import PptxArchive
from hsu_extractor.pptx.text import INLINE_FLOW_TAG_RE
from hsu_extractor.service.engine import DeckService

ORACLE_PATH = Path(__file__).resolve().parent / "_oracle.py"

APPROVED_UPGRADE_CODES: tuple[str, ...] = (
    "UNIFIED_SLIDE_PIPELINE",
    "GROUP_TABLE_TRANSFORM",
    "UNIFIED_FONT_SCALE",
    "INLINE_MARKUP_WRAP",
    "FONT_NAME_EMIT",
    "DEDUP_WHOLE_BOLD",
    "DIAGONAL_CONNECTOR_ENDPOINTS",
    "ARC_AND_BLOCK_ARROW_GEOM",
    "DROP_DEAD_UNSCALED_PATH",
    "ADDITIVE_MBS_FIELDS",
)

_STRONG_TAG_RE = re.compile(r"</?strong\b[^>]*>", re.IGNORECASE)
_DEFAULT_FONT_NAMES = frozenset(
    {
        "arial",
        "arial bold",
        "helvetica",
        "helvetica neue",
    }
)
_ADDITIVE_TOP_KEYS = frozenset({"theme_colors"})
_ADDITIVE_SLIDE_KEYS = frozenset({"title", "background", "transition"})
_ADDITIVE_ENTRY_KEYS = frozenset(
    {
        "shape_id",
        "paragraphs",
        "preset_geometry",
        "fill_token",
        "rect_stroke",
        "corner_radius",
        "start_marker",
        "end_marker",
        "svg_path",
        "polygon_points",
        "scripture",
        "entrance_effect",
        "entrance_preset_id",
        "entrance_preset_subtype",
        "entrance_duration",
        "entrance_easing",
        "exit_step",
        "keyframes",
        "transition",
        "fit",
    }
)
_ADDITIVE_SUBKEYS: dict[str, frozenset[str]] = {
    "font": frozenset({"color_token", "word_wrap"}),
    "line": frozenset({"color_token", "linecap", "linejoin"}),
    "arrow_ends": frozenset({"head_size"}),
    "arc_path": frozenset({"shift", "large_arc", "rx", "ry"}),
    "motion_path": frozenset({"easing", "path_edit_mode"}),
    "hyperlink": frozenset({"return_here", "url", "drill_to", "click_to", "auto_drill"}),
}


@dataclass(frozen=True)
class ParityDiff:
    """Single categorized JSON difference between new extractor output and _oracle.py."""

    deck: str
    location: str
    field: str
    category: str
    oracle_value: Any
    new_value: Any


@dataclass
class DeckParityReport:
    """Per-deck parity verification summary."""

    deck_name: str
    slides_count: int
    linked_slides_count: int
    custom_shows_count: int
    assets_count: int
    structural_errors: list[str] = field(default_factory=list)
    diff_counts: Counter[str] = field(default_factory=Counter)
    unexplained_diffs: list[ParityDiff] = field(default_factory=list)


@dataclass
class ParityAuditReport:
    """Aggregated categorized parity audit report across a PPTX corpus."""

    corpus_dir: Path
    decks_audited: int
    deck_reports: list[DeckParityReport] = field(default_factory=list)
    category_counts: Counter[str] = field(default_factory=Counter)
    structural_errors: list[str] = field(default_factory=list)
    unexplained_diffs: list[ParityDiff] = field(default_factory=list)

    @property
    def unexplained_count(self) -> int:
        return len(self.unexplained_diffs)

    @property
    def total_diffs(self) -> int:
        return sum(self.category_counts.values())

    def format_summary_table(self) -> str:
        """Render a concise markdown-friendly categorized summary table."""
        lines = [
            f"Corpus Parity Audit ({self.decks_audited} decks from {self.corpus_dir})",
            f"Structural errors: {len(self.structural_errors)} | "
            f"Unexplained diffs: {self.unexplained_count} | "
            f"Categorized diffs: {self.total_diffs}",
            "",
            "| Upgrade Category | Diff Count |",
            "| --- | ---: |",
        ]
        for code in APPROVED_UPGRADE_CODES:
            lines.append(f"| `{code}` | {self.category_counts.get(code, 0)} |")
        if self.unexplained_count:
            lines.append(f"| `UNEXPLAINED` | {self.unexplained_count} |")
        return "\n".join(lines)


def _load_oracle_module() -> Any:
    """Dynamically load frozen tests/parity/_oracle.py without polluting sys.path."""
    spec = importlib.util.spec_from_file_location("_hsu_parity_oracle", ORACLE_PATH)
    if spec is None or spec.loader is None:
        raise RuntimeError(f"Could not load oracle module from {ORACLE_PATH}")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def _run_oracle_on_deck(
    oracle_mod: Any,
    pptx_path: Path,
    work_dir: Path,
) -> tuple[dict[str, Any], Path]:
    """Run _oracle.py against pptx_path redirecting output strictly inside work_dir."""
    work_dir.mkdir(parents=True, exist_ok=True)
    orig_file = oracle_mod.__file__
    oracle_mod.__file__ = str(work_dir / "extractor.py")
    try:
        with contextlib.redirect_stdout(io.StringIO()):
            prs = oracle_mod.Presentation(str(pptx_path))
            out_json_path = Path(oracle_mod.save_presentation_structure(prs, str(pptx_path)))
        payload = json.loads(out_json_path.read_text(encoding="utf-8"))
        return payload, out_json_path.parent
    finally:
        oracle_mod.__file__ = orig_file


def _strip_strong_tags(text: str) -> str:
    return _STRONG_TAG_RE.sub("", text)


def _classify_table_diff(
    deck_name: str,
    loc: str,
    new_table: dict[str, Any],
    ora_table: dict[str, Any],
    new_entry: dict[str, Any],
) -> list[ParityDiff]:
    """Decompose table diffs into granular cell/grid upgrade categories."""
    diffs: list[ParityDiff] = []

    for grid_key in ("col_widths", "row_heights"):
        if new_table.get(grid_key) != ora_table.get(grid_key):
            cat = "GROUP_TABLE_TRANSFORM" if new_entry.get("group_id") else "UNEXPLAINED"
            diffs.append(
                ParityDiff(
                    deck_name,
                    loc,
                    f"table.{grid_key}",
                    cat,
                    ora_table.get(grid_key),
                    new_table.get(grid_key),
                )
            )

    new_cells = new_table.get("cells", [])
    ora_cells = ora_table.get("cells", [])
    if len(new_cells) != len(ora_cells):
        diffs.append(
            ParityDiff(
                deck_name, loc, "table.cells.rows", "UNEXPLAINED", len(ora_cells), len(new_cells)
            )
        )
        return diffs

    for r_idx, (n_row, o_row) in enumerate(zip(new_cells, ora_cells, strict=True)):
        if len(n_row) != len(o_row):
            diffs.append(
                ParityDiff(
                    deck_name,
                    loc,
                    f"table.cells[{r_idx}]",
                    "UNEXPLAINED",
                    len(o_row),
                    len(n_row),
                )
            )
            continue
        for c_idx, (nc, oc) in enumerate(zip(n_row, o_row, strict=True)):
            if nc == oc:
                continue
            cell_loc = f"{loc}.table[{r_idx},{c_idx}]"
            for ck in sorted(set(nc.keys()) | set(oc.keys())):
                nv, ov = nc.get(ck), oc.get(ck)
                if nv == ov:
                    continue
                if ck == "fill_token" and ov is None:
                    diffs.append(
                        ParityDiff(deck_name, cell_loc, "fill_token", "ADDITIVE_MBS_FIELDS", ov, nv)
                    )
                elif ck == "text" and isinstance(nv, str) and isinstance(ov, str):
                    n_font = nc.get("font") or {}
                    if n_font.get("bold") is True and _strip_strong_tags(ov) == nv:
                        diffs.append(
                            ParityDiff(deck_name, cell_loc, "text", "DEDUP_WHOLE_BOLD", ov, nv)
                        )
                    else:
                        diffs.append(
                            ParityDiff(deck_name, cell_loc, "text", "UNEXPLAINED", ov, nv)
                        )
                elif ck == "font" and isinstance(nv, dict) and isinstance(ov, dict):
                    for fk in sorted(set(nv.keys()) | set(ov.keys())):
                        fnv, fov = nv.get(fk), ov.get(fk)
                        if fnv == fov:
                            continue
                        if fk == "font_name":
                            is_omitted_default = (
                                fnv is None
                                and isinstance(fov, str)
                                and fov.lower() in _DEFAULT_FONT_NAMES
                            )
                            is_added_explicit = fov is None and isinstance(fnv, str)
                            cat = (
                                "FONT_NAME_EMIT"
                                if (is_omitted_default or is_added_explicit)
                                else "UNEXPLAINED"
                            )
                            diffs.append(
                                ParityDiff(deck_name, cell_loc, "font.font_name", cat, fov, fnv)
                            )
                        elif (
                            fk == "wrap"
                            and fnv is True
                            and fov is None
                            and INLINE_FLOW_TAG_RE.search(nc.get("text", ""))
                        ):
                            diffs.append(
                                ParityDiff(
                                    deck_name,
                                    cell_loc,
                                    "font.wrap",
                                    "INLINE_MARKUP_WRAP",
                                    fov,
                                    fnv,
                                )
                            )
                        elif (
                            fk == "font_size"
                            and isinstance(fnv, (int, float))
                            and isinstance(fov, (int, float))
                        ):
                            if abs(float(fnv) - float(fov)) <= 0.2 or new_entry.get("group_id"):
                                cat = (
                                    "GROUP_TABLE_TRANSFORM"
                                    if new_entry.get("group_id")
                                    else "UNIFIED_FONT_SCALE"
                                )
                                diffs.append(
                                    ParityDiff(
                                        deck_name, cell_loc, "font.font_size", cat, fov, fnv
                                    )
                                )
                            else:
                                diffs.append(
                                    ParityDiff(
                                        deck_name,
                                        cell_loc,
                                        "font.font_size",
                                        "UNEXPLAINED",
                                        fov,
                                        fnv,
                                    )
                                )
                        elif fk in ("color_token", "color") and fov is None:
                            diffs.append(
                                ParityDiff(
                                    deck_name,
                                    cell_loc,
                                    f"font.{fk}",
                                    "ADDITIVE_MBS_FIELDS",
                                    fov,
                                    fnv,
                                )
                            )
                        else:
                            diffs.append(
                                ParityDiff(
                                    deck_name, cell_loc, f"font.{fk}", "UNEXPLAINED", fov, fnv
                                )
                            )
                elif ck == "borders" and isinstance(nv, dict) and isinstance(ov, dict):
                    for side in sorted(set(nv.keys()) | set(ov.keys())):
                        ns, os_ = nv.get(side), ov.get(side)
                        if ns == os_:
                            continue
                        if isinstance(ns, dict) and isinstance(os_, dict):
                            for bk in sorted(set(ns.keys()) | set(os_.keys())):
                                if ns.get(bk) == os_.get(bk):
                                    continue
                                is_additive_border = (
                                    bk in ("color_token", "linecap", "linejoin")
                                    and os_.get(bk) is None
                                )
                                cat = "ADDITIVE_MBS_FIELDS" if is_additive_border else "UNEXPLAINED"
                                diffs.append(
                                    ParityDiff(
                                        deck_name,
                                        cell_loc,
                                        f"borders.{side}.{bk}",
                                        cat,
                                        os_.get(bk),
                                        ns.get(bk),
                                    )
                                )
                        else:
                            diffs.append(
                                ParityDiff(
                                    deck_name,
                                    cell_loc,
                                    f"borders.{side}",
                                    "UNEXPLAINED",
                                    os_,
                                    ns,
                                )
                            )
                else:
                    diffs.append(ParityDiff(deck_name, cell_loc, ck, "UNEXPLAINED", ov, nv))
    return diffs


def _classify_entry_diffs(
    deck_name: str,
    loc: str,
    ne: dict[str, Any],
    oe: dict[str, Any],
) -> list[ParityDiff]:
    """Classify every field-level diff on a single slide element."""
    diffs: list[ParityDiff] = []
    shape_type = ne.get("shape_type")
    preset_geom = ne.get("preset_geometry")

    for key in sorted(set(ne.keys()) | set(oe.keys())):
        nv = ne.get(key)
        ov = oe.get(key)
        if nv == ov:
            continue

        # 1. Dead unscaled path removed
        if key == "path" and nv is None and isinstance(ov, dict) and {"start", "end"} <= set(ov):
            diffs.append(ParityDiff(deck_name, loc, "path", "DROP_DEAD_UNSCALED_PATH", ov, nv))
            continue

        # 2. Additive MBS extension keys
        if key in _ADDITIVE_ENTRY_KEYS and key not in oe:
            diffs.append(ParityDiff(deck_name, loc, key, "ADDITIVE_MBS_FIELDS", ov, nv))
            continue

        # 3. Whole-block bold deduplication
        if key == "text" and isinstance(nv, str) and isinstance(ov, str):
            n_font = ne.get("font") or {}
            if n_font.get("bold") is True and _strip_strong_tags(ov) == nv:
                diffs.append(ParityDiff(deck_name, loc, "text", "DEDUP_WHOLE_BOLD", ov, nv))
            else:
                diffs.append(ParityDiff(deck_name, loc, "text", "UNEXPLAINED", ov, nv))
            continue

        # 4. Font added purely for inline-markup wrap guardrail
        if key == "font" and ov is None and isinstance(nv, dict):
            if nv == {"wrap": True} and INLINE_FLOW_TAG_RE.search(ne.get("text", "")):
                diffs.append(ParityDiff(deck_name, loc, "font", "INLINE_MARKUP_WRAP", ov, nv))
            else:
                diffs.append(ParityDiff(deck_name, loc, "font", "UNEXPLAINED", ov, nv))
            continue

        # 5. Diagonal connectors, block arrows, and arcs
        if key == "line_endpoints":
            if (ov is None and shape_type == "arrow") or (
                nv is None and preset_geom == "curvedConnector3" and "arc_path" in ne
            ):
                diffs.append(
                    ParityDiff(deck_name, loc, "line_endpoints", "ARC_AND_BLOCK_ARROW_GEOM", ov, nv)
                )
            elif isinstance(nv, dict) and isinstance(ov, dict) and (
                preset_geom in ("line", "straightConnector1")
                or shape_type in ("connector", "line", "auto_shape")
            ):
                diffs.append(
                    ParityDiff(
                        deck_name,
                        loc,
                        "line_endpoints",
                        "DIAGONAL_CONNECTOR_ENDPOINTS",
                        ov,
                        nv,
                    )
                )
            else:
                diffs.append(ParityDiff(deck_name, loc, "line_endpoints", "UNEXPLAINED", ov, nv))
            continue

        if key == "arrow_ends":
            if ov is None and shape_type == "arrow":
                diffs.append(
                    ParityDiff(deck_name, loc, "arrow_ends", "ARC_AND_BLOCK_ARROW_GEOM", ov, nv)
                )
                continue
            if isinstance(nv, dict) and isinstance(ov, dict):
                for sk in sorted(set(nv.keys()) | set(ov.keys())):
                    if nv.get(sk) == ov.get(sk):
                        continue
                    cat = (
                        "ADDITIVE_MBS_FIELDS"
                        if (sk in _ADDITIVE_SUBKEYS["arrow_ends"] and sk not in ov)
                        else "UNEXPLAINED"
                    )
                    diffs.append(
                        ParityDiff(deck_name, loc, f"arrow_ends.{sk}", cat, ov.get(sk), nv.get(sk))
                    )
                continue
            diffs.append(ParityDiff(deck_name, loc, "arrow_ends", "UNEXPLAINED", ov, nv))
            continue

        if key == "arc_path":
            if ov is None and (
                preset_geom in ("arc", "curvedConnector3") or shape_type == "arrow"
            ):
                diffs.append(
                    ParityDiff(deck_name, loc, "arc_path", "ARC_AND_BLOCK_ARROW_GEOM", ov, nv)
                )
                continue
            if nv is None and shape_type == "freeform":
                # Closed filled freeform silhouettes are no longer misclassified as open arcs.
                diffs.append(
                    ParityDiff(deck_name, loc, "arc_path", "ARC_AND_BLOCK_ARROW_GEOM", ov, nv)
                )
                continue
            if isinstance(nv, dict) and isinstance(ov, dict):
                for sk in sorted(set(nv.keys()) | set(ov.keys())):
                    if nv.get(sk) == ov.get(sk):
                        continue
                    if sk in _ADDITIVE_SUBKEYS["arc_path"] and sk not in ov:
                        cat = "ADDITIVE_MBS_FIELDS"
                    elif sk in ("from", "to", "curve"):
                        cat = "ARC_AND_BLOCK_ARROW_GEOM"
                    else:
                        cat = "UNEXPLAINED"
                    diffs.append(
                        ParityDiff(deck_name, loc, f"arc_path.{sk}", cat, ov.get(sk), nv.get(sk))
                    )
                continue
            diffs.append(ParityDiff(deck_name, loc, "arc_path", "UNEXPLAINED", ov, nv))
            continue

        # 6. Unified pipeline enhancements on pictures & tables
        if key == "group_id" and ov is None and shape_type in ("picture", "table"):
            cat = "GROUP_TABLE_TRANSFORM" if shape_type == "table" else "UNIFIED_SLIDE_PIPELINE"
            diffs.append(ParityDiff(deck_name, loc, "group_id", cat, ov, nv))
            continue

        if key == "hyperlink" and ov is None and isinstance(nv, dict):
            if nv.get("type") == "url":
                diffs.append(ParityDiff(deck_name, loc, "hyperlink", "ADDITIVE_MBS_FIELDS", ov, nv))
                continue
            if shape_type == "picture":
                diffs.append(
                    ParityDiff(deck_name, loc, "hyperlink", "UNIFIED_SLIDE_PIPELINE", ov, nv)
                )
                continue

        if key == "motion_path" and ov is None and shape_type == "table":
            diffs.append(
                ParityDiff(deck_name, loc, "motion_path", "UNIFIED_SLIDE_PIPELINE", ov, nv)
            )
            continue

        # 7. Tables
        if key == "table" and isinstance(nv, dict) and isinstance(ov, dict):
            diffs.extend(_classify_table_diff(deck_name, loc, nv, ov, ne))
            continue

        # 8. Nested dict fields: font, line, hyperlink, motion_path
        if isinstance(nv, dict) and isinstance(ov, dict):
            for sk in sorted(set(nv.keys()) | set(ov.keys())):
                snv, sov = nv.get(sk), ov.get(sk)
                if snv == sov:
                    continue
                if sk in _ADDITIVE_SUBKEYS.get(key, frozenset()) and sk not in ov:
                    diffs.append(
                        ParityDiff(deck_name, loc, f"{key}.{sk}", "ADDITIVE_MBS_FIELDS", sov, snv)
                    )
                elif key == "font" and sk == "wrap" and snv is True and sov is None:
                    if INLINE_FLOW_TAG_RE.search(ne.get("text", "")):
                        diffs.append(
                            ParityDiff(deck_name, loc, "font.wrap", "INLINE_MARKUP_WRAP", sov, snv)
                        )
                    else:
                        diffs.append(
                            ParityDiff(deck_name, loc, "font.wrap", "UNEXPLAINED", sov, snv)
                        )
                elif key == "font" and sk == "font_name" and sov is None and isinstance(snv, str):
                    diffs.append(
                        ParityDiff(deck_name, loc, "font.font_name", "FONT_NAME_EMIT", sov, snv)
                    )
                elif (
                    key == "font"
                    and sk == "font_size"
                    and isinstance(snv, (int, float))
                    and isinstance(sov, (int, float))
                ):
                    diffs.append(
                        ParityDiff(deck_name, loc, "font.font_size", "UNIFIED_FONT_SCALE", sov, snv)
                    )
                elif (
                    key == "line"
                    and shape_type == "picture"
                    and sk in ("color", "theme_color")
                    and "theme_color" in ov
                    and "color" in nv
                ):
                    # Picture border scheme color resolved cleanly to hex.
                    diffs.append(
                        ParityDiff(
                            deck_name, loc, f"line.{sk}", "UNIFIED_SLIDE_PIPELINE", sov, snv
                        )
                    )
                else:
                    diffs.append(
                        ParityDiff(deck_name, loc, f"{key}.{sk}", "UNEXPLAINED", sov, snv)
                    )
            continue

        # 9. Unified pipeline layout on grouped tables
        if key == "layout" and shape_type == "table" and ne.get("group_id"):
            diffs.append(ParityDiff(deck_name, loc, "layout", "GROUP_TABLE_TRANSFORM", ov, nv))
            continue

        # Anything else is UNEXPLAINED and fails the audit.
        diffs.append(ParityDiff(deck_name, loc, key, "UNEXPLAINED", ov, nv))

    return diffs


def audit_corpus_parity(
    corpus_dir: Path | None = None,
    *,
    tmp_dir: Path | None = None,
    include_mbs_extensions: bool = True,
) -> ParityAuditReport:
    """Run full 22-deck parity comparison against frozen _oracle.py and categorize every diff."""
    from tests.conftest import discover_corpus_pptx, get_corpus_dir

    resolved_dir = corpus_dir if corpus_dir is not None else get_corpus_dir()
    if resolved_dir is None or not resolved_dir.is_dir():
        raise FileNotFoundError(f"Corpus directory not found: {resolved_dir}")
    if not ORACLE_PATH.is_file():
        raise FileNotFoundError(f"Oracle script not present: {ORACLE_PATH}")

    decks = discover_corpus_pptx(resolved_dir)
    oracle_mod = _load_oracle_module()
    service = DeckService()
    report = ParityAuditReport(corpus_dir=resolved_dir, decks_audited=len(decks))

    def _run_in(base_tmp: Path) -> None:
        for deck_path in decks:
            ora_payload, ora_img_dir = _run_oracle_on_deck(
                oracle_mod, deck_path, base_tmp / "oracle" / deck_path.stem
            )
            extract_res = service.extract(deck_path)
            doc = validate_deck_document(extract_res.document.model_dump(mode="python"))
            new_payload = serialize_mbs_json(doc, include_mbs_extensions=include_mbs_extensions)

            deck_rep = DeckParityReport(
                deck_name=deck_path.name,
                slides_count=new_payload["total_slides"],
                linked_slides_count=new_payload["total_linked_slides"],
                custom_shows_count=new_payload["total_custom_shows"],
                assets_count=len(extract_res.assets),
            )

            # 1. Byte-identical media verification
            ora_media = {
                p.name: p.read_bytes()
                for p in ora_img_dir.iterdir()
                if p.is_file() and p.suffix != ".json"
            }
            new_media = {blob.filename: blob.data for blob in extract_res.assets}
            if ora_media != new_media:
                deck_rep.structural_errors.append(
                    f"{deck_path.name}: media mismatch "
                    f"(oracle={sorted(ora_media)}, new={sorted(new_media)})"
                )

            # 2. Hard top-level baseline fields
            for key in (
                "file_path",
                "file_name",
                "total_slides",
                "total_custom_shows",
                "total_linked_slides",
                "source_dimensions",
                "target_canvas",
                "scale_factor",
                "images_folder",
                "custom_shows",
            ):
                if new_payload.get(key) != ora_payload.get(key):
                    deck_rep.structural_errors.append(
                        f"{deck_path.name}: top-level {key} mismatch: "
                        f"new={new_payload.get(key)!r} vs oracle={ora_payload.get(key)!r}"
                    )

            for top_key in sorted(set(new_payload.keys()) - set(ora_payload.keys())):
                cat = "ADDITIVE_MBS_FIELDS" if top_key in _ADDITIVE_TOP_KEYS else "UNEXPLAINED"
                deck_rep.diff_counts[cat] += 1
                report.category_counts[cat] += 1
                if cat == "UNEXPLAINED":
                    diff = ParityDiff(
                        deck_path.name, "$", top_key, cat, None, new_payload.get(top_key)
                    )
                    deck_rep.unexplained_diffs.append(diff)
                    report.unexplained_diffs.append(diff)

            # 3. Slide partition & ordering
            ora_linked_keys = list(ora_payload["linked_slides"].keys())
            new_linked_keys = list(new_payload["linked_slides"].keys())
            if new_linked_keys != ora_linked_keys:
                deck_rep.structural_errors.append(
                    f"{deck_path.name}: linked_slides keys mismatch: "
                    f"new={new_linked_keys} vs oracle={ora_linked_keys}"
                )

            ora_slide_nums = [s["slide_number"] for s in ora_payload["slides"]]
            new_slide_nums = [s["slide_number"] for s in new_payload["slides"]]
            if new_slide_nums != ora_slide_nums:
                deck_rep.structural_errors.append(
                    f"{deck_path.name}: slides numbers mismatch: "
                    f"new={new_slide_nums} vs oracle={ora_slide_nums}"
                )

            def _compare_slide(
                label: str,
                ns: dict[str, Any],
                os_: dict[str, Any],
                *,
                drep: DeckParityReport = deck_rep,
                dname: str = deck_path.name,
            ) -> None:
                for sk in sorted(set(ns.keys()) - set(os_.keys())):
                    cat = "ADDITIVE_MBS_FIELDS" if sk in _ADDITIVE_SLIDE_KEYS else "UNEXPLAINED"
                    drep.diff_counts[cat] += 1
                    report.category_counts[cat] += 1
                    if cat == "UNEXPLAINED":
                        diff = ParityDiff(dname, label, sk, cat, None, ns.get(sk))
                        drep.unexplained_diffs.append(diff)
                        report.unexplained_diffs.append(diff)

                for list_key in ("animation_sequence", "static_content"):
                    n_list = ns.get(list_key, [])
                    o_list = os_.get(list_key, [])
                    if len(n_list) != len(o_list):
                        drep.structural_errors.append(
                            f"{dname} {label}.{list_key}: length mismatch "
                            f"(new={len(n_list)} vs oracle={len(o_list)})"
                        )
                        continue
                    for idx, (ne, oe) in enumerate(zip(n_list, o_list, strict=True)):
                        entry_loc = f"{label}.{list_key}[{idx}]({ne.get('shape_name')})"
                        # Hard invariants on identity/timing/exit fields
                        for hard_key in (
                            "sequence",
                            "kind",
                            "shape_name",
                            "timing",
                            "delay",
                            "exit_effect",
                            "exit_preset_id",
                            "exit_preset_subtype",
                            "static",
                            "image",
                            "description",
                        ):
                            if ne.get(hard_key) != oe.get(hard_key):
                                drep.structural_errors.append(
                                    f"{dname} {entry_loc}: {hard_key} regression "
                                    f"(new={ne.get(hard_key)!r} vs oracle={oe.get(hard_key)!r})"
                                )
                        for diff in _classify_entry_diffs(dname, entry_loc, ne, oe):
                            drep.diff_counts[diff.category] += 1
                            report.category_counts[diff.category] += 1
                            if diff.category == "UNEXPLAINED":
                                drep.unexplained_diffs.append(diff)
                                report.unexplained_diffs.append(diff)

            for ns, os_ in zip(new_payload["slides"], ora_payload["slides"], strict=False):
                _compare_slide(f"slide[{ns['slide_number']}]", ns, os_)

            for lk in ora_linked_keys:
                if lk in new_payload["linked_slides"]:
                    _compare_slide(
                        f"linked[{lk}]",
                        new_payload["linked_slides"][lk],
                        ora_payload["linked_slides"][lk],
                    )

            report.structural_errors.extend(deck_rep.structural_errors)
            report.deck_reports.append(deck_rep)

    if tmp_dir is not None:
        _run_in(tmp_dir)
    else:
        with tempfile.TemporaryDirectory() as td:
            _run_in(Path(td))

    return report


# ---------------------------------------------------------------------------
# Standalone Corpus Invariants (ALWAYS run even after _oracle.py is removed)
# ---------------------------------------------------------------------------


@pytest.mark.parity
def test_corpus_standalone_invariants(corpus_pptx_files: list[Path]) -> None:
    """Every corpus deck extracts cleanly, validates IR schema, and preserves hidden partition."""
    assert len(corpus_pptx_files) >= 20
    service = DeckService()

    for pptx_path in corpus_pptx_files:
        archive = PptxArchive.from_source(pptx_path, load_media_dimensions=False)
        expected_hidden = {str(n) for n in archive.hidden_slide_numbers}
        expected_visible = list(archive.visible_slide_numbers)

        result = service.extract(pptx_path)
        doc = validate_deck_document(result.document.model_dump(mode="json"))

        # No slide-level extraction errors
        error_diags = [d for d in doc.diagnostics if d.severity == "error"]
        assert not error_diags, f"{pptx_path.name} emitted error diagnostics: {error_diags}"

        # Authoritative hidden-slide partition matches XML show="0" verbatim
        assert set(doc.linked_slides.keys()) == expected_hidden
        assert [s.slide_number for s in doc.slides] == expected_visible
        assert doc.total_slides == len(expected_visible)
        assert doc.total_linked_slides == len(expected_hidden)

        # Canvas & serialized payload invariants
        mbs = serialize_mbs_json(doc, include_mbs_extensions=True)
        assert mbs["target_canvas"] == {"width": 960, "height": 540}
        assert mbs["scale_factor"] > 0
        assert "file_path" in mbs
        if str(pptx_path.resolve()).startswith(str(Path.home().resolve())):
            assert mbs["file_path"].startswith("~/")

        # Zero dead unscaled `path` keys anywhere
        all_slides = list(mbs["slides"]) + list(mbs["linked_slides"].values())
        for slide in all_slides:
            for elem in slide.get("animation_sequence", []) + slide.get("static_content", []):
                assert "path" not in elem
                if not elem.get("text"):
                    assert "font" not in elem


@pytest.mark.parity
def test_focal_calibration_exodus_and_physical_spiritual(
    exodus_pptx: Path,
    physical_spiritual_pptx: Path,
) -> None:
    """Verify key calibrated geometry, wrap, motion, and scripture outputs on focal decks."""
    service = DeckService()

    # 14-Exodus.pptx
    exodus_doc = service.extract(exodus_pptx).document
    exodus_mbs = serialize_mbs_json(exodus_doc, include_mbs_extensions=True)
    s1 = exodus_mbs["slides"][0]
    line20 = next(e for e in s1["animation_sequence"] if e["shape_name"] == "Line 20")
    assert line20["line_endpoints"] == {"from": {"x": 359, "y": 142}, "to": {"x": 600, "y": 142}}

    s2 = exodus_mbs["slides"][1]
    salvation = next(
        e for e in s2["animation_sequence"] if e.get("text") == "2<sup>nd</sup> Salvation Story"
    )
    assert salvation.get("is_scripture") is not True
    assert salvation["font"]["font_size"] == 20.0
    assert salvation["font"]["wrap"] is True

    s3 = exodus_mbs["slides"][2]
    ark = next(e for e in s3["animation_sequence"] if e.get("text") == "Ark")
    assert ark["motion_path"]["dx"] == -1
    assert ark["motion_path"]["dy"] == -299
    assert ark["motion_path"]["duration"] == 1000
    up_arrows = [e for e in s3["animation_sequence"] if e["shape_name"].startswith("Up Arrow")]
    assert len(up_arrows) >= 3
    for arrow in up_arrows:
        assert arrow["line_endpoints"]["from"]["y"] > arrow["line_endpoints"]["to"]["y"]
        assert arrow["arrow_ends"]["tailEnd"] == "triangle"

    # Locate stacked scripture highlight overlays resiliently across the deck
    exodus_overlay_slides = [
        sl
        for sl in list(exodus_mbs["slides"]) + list(exodus_mbs["linked_slides"].values())
        if sum(
            1
            for e in sl.get("animation_sequence", []) + sl.get("static_content", [])
            if e.get("scripture", {}).get("overlay_hint")
        )
        >= 2
    ]
    assert len(exodus_overlay_slides) >= 1

    # 02-Physical_Spiritual.pptx
    ps_doc = service.extract(physical_spiritual_pptx).document
    ps_mbs = serialize_mbs_json(ps_doc, include_mbs_extensions=True)
    ps_slides_by_num = {
        sl["slide_number"]: sl
        for sl in list(ps_mbs["slides"]) + list(ps_mbs["linked_slides"].values())
    }
    ps_shows_by_name = {show["name"]: show for show in ps_mbs["custom_shows"].values()}

    ps1 = ps_mbs["slides"][0]
    all_ps1 = ps1["animation_sequence"] + ps1.get("static_content", [])
    line11 = next(e for e in ps1["animation_sequence"] if e["shape_name"] == "Line 11")
    assert line11["line_endpoints"] == {"from": {"x": 192, "y": 54}, "to": {"x": 750, "y": 54}}
    line86 = next(
        e
        for e in ps1["animation_sequence"]
        if e["shape_name"] == "Line 86" and e.get("shape_id") == "7254"
    )
    assert line86["line_endpoints"]["from"]["x"] < line86["line_endpoints"]["to"]["x"]
    assert line86["line_endpoints"]["from"]["y"] > line86["line_endpoints"]["to"]["y"]
    rect157 = next(e for e in ps1["animation_sequence"] if e["shape_name"] == "Rectangle 157")
    assert rect157["entrance_effect"] == "wipe-down"

    # Updated 02-Physical_Spiritual Slide 1 polish checks
    heavens = next(e for e in all_ps1 if e.get("text") == "Heavens")
    earth = next(e for e in all_ps1 if e.get("text") == "Earth")
    assert heavens["font"]["font_size"] == 52.5
    assert heavens["font"]["align"] == "center"
    assert heavens["font"]["word_wrap"] is False
    assert earth["font"]["font_size"] == 52.5
    assert earth["font"]["align"] == "center"
    c2 = next(e for e in all_ps1 if e.get("text") == "c<sup>2</sup>")
    assert c2.get("is_scripture") is not True
    assert c2["font"]["font_size"] == 50.0
    assert c2["font"]["align"] == "center"
    assert c2["font"]["word_wrap"] is False
    first_law = next(
        e for e in all_ps1 if "First Law of Thermodynamics" in (e.get("text") or "")
    )
    assert first_law["font"].get("bold") is None
    assert first_law["font"].get("word_wrap") is None
    assert len(first_law.get("paragraphs", [])) == 2
    assert first_law["paragraphs"][0]["runs"][0]["font_size"] == 11.7
    assert first_law["paragraphs"][0]["runs"][0]["bold"] is True
    assert first_law["paragraphs"][1]["runs"][0]["font_size"] == 10.0
    assert not [e for e in all_ps1 if e.get("preset_geometry") in {"ellipse", "oval"}]

    # Locate 1 Corinthians 15:40-45 & Hebrews 11:1-3 resiliently via custom_shows
    cor_slide = ps_slides_by_num[ps_shows_by_name["1Corinthians15.40"]["slide_numbers"][0]]
    cor_all = cor_slide["animation_sequence"] + cor_slide.get("static_content", [])
    assert any(e.get("text") == "1 Corinthians 15:40-45" for e in cor_all)
    cor_exit = next(e for e in cor_slide["animation_sequence"] if e.get("kind") == "exit")
    assert cor_exit["shape_id"] == "5"
    assert cor_exit["exit_effect"] == "fade"

    heb_slide = ps_slides_by_num[ps_shows_by_name["Hebrews11.1"]["slide_numbers"][0]]
    heb_scripture = next(
        e
        for e in heb_slide["animation_sequence"] + heb_slide.get("static_content", [])
        if e.get("is_scripture")
    )
    assert heb_scripture["scripture"]["version"] == "NKJV"


@pytest.mark.parity
def test_calibration_birthrights_slide1_polish_fixes(corpus_dir: Path) -> None:
    """Verify all 5 polish fixes on 11-Birthrights.pptx Slide 1."""
    birthrights_pptx = corpus_dir / "11-Birthrights.pptx"
    if not birthrights_pptx.is_file():
        pytest.skip(f"Calibration deck not found: {birthrights_pptx}")

    service = DeckService()
    doc = service.extract(birthrights_pptx).document
    mbs = serialize_mbs_json(doc, include_mbs_extensions=True)
    s1 = mbs["slides"][0]
    all_s1 = s1["animation_sequence"] + s1.get("static_content", [])

    # Bug #2: Birthrights title inherits 35.0px bold from master p:titleStyle
    title_el = next(e for e in all_s1 if e.get("text") == "Birthrights")
    assert title_el["font"]["font_size"] == 35.0
    assert title_el["font"]["bold"] is True

    # Bug #1: 1st Adam & 2nd Adam are non-scripture and keep 26.7px bold
    adam1 = next(e for e in all_s1 if "1<sup>st</sup>" in (e.get("text") or ""))
    adam2 = next(e for e in all_s1 if "2<sup>nd" in (e.get("text") or ""))
    for adam in (adam1, adam2):
        assert adam.get("is_scripture") is not True
        assert adam["font"]["font_size"] == 26.7
        assert adam["font"]["bold"] is True

    # Bug #3: Illegitimate Children resolves #F4F4F4 fill via p:style/a:fillRef
    illegit = next(
        e for e in all_s1 if "Illegitimate Children" in (e.get("text") or "")
    )
    assert illegit["fill"] == "#F4F4F4"

    # Bug #4: Mixed-size paragraphs + partial-bold non-leakage
    circumcision = next(
        e
        for e in all_s1
        if "Circumcision" in (e.get("text") or "") and "Jer." in (e.get("text") or "")
    )
    assert circumcision["font"].get("bold") is None
    assert circumcision["paragraphs"][0]["runs"][0]["font_size"] == 23.3
    assert circumcision["paragraphs"][0]["runs"][0]["bold"] is True
    assert circumcision["paragraphs"][1]["runs"][0]["font_size"] == 11.7
    assert circumcision["paragraphs"][1]["runs"][0].get("bold") is None

    fed_woman = next(
        e for e in all_s1 if "Fed by" in (e.get("text") or "") and "Woman" in (e.get("text") or "")
    )
    assert fed_woman["paragraphs"][0]["runs"][0]["font_size"] == 15.0
    assert fed_woman["paragraphs"][1]["runs"][0]["font_size"] == 30.0

    fed_church = next(
        e for e in all_s1 if "Fed by" in (e.get("text") or "") and "Church" in (e.get("text") or "")
    )
    assert fed_church["paragraphs"][0]["runs"][0]["font_size"] == 15.0
    assert fed_church["paragraphs"][1]["runs"][0]["font_size"] == 26.7

    galatians = next(e for e in all_s1 if "Galatians 1:6" in (e.get("text") or ""))
    assert galatians["font"].get("bold") is None
    assert galatians["font"]["align"] == "left"
    assert galatians["font"].get("word_wrap") is None
    assert galatians["paragraphs"][0]["align"] == "left"
    assert galatians["paragraphs"][0]["runs"][0]["font_size"] == 16.7
    assert galatians["paragraphs"][0]["runs"][0]["bold"] is True
    assert galatians["paragraphs"][1]["runs"][0]["font_size"] == 11.7

    # E1 & E2: p:defaultTextStyle align and OOXML wrap="none" preserved via font.word_wrap=False
    assert illegit["font"]["align"] == "left"
    assert illegit["font"]["word_wrap"] is False
    assert adam1["font"]["word_wrap"] is False
    assert circumcision["font"]["word_wrap"] is False
    how_know = next(e for e in all_s1 if e.get("shape_id") == "2091")
    assert how_know["font"]["wrap"] is True
    assert how_know["font"]["word_wrap"] is False

    # Bug #5: ExitEvent emits shape_id (Oval 93 & AutoShape 75) and 0 borderless ghost lines
    exits = [e for e in s1["animation_sequence"] if e.get("kind") == "exit"]
    assert len(exits) == 2
    assert any(e["shape_name"] == "Oval 93" and e.get("shape_id") == "2141" for e in exits)
    assert any(e["shape_name"] == "AutoShape 75" and e.get("shape_id") == "2123" for e in exits)

    ghost_lines = [
        e
        for e in all_s1
        if e.get("line")
        and not (
            e["line"].get("color") or e["line"].get("theme_color") or e["line"].get("dash")
        )
    ]
    assert ghost_lines == []


# ---------------------------------------------------------------------------
# Oracle Parity Regression Radar (runs while tests/parity/_oracle.py exists)
# ---------------------------------------------------------------------------


@pytest.mark.parity
@pytest.mark.skipif(
    not ORACLE_PATH.is_file(),
    reason="tests/parity/_oracle.py removed after Wave 3 parity verification",
)
def test_corpus_parity_against_oracle_zero_unexplained_diffs(
    corpus_dir: Path,
    tmp_path: Path,
) -> None:
    """Audit all corpus decks against _oracle.py with zero structural or unexplained diffs."""
    report = audit_corpus_parity(corpus_dir=corpus_dir, tmp_dir=tmp_path)
    assert report.decks_audited >= 20

    assert not report.structural_errors, (
        "Structural parity regressions detected:\n" + "\n".join(report.structural_errors[:20])
    )
    assert report.unexplained_count == 0, (
        f"Found {report.unexplained_count} UNEXPLAINED diff(s):\n"
        + "\n".join(str(d) for d in report.unexplained_diffs[:25])
    )
