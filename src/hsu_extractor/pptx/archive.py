"""Single-pass pure lxml PPTX archive reader exposing slides, rels, masters, themes, and media."""

from __future__ import annotations

import hashlib
import io
import mimetypes
import posixpath
import re
import zipfile
from collections.abc import Iterator
from dataclasses import dataclass, field
from pathlib import Path
from typing import BinaryIO, Self

from lxml import etree
from PIL import Image

from hsu_extractor.domain.assets import AssetRef, MediaBlob
from hsu_extractor.domain.document import CustomShowDef
from hsu_extractor.pptx.namespaces import (
    REL_TYPE_IMAGE,
    REL_TYPE_SLIDE,
    REL_TYPE_SLIDE_LAYOUT,
    REL_TYPE_SLIDE_MASTER,
    REL_TYPE_THEME,
    XmlElement,
    find,
    findall,
    get_attr,
    qn,
)

PptxSource = Path | str | bytes | BinaryIO

DEFAULT_SLIDE_WIDTH_EMU = 9144000
DEFAULT_SLIDE_HEIGHT_EMU = 6858000

_SLIDE_NUM_RE = re.compile(r"slide(\d+)\.xml$", re.IGNORECASE)
_XML_PARSER = etree.XMLParser(resolve_entities=False, no_network=True, recover=False)


def _parse_xml(xml_bytes: bytes) -> XmlElement:
    """Parse XML bytes securely with entity resolution and network access disabled."""
    return etree.fromstring(xml_bytes, parser=_XML_PARSER)


def _rels_path_for(part_path: str) -> str:
    """Return the OPC relationships part path for a given archive part path."""
    directory, filename = posixpath.split(part_path)
    if directory:
        return f"{directory}/_rels/{filename}.rels"
    return f"_rels/{filename}.rels"


def _resolve_target(part_path: str, target: str, target_mode: str | None) -> str | None:
    """Resolve an internal OPC relationship target relative to its source part path."""
    if target_mode and target_mode.lower() == "external":
        return None
    if not target:
        return None
    if target.startswith("/"):
        return posixpath.normpath(target.lstrip("/"))
    base_dir = posixpath.dirname(part_path)
    return posixpath.normpath(posixpath.join(base_dir, target))


def _parse_relationships(
    part_path: str,
    rels_bytes: bytes | None,
) -> dict[str, Relationship]:
    """Parse an OPC .rels XML payload into a mapping of rId -> Relationship."""
    if not rels_bytes:
        return {}
    root = _parse_xml(rels_bytes)
    rel_tag = qn("rel:Relationship")
    rels: dict[str, Relationship] = {}
    for rel_elem in root.findall(rel_tag):
        r_id = rel_elem.get("Id")
        if not r_id:
            continue
        rel_type = rel_elem.get("Type", "")
        target = rel_elem.get("Target", "")
        target_mode = rel_elem.get("TargetMode")
        resolved_path = _resolve_target(part_path, target, target_mode)
        rels[r_id] = Relationship(
            r_id=r_id,
            rel_type=rel_type,
            target=target,
            target_mode=target_mode,
            resolved_path=resolved_path,
        )
    return rels


def _inspect_image_dimensions(data: bytes) -> tuple[int | None, int | None]:
    """Return (width, height) for raster image payloads, or (None, None) for other media."""
    try:
        with Image.open(io.BytesIO(data)) as img:
            width, height = img.size
            return int(width), int(height)
    except Exception:
        return None, None


def _read_source_bytes(
    source: PptxSource,
    file_name: str | None = None,
) -> tuple[bytes, Path | None, str]:
    """Read raw PPTX bytes from a Path, path string, bytes buffer, or BinaryIO stream."""
    if isinstance(source, (str, Path)):
        path = Path(source)
        data = path.read_bytes()
        resolved_name = file_name or path.name
        return data, path, resolved_name
    if isinstance(source, (bytes, bytearray, memoryview)):
        data = bytes(source)
        return data, None, file_name or "presentation.pptx"
    data = source.read()
    if not isinstance(data, (bytes, bytearray)):
        raise TypeError("BinaryIO source must yield bytes")
    inferred_name = file_name
    if not inferred_name:
        stream_name = getattr(source, "name", None)
        if isinstance(stream_name, str) and stream_name:
            inferred_name = Path(stream_name).name
    return bytes(data), None, inferred_name or "presentation.pptx"


@dataclass(frozen=True)
class Relationship:
    """Single OPC relationship entry parsed from a .rels part."""

    r_id: str
    rel_type: str
    target: str
    target_mode: str | None = None
    resolved_path: str | None = None


@dataclass
class SlideXmlContext:
    """Parsed XML context, visibility, rels, and master/layout/theme links for one slide."""

    slide_number: int
    part_path: str
    rels_path: str
    xml_bytes: bytes
    root: XmlElement
    hidden: bool
    slide_id: int | None = None
    relationships: dict[str, Relationship] = field(default_factory=dict)
    image_rels: dict[str, str] = field(default_factory=dict)
    image_part_rels: dict[str, str] = field(default_factory=dict)
    slide_rels: dict[str, int] = field(default_factory=dict)
    layout_part_path: str | None = None
    layout_root: XmlElement | None = None
    master_part_path: str | None = None
    master_root: XmlElement | None = None
    theme_part_path: str | None = None
    theme_root: XmlElement | None = None
    presentation_root: XmlElement | None = None

    @property
    def xml_text(self) -> str:
        """Decode raw slide XML bytes as UTF-8 text."""
        return self.xml_bytes.decode("utf-8", errors="replace")


class PptxArchive:
    """Single-pass pure lxml OOXML archive reader for PPTX files and binary streams."""

    def __init__(
        self,
        *,
        raw_bytes: bytes,
        source_path: Path | None,
        file_name: str,
        parts: dict[str, bytes],
        presentation_root: XmlElement,
        presentation_rels: dict[str, Relationship],
        slide_width_emu: int,
        slide_height_emu: int,
        slides: list[SlideXmlContext],
        custom_shows: dict[str, CustomShowDef],
        custom_show_slide_numbers: set[int],
        themes: dict[str, XmlElement],
        slide_masters: dict[str, XmlElement],
        slide_master_rels: dict[str, dict[str, Relationship]],
        slide_layouts: dict[str, XmlElement],
        slide_layout_rels: dict[str, dict[str, Relationship]],
        media: dict[str, MediaBlob],
    ) -> None:
        self.raw_bytes = raw_bytes
        self.source_path = source_path
        self.file_name = file_name
        self._parts = parts
        self.part_names: frozenset[str] = frozenset(parts.keys())
        self.presentation_root = presentation_root
        self.presentation_rels = presentation_rels
        self.slide_width_emu = slide_width_emu
        self.slide_height_emu = slide_height_emu
        self.slides = slides
        self.slides_by_number: dict[int, SlideXmlContext] = {
            slide.slide_number: slide for slide in slides
        }
        self.hidden_slide_numbers: set[int] = {
            slide.slide_number for slide in slides if slide.hidden
        }
        self.visible_slide_numbers: list[int] = [
            slide.slide_number for slide in slides if not slide.hidden
        ]
        self.custom_shows = custom_shows
        self.custom_show_slide_numbers = custom_show_slide_numbers
        self.themes = themes
        self.slide_masters = slide_masters
        self.slide_master_rels = slide_master_rels
        self.slide_layouts = slide_layouts
        self.slide_layout_rels = slide_layout_rels
        self.media = media
        self.media_by_filename: dict[str, MediaBlob] = {
            blob.filename: blob for blob in media.values()
        }

    def __enter__(self) -> Self:
        return self

    def __exit__(self, *_exc: object) -> None:
        return None

    @classmethod
    def open(
        cls,
        source: PptxSource,
        *,
        file_name: str | None = None,
        load_media_dimensions: bool = True,
    ) -> PptxArchive:
        """Open and index a PPTX archive in a single zip pass."""
        return cls.from_source(
            source,
            file_name=file_name,
            load_media_dimensions=load_media_dimensions,
        )

    @classmethod
    def from_source(
        cls,
        source: PptxSource,
        *,
        file_name: str | None = None,
        load_media_dimensions: bool = True,
    ) -> PptxArchive:
        """Load a PPTX archive from Path, path string, bytes, or BinaryIO in a single zip pass."""
        raw_bytes, source_path, resolved_name = _read_source_bytes(source, file_name=file_name)

        parts: dict[str, bytes] = {}
        with zipfile.ZipFile(io.BytesIO(raw_bytes), "r") as zf:
            for info in zf.infolist():
                if info.is_dir():
                    continue
                parts[info.filename] = zf.read(info.filename)

        pres_path = "ppt/presentation.xml"
        pres_bytes = parts.get(pres_path)
        if pres_bytes is None:
            raise ValueError("Invalid PPTX archive: missing ppt/presentation.xml")
        presentation_root = _parse_xml(pres_bytes)
        presentation_rels = _parse_relationships(pres_path, parts.get(_rels_path_for(pres_path)))

        # Slide dimensions in EMU
        slide_width_emu = DEFAULT_SLIDE_WIDTH_EMU
        slide_height_emu = DEFAULT_SLIDE_HEIGHT_EMU
        sld_sz = find(presentation_root, "p:sldSz")
        if sld_sz is not None:
            cx_attr = sld_sz.get("cx")
            cy_attr = sld_sz.get("cy")
            if cx_attr:
                slide_width_emu = int(cx_attr)
            if cy_attr:
                slide_height_emu = int(cy_attr)

        # Parse themes, slide masters, and slide layouts
        themes: dict[str, XmlElement] = {}
        slide_masters: dict[str, XmlElement] = {}
        slide_master_rels: dict[str, dict[str, Relationship]] = {}
        slide_layouts: dict[str, XmlElement] = {}
        slide_layout_rels: dict[str, dict[str, Relationship]] = {}

        for name, data in parts.items():
            if name.startswith("ppt/theme/") and name.endswith(".xml"):
                themes[name] = _parse_xml(data)
            elif name.startswith("ppt/slideMasters/") and name.endswith(".xml"):
                slide_masters[name] = _parse_xml(data)
                slide_master_rels[name] = _parse_relationships(
                    name, parts.get(_rels_path_for(name))
                )
            elif name.startswith("ppt/slideLayouts/") and name.endswith(".xml"):
                slide_layouts[name] = _parse_xml(data)
                slide_layout_rels[name] = _parse_relationships(
                    name, parts.get(_rels_path_for(name))
                )

        # Resolve ordered slide parts from p:sldIdLst (fallback to sorted ppt/slides/slide*.xml)
        ordered_slide_entries: list[tuple[str, int | None]] = []
        sld_id_lst = find(presentation_root, "p:sldIdLst")
        if sld_id_lst is not None:
            for sld_id_elem in findall(sld_id_lst, "p:sldId"):
                r_id = get_attr(sld_id_elem, "r:id")
                sid_attr = sld_id_elem.get("id")
                slide_id_val = int(sid_attr) if sid_attr and sid_attr.isdigit() else None
                if r_id and r_id in presentation_rels:
                    resolved = presentation_rels[r_id].resolved_path
                    if resolved and resolved in parts:
                        ordered_slide_entries.append((resolved, slide_id_val))

        if not ordered_slide_entries:
            fallback_parts = sorted(
                (p for p in parts if p.startswith("ppt/slides/slide") and p.endswith(".xml")),
                key=lambda p: (
                    int(m.group(1)) if (m := _SLIDE_NUM_RE.search(p)) else 0,
                    p,
                ),
            )
            ordered_slide_entries = [(p, None) for p in fallback_parts]

        part_path_to_slide_num: dict[str, int] = {
            part_path: idx for idx, (part_path, _) in enumerate(ordered_slide_entries, start=1)
        }
        rid_to_slide_num: dict[str, int] = {}
        for r_id, rel in presentation_rels.items():
            if rel.resolved_path and rel.resolved_path in part_path_to_slide_num:
                rid_to_slide_num[r_id] = part_path_to_slide_num[rel.resolved_path]

        # Parse custom shows from presentation.xml
        custom_shows: dict[str, CustomShowDef] = {}
        custom_show_slide_numbers: set[int] = set()
        for cust_show in findall(presentation_root, ".//p:custShow"):
            show_id_attr = cust_show.get("id")
            if show_id_attr is None:
                continue
            try:
                show_id_int = int(show_id_attr)
            except ValueError:
                continue
            show_name = cust_show.get("name", "")
            slide_numbers: list[int] = []
            for sld_ref in findall(cust_show, ".//p:sld"):
                r_id = get_attr(sld_ref, "r:id")
                if r_id and r_id in rid_to_slide_num:
                    slide_num = rid_to_slide_num[r_id]
                    slide_numbers.append(slide_num)
                    custom_show_slide_numbers.add(slide_num)
            custom_shows[str(show_id_int)] = CustomShowDef(
                id=show_id_int,
                name=show_name,
                slide_numbers=slide_numbers,
            )

        # Parse media assets
        media: dict[str, MediaBlob] = {}
        for part_name in sorted(parts.keys()):
            if not part_name.startswith("ppt/media/"):
                continue
            blob_bytes = parts[part_name]
            filename = posixpath.basename(part_name)
            media_path = part_name.removeprefix("ppt/")
            mime_type, _ = mimetypes.guess_type(filename)
            digest = hashlib.sha256(blob_bytes).hexdigest()
            width, height = (
                _inspect_image_dimensions(blob_bytes) if load_media_dimensions else (None, None)
            )
            asset_ref = AssetRef(
                id=filename,
                filename=filename,
                media_path=media_path,
                mime_type=mime_type,
                byte_size=len(blob_bytes),
                sha256=digest,
                width=width,
                height=height,
            )
            media[media_path] = MediaBlob(ref=asset_ref, data=blob_bytes)

        # Build per-slide contexts
        default_theme_path = "ppt/theme/theme1.xml" if "ppt/theme/theme1.xml" in themes else None
        if default_theme_path is None and themes:
            default_theme_path = sorted(themes.keys())[0]

        slides: list[SlideXmlContext] = []
        for slide_num, (part_path, slide_id_val) in enumerate(ordered_slide_entries, start=1):
            xml_bytes = parts[part_path]
            root = _parse_xml(xml_bytes)
            hidden = root.get("show", "1") == "0"
            rels_path = _rels_path_for(part_path)
            relationships = _parse_relationships(part_path, parts.get(rels_path))

            image_rels: dict[str, str] = {}
            image_part_rels: dict[str, str] = {}
            slide_rels: dict[str, int] = {}
            layout_part_path: str | None = None

            for r_id, rel in relationships.items():
                if rel.rel_type == REL_TYPE_IMAGE or "image" in rel.rel_type:
                    filename = posixpath.basename(rel.target)
                    if filename:
                        image_rels[r_id] = filename
                    if rel.resolved_path:
                        image_part_rels[r_id] = rel.resolved_path
                elif rel.rel_type == REL_TYPE_SLIDE or rel.rel_type.endswith("/slide"):
                    if rel.resolved_path and rel.resolved_path in part_path_to_slide_num:
                        slide_rels[r_id] = part_path_to_slide_num[rel.resolved_path]
                    else:
                        match = _SLIDE_NUM_RE.search(rel.target)
                        if match:
                            slide_rels[r_id] = int(match.group(1))
                elif (
                    rel.rel_type == REL_TYPE_SLIDE_LAYOUT or rel.rel_type.endswith("/slideLayout")
                ) and rel.resolved_path:
                    layout_part_path = rel.resolved_path

            layout_root = slide_layouts.get(layout_part_path) if layout_part_path else None
            master_part_path: str | None = None
            if layout_part_path and layout_part_path in slide_layout_rels:
                for rel in slide_layout_rels[layout_part_path].values():
                    if (
                        rel.rel_type == REL_TYPE_SLIDE_MASTER
                        or rel.rel_type.endswith("/slideMaster")
                    ) and rel.resolved_path:
                        master_part_path = rel.resolved_path
                        break
            master_root = slide_masters.get(master_part_path) if master_part_path else None

            theme_part_path = default_theme_path
            if master_part_path and master_part_path in slide_master_rels:
                for rel in slide_master_rels[master_part_path].values():
                    if (
                        rel.rel_type == REL_TYPE_THEME or rel.rel_type.endswith("/theme")
                    ) and rel.resolved_path in themes:
                        theme_part_path = rel.resolved_path
                        break
            theme_root = themes.get(theme_part_path) if theme_part_path else None

            slides.append(
                SlideXmlContext(
                    slide_number=slide_num,
                    part_path=part_path,
                    rels_path=rels_path,
                    xml_bytes=xml_bytes,
                    root=root,
                    hidden=hidden,
                    slide_id=slide_id_val,
                    relationships=relationships,
                    image_rels=image_rels,
                    image_part_rels=image_part_rels,
                    slide_rels=slide_rels,
                    layout_part_path=layout_part_path,
                    layout_root=layout_root,
                    master_part_path=master_part_path,
                    master_root=master_root,
                    theme_part_path=theme_part_path,
                    theme_root=theme_root,
                    presentation_root=presentation_root,
                )
            )

        return cls(
            raw_bytes=raw_bytes,
            source_path=source_path,
            file_name=resolved_name,
            parts=parts,
            presentation_root=presentation_root,
            presentation_rels=presentation_rels,
            slide_width_emu=slide_width_emu,
            slide_height_emu=slide_height_emu,
            slides=slides,
            custom_shows=custom_shows,
            custom_show_slide_numbers=custom_show_slide_numbers,
            themes=themes,
            slide_masters=slide_masters,
            slide_master_rels=slide_master_rels,
            slide_layouts=slide_layouts,
            slide_layout_rels=slide_layout_rels,
            media=media,
        )

    @property
    def theme_root(self) -> XmlElement | None:
        """Return the primary presentation theme XML root (typically ppt/theme/theme1.xml)."""
        if "ppt/theme/theme1.xml" in self.themes:
            return self.themes["ppt/theme/theme1.xml"]
        if self.themes:
            return self.themes[sorted(self.themes.keys())[0]]
        return None

    @property
    def total_slide_count(self) -> int:
        """Return the total number of slides (visible and hidden) in the archive."""
        return len(self.slides)

    def get_slide(self, slide_number: int) -> SlideXmlContext:
        """Return the SlideXmlContext for a 1-indexed slide number."""
        return self.slides_by_number[slide_number]

    def iter_visible_slides(self) -> Iterator[SlideXmlContext]:
        """Yield visible (non-hidden) slides in presentation order."""
        for slide in self.slides:
            if not slide.hidden:
                yield slide

    def iter_hidden_slides(self) -> Iterator[SlideXmlContext]:
        """Yield hidden (linked/drill) slides in presentation order."""
        for slide in self.slides:
            if slide.hidden:
                yield slide

    def has_part(self, part_path: str) -> bool:
        """Return True if the archive contains the given OPC part path."""
        return part_path in self._parts

    def read_part(self, part_path: str) -> bytes | None:
        """Return raw bytes for an OPC part path, or None if absent."""
        return self._parts.get(part_path)

    def parse_xml_part(self, part_path: str) -> XmlElement | None:
        """Parse an XML OPC part into an lxml Element, or return None if absent."""
        data = self._parts.get(part_path)
        return _parse_xml(data) if data is not None else None

    def list_media_blobs(self) -> list[MediaBlob]:
        """Return all extracted media blobs in deterministic media_path order."""
        return [self.media[key] for key in sorted(self.media.keys())]

    def list_asset_refs(self) -> list[AssetRef]:
        """Return serializable AssetRef metadata for all media parts in deterministic order."""
        return [self.media[key].ref for key in sorted(self.media.keys())]

    def get_asset_ref(self, filename: str) -> AssetRef | None:
        """Look up AssetRef metadata by base filename."""
        blob = self.media_by_filename.get(filename)
        return blob.ref if blob is not None else None
