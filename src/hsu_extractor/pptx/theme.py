"""Pure lxml OOXML theme color scheme parser, color math, slide backgrounds, and transitions."""

from __future__ import annotations

import colorsys
from collections.abc import Callable
from dataclasses import dataclass, field

from hsu_extractor.domain.assets import AssetRef
from hsu_extractor.domain.document import SlideBackground
from hsu_extractor.domain.styles import AnimationPreset, ColorValue, SlideTransition
from hsu_extractor.pptx.archive import PptxArchive, SlideXmlContext
from hsu_extractor.pptx.namespaces import (
    XmlElement,
    elem_find_child,
    find,
    findall,
    get_attr,
    local_name,
)

# Standard DrawingML color scheme slots mapped to MSO_THEME_COLOR string keys.
_SCHEME_SLOTS: tuple[tuple[str, str, int], ...] = (
    ("dk1", "TEXT_1", 13),
    ("lt1", "BACKGROUND_1", 14),
    ("dk2", "TEXT_2", 15),
    ("lt2", "BACKGROUND_2", 16),
    ("accent1", "ACCENT_1", 5),
    ("accent2", "ACCENT_2", 6),
    ("accent3", "ACCENT_3", 7),
    ("accent4", "ACCENT_4", 8),
    ("accent5", "ACCENT_5", 9),
    ("accent6", "ACCENT_6", 10),
    ("hlink", "HYPERLINK", 11),
    ("folHlink", "FOLLOWED_HYPERLINK", 12),
)

_DEFAULT_ALIASES: dict[str, str] = {
    "tx1": "dk1",
    "bg1": "lt1",
    "tx2": "dk2",
    "bg2": "lt2",
}

_SCHEME_TO_MSO_KEY: dict[str, str] = {
    **{slot: f"{mso_name} ({mso_idx})" for slot, mso_name, mso_idx in _SCHEME_SLOTS},
    "tx1": "TEXT_1 (13)",
    "bg1": "BACKGROUND_1 (14)",
    "tx2": "TEXT_2 (15)",
    "bg2": "BACKGROUND_2 (16)",
}

_MSO_KEY_TO_SCHEME: dict[str, str] = {
    f"{mso_name} ({mso_idx})": slot for slot, mso_name, mso_idx in _SCHEME_SLOTS
}

_SYS_COLOR_FALLBACKS: dict[str, str] = {
    "windowText": "#000000",
    "window": "#FFFFFF",
    "btnText": "#000000",
    "btnFace": "#F0F0F0",
    "highlight": "#0078D7",
    "highlightText": "#FFFFFF",
    "grayText": "#6D6D6D",
}

# DrawingML preset color names (ECMA-376 ST_PresetColorVal).
PRESET_COLORS: dict[str, str] = {
    "aliceBlue": "#F0F8FF",
    "antiqueWhite": "#FAEBD7",
    "aqua": "#00FFFF",
    "aquamarine": "#7FFFD4",
    "azure": "#F0FFFF",
    "beige": "#F5F5DC",
    "bisque": "#FFE4C4",
    "black": "#000000",
    "blanchedAlmond": "#FFEBCD",
    "blue": "#0000FF",
    "blueViolet": "#8A2BE2",
    "brown": "#A52A2A",
    "burlyWood": "#DEB887",
    "cadetBlue": "#5F9EA0",
    "chartreuse": "#7FFF00",
    "chocolate": "#D2691E",
    "coral": "#FF7F50",
    "cornflowerBlue": "#6495ED",
    "cornsilk": "#FFF8DC",
    "crimson": "#DC143C",
    "cyan": "#00FFFF",
    "dkBlue": "#00008B",
    "dkCyan": "#008B8B",
    "dkGoldenrod": "#B8860B",
    "dkGray": "#A9A9A9",
    "dkGrey": "#A9A9A9",
    "dkGreen": "#006400",
    "dkKhaki": "#BDB76B",
    "dkMagenta": "#8B008B",
    "dkOliveGreen": "#556B2F",
    "dkOrange": "#FF8C00",
    "dkOrchid": "#9932CC",
    "dkRed": "#8B0000",
    "dkSalmon": "#E9967A",
    "dkSeaGreen": "#8FBC8F",
    "dkSlateBlue": "#483D8B",
    "dkSlateGray": "#2F4F4F",
    "dkSlateGrey": "#2F4F4F",
    "dkTurquoise": "#00CED1",
    "dkViolet": "#9400D3",
    "deepPink": "#FF1493",
    "deepSkyBlue": "#00BFFF",
    "dimGray": "#696969",
    "dimGrey": "#696969",
    "dodgerBlue": "#1E90FF",
    "firebrick": "#B22222",
    "floralWhite": "#FFFAF0",
    "forestGreen": "#228B22",
    "fuchsia": "#FF00FF",
    "gainsboro": "#DCDCDC",
    "ghostWhite": "#F8F8FF",
    "gold": "#FFD700",
    "goldenrod": "#DAA520",
    "gray": "#808080",
    "grey": "#808080",
    "green": "#008000",
    "greenYellow": "#ADFF2F",
    "honeydew": "#F0FFF0",
    "hotPink": "#FF69B4",
    "indianRed": "#CD5C5C",
    "indigo": "#4B0082",
    "ivory": "#FFFFF0",
    "khaki": "#F0E68C",
    "lavender": "#E6E6FA",
    "lavenderBlush": "#FFF0F5",
    "lawnGreen": "#7CFC00",
    "lemonChiffon": "#FFFACD",
    "ltBlue": "#ADD8E6",
    "ltCoral": "#F08080",
    "ltCyan": "#E0FFFF",
    "ltGoldenrodYellow": "#FAFAD2",
    "ltGray": "#D3D3D3",
    "ltGrey": "#D3D3D3",
    "ltGreen": "#90EE90",
    "ltPink": "#FFB6C1",
    "ltSalmon": "#FFA07A",
    "ltSeaGreen": "#20B2AA",
    "ltSkyBlue": "#87CEFA",
    "ltSlateGray": "#778899",
    "ltSlateGrey": "#778899",
    "ltSteelBlue": "#B0C4DE",
    "ltYellow": "#FFFFE0",
    "lime": "#00FF00",
    "limeGreen": "#32CD32",
    "linen": "#FAF0E6",
    "magenta": "#FF00FF",
    "maroon": "#800000",
    "medAquamarine": "#66CDAA",
    "medBlue": "#0000CD",
    "medOrchid": "#BA55D3",
    "medPurple": "#9370DB",
    "medSeaGreen": "#3CB371",
    "medSlateBlue": "#7B68EE",
    "medSpringGreen": "#00FA9A",
    "medTurquoise": "#48D1CC",
    "medVioletRed": "#C71585",
    "midnightBlue": "#191970",
    "mintCream": "#F5FFFA",
    "mistyRose": "#FFE4E1",
    "moccasin": "#FFE4B5",
    "navajoWhite": "#FFDEAD",
    "navy": "#000080",
    "oldLace": "#FDF5E6",
    "olive": "#808000",
    "oliveDrab": "#6B8E23",
    "orange": "#FFA500",
    "orangeRed": "#FF4500",
    "orchid": "#DA70D6",
    "paleGoldenrod": "#EEE8AA",
    "paleGreen": "#98FB98",
    "paleTurquoise": "#AFEEEE",
    "paleVioletRed": "#DB7093",
    "papayaWhip": "#FFEFD5",
    "peachPuff": "#FFDAB9",
    "peru": "#CD853F",
    "pink": "#FFC0CB",
    "plum": "#DDA0DD",
    "powderBlue": "#B0E0E6",
    "purple": "#800080",
    "red": "#FF0000",
    "rosyBrown": "#BC8F8F",
    "royalBlue": "#4169E1",
    "saddleBrown": "#8B4513",
    "salmon": "#FA8072",
    "sandyBrown": "#F4A460",
    "seaGreen": "#2E8B57",
    "seaShell": "#FFF5EE",
    "sienna": "#A0522D",
    "silver": "#C0C0C0",
    "skyBlue": "#87CEEB",
    "slateBlue": "#6A5ACD",
    "slateGray": "#708090",
    "slateGrey": "#708090",
    "snow": "#FFFAFA",
    "springGreen": "#00FF7F",
    "steelBlue": "#4682B4",
    "tan": "#D2B48C",
    "teal": "#008080",
    "thistle": "#D8BFD8",
    "tomato": "#FF6347",
    "turquoise": "#40E0D0",
    "violet": "#EE82EE",
    "wheat": "#F5DEB3",
    "white": "#FFFFFF",
    "whiteSmoke": "#F5F5F5",
    "yellow": "#FFFF00",
    "yellowGreen": "#9ACD32",
}

_SPEED_TO_DURATION_MS: dict[str, int] = {
    "fast": 300,
    "med": 500,
    "slow": 1000,
}

_DIR_TO_SUFFIX: dict[str, str] = {
    "l": "left",
    "r": "right",
    "u": "up",
    "d": "down",
}


def _normalize_hex(raw: str) -> str:
    """Normalize a 6-digit hex color string to uppercase '#RRGGBB'."""
    cleaned = raw.strip().lstrip("#").upper()
    if len(cleaned) == 3:
        cleaned = "".join(ch * 2 for ch in cleaned)
    return f"#{cleaned}"


def _hex_to_rgb_unit(hex_color: str) -> tuple[float, float, float]:
    """Parse '#RRGGBB' into normalized (r, g, b) floats in [0.0, 1.0]."""
    cleaned = hex_color.lstrip("#")
    r = int(cleaned[0:2], 16) / 255.0
    g = int(cleaned[2:4], 16) / 255.0
    b = int(cleaned[4:6], 16) / 255.0
    return r, g, b


def _rgb_unit_to_hex(r: float, g: float, b: float) -> str:
    """Format normalized (r, g, b) floats in [0.0, 1.0] to uppercase '#RRGGBB'."""
    ri = max(0, min(255, round(r * 255.0)))
    gi = max(0, min(255, round(g * 255.0)))
    bi = max(0, min(255, round(b * 255.0)))
    return f"#{ri:02X}{gi:02X}{bi:02X}"


def _parse_percentage_factor(raw_val: str | None) -> float | None:
    """Parse OOXML ST_PositiveFixedPercentage / ST_Percentage (100000 = 1.0)."""
    if raw_val is None:
        return None
    text = raw_val.strip()
    if not text:
        return None
    if text.endswith("%"):
        try:
            return float(text[:-1]) / 100.0
        except ValueError:
            return None
    try:
        return int(text) / 100000.0
    except ValueError:
        return None


def apply_color_modifiers(
    base_hex: str,
    modifiers: list[tuple[str, float]],
) -> tuple[str, float | None]:
    """Apply OOXML color modifiers (`lumMod`, `lumOff`, `tint`, `shade`, `alpha`) in order.

    Returns `(resolved_hex, opacity)` where `opacity` is None unless an `alpha` modifier appears.
    """
    r, g, b = _hex_to_rgb_unit(base_hex)
    opacity: float | None = None

    for mod_name, factor in modifiers:
        if mod_name == "lumMod":
            h, lum, s = colorsys.rgb_to_hls(r, g, b)
            lum = max(0.0, min(1.0, lum * factor))
            r, g, b = colorsys.hls_to_rgb(h, lum, s)
        elif mod_name == "lumOff":
            h, lum, s = colorsys.rgb_to_hls(r, g, b)
            lum = max(0.0, min(1.0, lum + factor))
            r, g, b = colorsys.hls_to_rgb(h, lum, s)
        elif mod_name == "tint":
            f = max(0.0, min(1.0, factor))
            r = r * f + (1.0 - f)
            g = g * f + (1.0 - f)
            b = b * f + (1.0 - f)
        elif mod_name == "shade":
            f = max(0.0, min(1.0, factor))
            r = r * f
            g = g * f
            b = b * f
        elif mod_name == "alpha":
            opacity = round(max(0.0, min(1.0, factor)), 4)

    return _rgb_unit_to_hex(r, g, b), opacity


@dataclass(frozen=True)
class ThemeColorMap:
    """Canonical OOXML scheme color table with MSO theme key lookup support."""

    scheme_colors: dict[str, str] = field(default_factory=dict)
    mso_colors: dict[str, str] = field(default_factory=dict)

    def resolve(self, key: str | None) -> str | None:
        """Resolve an OOXML scheme key (`tx1`, `dk1`, `accent1`) or MSO key (`TEXT_1 (13)`)."""
        if not key:
            return None
        if key in self.scheme_colors:
            return self.scheme_colors[key]
        if key in self.mso_colors:
            return self.mso_colors[key]
        mapped_scheme = _MSO_KEY_TO_SCHEME.get(key)
        if mapped_scheme and mapped_scheme in self.scheme_colors:
            return self.scheme_colors[mapped_scheme]
        return None

    def resolve_or_default(self, key: str | None, default: str = "#000000") -> str:
        """Resolve a scheme or MSO theme color key, returning `default` when absent."""
        return self.resolve(key) or default

    def to_mso_dict(self) -> dict[str, str]:
        """Return a copy of the MSO-keyed theme color mapping (`TEXT_1 (13)` -> `#RRGGBB`)."""
        return dict(self.mso_colors)

    @classmethod
    def from_mapping(cls, mapping: dict[str, str]) -> ThemeColorMap:
        """Build a ThemeColorMap from either scheme-keyed or MSO-keyed color mappings."""
        scheme_colors: dict[str, str] = {}
        mso_colors: dict[str, str] = {}
        for key, value in mapping.items():
            norm = _normalize_hex(value)
            if key in _MSO_KEY_TO_SCHEME:
                mso_colors[key] = norm
                scheme_colors[_MSO_KEY_TO_SCHEME[key]] = norm
            else:
                scheme_colors[key] = norm
                mso_key = _SCHEME_TO_MSO_KEY.get(key)
                if mso_key:
                    mso_colors[mso_key] = norm
        for alias, target in _DEFAULT_ALIASES.items():
            if alias not in scheme_colors and target in scheme_colors:
                scheme_colors[alias] = scheme_colors[target]
        return cls(scheme_colors=scheme_colors, mso_colors=mso_colors)


def parse_theme_colors(
    theme_root: XmlElement | None,
    *,
    clr_map_elem: XmlElement | None = None,
) -> ThemeColorMap:
    """Parse `a:clrScheme` from `theme1.xml` into a canonical ThemeColorMap."""
    if theme_root is None:
        return ThemeColorMap()

    clr_scheme = find(theme_root, ".//a:clrScheme")
    if clr_scheme is None:
        return ThemeColorMap()

    scheme_colors: dict[str, str] = {}
    mso_colors: dict[str, str] = {}

    for slot, mso_name, mso_idx in _SCHEME_SLOTS:
        slot_elem = elem_find_child(clr_scheme, f"a:{slot}")
        if slot_elem is None:
            continue
        hex_val: str | None = None
        srgb = find(slot_elem, ".//a:srgbClr")
        if srgb is not None and srgb.get("val"):
            hex_val = _normalize_hex(srgb.get("val", ""))
        else:
            sys_clr = find(slot_elem, ".//a:sysClr")
            if sys_clr is not None:
                last_clr = sys_clr.get("lastClr")
                if last_clr:
                    hex_val = _normalize_hex(last_clr)
                else:
                    sys_val = sys_clr.get("val", "")
                    hex_val = _SYS_COLOR_FALLBACKS.get(sys_val)
        if hex_val:
            scheme_colors[slot] = hex_val
            mso_colors[f"{mso_name} ({mso_idx})"] = hex_val

    # Populate tx1/bg1/tx2/bg2 aliases, honoring optional p:clrMap overrides.
    alias_targets = dict(_DEFAULT_ALIASES)
    if clr_map_elem is not None:
        for alias in ("tx1", "bg1", "tx2", "bg2"):
            mapped = clr_map_elem.get(alias)
            if mapped:
                alias_targets[alias] = mapped

    for alias, target in alias_targets.items():
        if target in scheme_colors:
            scheme_colors[alias] = scheme_colors[target]
            mso_key = _SCHEME_TO_MSO_KEY.get(alias)
            if mso_key:
                mso_colors[mso_key] = scheme_colors[target]

    return ThemeColorMap(scheme_colors=scheme_colors, mso_colors=mso_colors)


def extract_theme_colors_from_archive(archive: PptxArchive) -> ThemeColorMap:
    """Extract the primary presentation ThemeColorMap from an open PptxArchive."""
    clr_map: XmlElement | None = None
    if archive.slide_masters:
        first_master = archive.slide_masters[sorted(archive.slide_masters.keys())[0]]
        clr_map = find(first_master, "p:clrMap")
    return parse_theme_colors(archive.theme_root, clr_map_elem=clr_map)


def resolve_color_element(
    color_elem: XmlElement | None,
    theme_map: ThemeColorMap | dict[str, str] | None = None,
    *,
    apply_modifiers: bool = True,
) -> ColorValue | None:
    """Resolve an OOXML color node (`a:srgbClr`, `a:schemeClr`, `a:prstClr`, `a:sysClr`)."""
    if color_elem is None:
        return None

    theme_lookup = (
        theme_map
        if isinstance(theme_map, ThemeColorMap)
        else ThemeColorMap.from_mapping(theme_map)
        if isinstance(theme_map, dict)
        else None
    )

    tag = local_name(color_elem)
    base_hex: str | None = None
    theme_color_ref: str | None = None

    if tag == "srgbClr":
        val = color_elem.get("val")
        if val:
            base_hex = _normalize_hex(val)
    elif tag == "schemeClr":
        scheme_val = color_elem.get("val")
        if scheme_val:
            theme_color_ref = scheme_val
            if theme_lookup is not None:
                base_hex = theme_lookup.resolve(scheme_val)
    elif tag == "prstClr":
        prst_val = color_elem.get("val")
        if prst_val:
            base_hex = PRESET_COLORS.get(prst_val)
    elif tag == "sysClr":
        last_clr = color_elem.get("lastClr")
        if last_clr:
            base_hex = _normalize_hex(last_clr)
        else:
            base_hex = _SYS_COLOR_FALLBACKS.get(color_elem.get("val", ""))
    else:
        return None

    modifiers: list[tuple[str, float]] = []
    for child in color_elem:
        mod_name = local_name(child)
        if mod_name in ("lumMod", "lumOff", "tint", "shade", "alpha"):
            factor = _parse_percentage_factor(child.get("val"))
            if factor is not None:
                modifiers.append((mod_name, factor))

    opacity: float | None = None
    resolved_hex = base_hex
    if resolved_hex is not None and modifiers:
        if apply_modifiers:
            resolved_hex, opacity = apply_color_modifiers(resolved_hex, modifiers)
        else:
            for mod_name, factor in modifiers:
                if mod_name == "alpha":
                    opacity = round(max(0.0, min(1.0, factor)), 4)

    if resolved_hex is None and theme_color_ref is None:
        return None

    return ColorValue(
        hex=resolved_hex,
        theme_color=theme_color_ref,
        opacity=opacity,
    )


_EXPLICIT_FILL_TAGS: tuple[str, ...] = (
    "a:solidFill",
    "a:gradFill",
    "a:blipFill",
    "a:pattFill",
    "a:grpFill",
    "a:noFill",
)


def resolve_fill_color(
    fill_parent: XmlElement | None,
    theme_map: ThemeColorMap | dict[str, str] | None = None,
    *,
    apply_modifiers: bool = True,
) -> ColorValue | None:
    """Resolve the first color child inside an `a:solidFill`, `a:gs`, `p:bgRef`, or `a:fillRef`."""
    if fill_parent is None:
        return None
    for child_tag in ("a:srgbClr", "a:schemeClr", "a:prstClr", "a:sysClr"):
        color_elem = elem_find_child(fill_parent, child_tag)
        if color_elem is not None:
            return resolve_color_element(
                color_elem,
                theme_map,
                apply_modifiers=apply_modifiers,
            )
    return None


def resolve_shape_fill_color(
    shape_elem: XmlElement | None,
    theme_map: ThemeColorMap | dict[str, str] | None = None,
    *,
    apply_modifiers: bool = True,
) -> ColorValue | None:
    """Resolve a shape's solid fill from `p:spPr/a:solidFill` or `p:style/a:fillRef` fallback.

    Respects explicit `p:spPr/a:noFill` and non-solid fill definitions without falling back to
    `p:style/a:fillRef`, and ignores `a:fillRef` nodes with `idx="0"`.
    """
    if shape_elem is None:
        return None

    sp_pr = elem_find_child(shape_elem, "p:spPr")
    if sp_pr is not None:
        solid_fill = elem_find_child(sp_pr, "a:solidFill")
        if solid_fill is not None:
            return resolve_fill_color(
                solid_fill,
                theme_map,
                apply_modifiers=apply_modifiers,
            )
        for fill_tag in _EXPLICIT_FILL_TAGS:
            if elem_find_child(sp_pr, fill_tag) is not None:
                return None

    fill_ref = find(shape_elem, "p:style/a:fillRef")
    if fill_ref is None:
        return None
    idx = (fill_ref.get("idx") or "0").strip()
    if not idx or idx == "0":
        return None

    return resolve_fill_color(
        fill_ref,
        theme_map,
        apply_modifiers=apply_modifiers,
    )


def _extract_bg_from_root(
    xml_root: XmlElement,
    image_rels: dict[str, str],
    theme_map: ThemeColorMap | dict[str, str] | None,
    asset_lookup: Callable[[str], AssetRef | None] | None,
) -> SlideBackground | None:
    """Extract SlideBackground from `p:cSld/p:bg` on a single slide, layout, or master root."""
    bg = find(xml_root, "p:cSld/p:bg")
    if bg is None:
        return None

    bg_pr = elem_find_child(bg, "p:bgPr")
    if bg_pr is not None:
        # Solid color fill
        solid_fill = elem_find_child(bg_pr, "a:solidFill")
        if solid_fill is not None:
            cv = resolve_fill_color(solid_fill, theme_map)
            if cv is not None:
                return SlideBackground(fill=cv.hex, fill_color=cv)

        # Picture / blip background fill
        blip_fill = elem_find_child(bg_pr, "a:blipFill")
        if blip_fill is not None:
            blip = elem_find_child(blip_fill, "a:blip")
            r_embed = get_attr(blip, "r:embed") if blip is not None else None
            if r_embed and r_embed in image_rels:
                filename = image_rels[r_embed]
                asset_ref = asset_lookup(filename) if asset_lookup is not None else None
                fit = "contain" if elem_find_child(blip_fill, "a:tile") is not None else "cover"
                return SlideBackground(
                    image=filename,
                    image_ref=asset_ref,
                    fit=fit,
                )

        # Gradient fill: resolve primary stop color as fallback fill
        grad_fill = elem_find_child(bg_pr, "a:gradFill")
        if grad_fill is not None:
            stops = findall(grad_fill, "a:gsLst/a:gs")
            if stops:
                cv = resolve_fill_color(stops[0], theme_map)
                if cv is not None:
                    return SlideBackground(fill=cv.hex, fill_color=cv)

    # Style-matrix theme reference background (p:bgRef)
    bg_ref = elem_find_child(bg, "p:bgRef")
    if bg_ref is not None:
        cv = resolve_fill_color(bg_ref, theme_map)
        if cv is not None:
            return SlideBackground(fill=cv.hex, fill_color=cv)

    return None


def extract_slide_background(
    slide_ctx: SlideXmlContext,
    theme_map: ThemeColorMap | dict[str, str] | None = None,
    *,
    asset_lookup: Callable[[str], AssetRef | None] | None = None,
    inherit_layout_master: bool = False,
) -> SlideBackground | None:
    """Extract SlideBackground from a slide's `p:bg` element (solid, theme, gradient, or blip)."""
    effective_theme = theme_map
    if effective_theme is None and slide_ctx.theme_root is not None:
        clr_map = (
            find(slide_ctx.master_root, "p:clrMap")
            if slide_ctx.master_root is not None
            else None
        )
        effective_theme = parse_theme_colors(slide_ctx.theme_root, clr_map_elem=clr_map)

    bg = _extract_bg_from_root(slide_ctx.root, slide_ctx.image_rels, effective_theme, asset_lookup)
    if bg is not None or not inherit_layout_master:
        return bg

    if slide_ctx.layout_root is not None:
        bg = _extract_bg_from_root(slide_ctx.layout_root, {}, effective_theme, asset_lookup)
        if bg is not None:
            return bg

    if slide_ctx.master_root is not None:
        bg = _extract_bg_from_root(slide_ctx.master_root, {}, effective_theme, asset_lookup)
        if bg is not None:
            return bg

    return None


def _map_transition_effect(raw_type: str, direction: str | None) -> AnimationPreset:
    """Map an OOXML p:transition child element tag and direction into an MBS AnimationPreset."""
    suffix = _DIR_TO_SUFFIX.get(direction or "", "left")
    if raw_type in ("fade", "dissolve"):
        return "fade"
    if raw_type == "wipe":
        if direction in _DIR_TO_SUFFIX:
            return f"wipe-{_DIR_TO_SUFFIX[direction]}"  # type: ignore[return-value]
        return "wipe"
    if raw_type in ("push", "pull", "cover", "uncover"):
        return f"fly-{suffix}"  # type: ignore[return-value]
    if raw_type == "zoom":
        return "scale"
    if raw_type == "cut":
        return "none"
    return "fade"


def extract_slide_transition(slide_root: XmlElement) -> SlideTransition | None:
    """Extract slide-entry transition metadata from p:transition or mc:AlternateContent."""
    trans = elem_find_child(slide_root, "p:transition")
    if trans is None:
        # Office 2010+ often wraps transitions with p14:dur inside mc:AlternateContent.
        trans = find(slide_root, "mc:AlternateContent/mc:Choice/p:transition")
    if trans is None:
        trans = find(slide_root, "mc:AlternateContent/mc:Fallback/p:transition")
    if trans is None:
        return None

    # Duration: explicit p14:dur (ms) takes precedence over spd attribute.
    duration_ms: int | None = None
    p14_dur = get_attr(trans, "p14:dur")
    if p14_dur:
        try:
            duration_ms = int(p14_dur)
        except ValueError:
            duration_ms = None
    if duration_ms is None:
        spd = trans.get("spd")
        if spd in _SPEED_TO_DURATION_MS:
            duration_ms = _SPEED_TO_DURATION_MS[spd]

    adv_click_attr = trans.get("advClick")
    advance_on_click: bool | None = None
    if adv_click_attr == "0":
        advance_on_click = False
    elif adv_click_attr == "1":
        advance_on_click = True

    raw_type: str | None = None
    direction: str | None = None
    effect: AnimationPreset = "none"

    for child in trans:
        child_name = local_name(child)
        if child_name in ("sndAc", "extLst"):
            continue
        raw_type = child_name
        direction = child.get("dir")
        effect = _map_transition_effect(child_name, direction)
        break

    return SlideTransition(
        effect=effect,
        raw_type=raw_type,
        direction=direction,
        duration_ms=duration_ms,
        advance_on_click=advance_on_click,
    )
