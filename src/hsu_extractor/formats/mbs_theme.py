"""Bidirectional MBS semantic theme palette registry aligned with MBS theme.css."""

from __future__ import annotations

import re
from pathlib import Path
from typing import Literal

from hsu_extractor.domain.styles import ColorValue

ColorRole = Literal["bg", "text", "stroke", "accent"]

_HEX_RE = re.compile(r"^#?([0-9a-fA-F]{3}|[0-9a-fA-F]{6})$")
_VAR_WRAPPER_RE = re.compile(r"^var\(\s*([^,\s)]+)\s*(?:,[^)]*)?\)$")
_CSS_HEX_DECL_RE = re.compile(
    r"(--(?:bg|text|stroke|color)-[a-z0-9-]+)\s*:\s*(#[0-9a-fA-F]{3,6})\s*;",
    re.IGNORECASE,
)

# Authoritative hex color tokens defined in mbs/src/lib/styles/theme.css (:root).
MBS_BG_TOKENS: dict[str, str] = {
    "--bg-level-0": "#000000",
    "--bg-level-1": "#969696",
    "--bg-level-1a": "#CFCCCC",
    "--bg-level-2": "#00AAFF",
    "--bg-level-3": "#0000CC",
    "--bg-ghost": "#FFFFFF",
    "--bg-light": "#E8E8E8",
    "--bg-cmd-law": "#FD8017",
    "--bg-danger": "#FF0000",
    "--bg-danger-dark": "#CC0000",
    "--bg-blood": "#B01A1A",
    "--bg-earth": "#05D000",
}

MBS_TEXT_TOKENS: dict[str, str] = {
    "--text-level-0": "#000000",
    "--text-level-1": "#666666",
    "--text-level-2": "#00AAFF",
    "--text-level-3": "#0000CC",
    "--text-light": "#E8E8E8",
    "--text-blood": "#B01A1A",
    "--text-danger": "#FF0000",
    "--text-cmd-law": "#FD8017",
    "--text-earth": "#048902",
    "--text-ghost": "#FFFFFF",
    "--text-bright": "#F804FC",
}

MBS_STROKE_TOKENS: dict[str, str] = {
    "--stroke-level-0": "#000000",
    "--stroke-level-1": "#969696",
    "--stroke-level-2": "#00AAFF",
    "--stroke-level-3": "#0000CC",
    "--stroke-cmd-law": "#FD8017",
    "--stroke-blood": "#B01A1A",
    "--stroke-danger": "#FF0000",
    "--stroke-ghost": "#FFFFFF",
    "--stroke-light": "#E8E8E8",
}

MBS_ACCENT_TOKENS: dict[str, str] = {
    "--color-highlight": "#FFFF00",
    "--color-highlight-dark": "#CCAA00",
    "--color-success": "#00AA00",
}

MBS_TOKENS_BY_ROLE: dict[ColorRole, dict[str, str]] = {
    "bg": MBS_BG_TOKENS,
    "text": MBS_TEXT_TOKENS,
    "stroke": MBS_STROKE_TOKENS,
    "accent": MBS_ACCENT_TOKENS,
}

MBS_THEME_TOKENS: dict[str, str] = {
    **MBS_BG_TOKENS,
    **MBS_TEXT_TOKENS,
    **MBS_STROKE_TOKENS,
    **MBS_ACCENT_TOKENS,
}

# Reverse lookup tables: canonical uppercase #RRGGBB -> semantic CSS token per role.
_HEX_TO_TOKEN_BY_ROLE: dict[ColorRole, dict[str, str]] = {
    role: {hex_val: token for token, hex_val in tokens.items()}
    for role, tokens in MBS_TOKENS_BY_ROLE.items()
}

# Common PowerPoint presentation hex aliases documented in MBS authoring rules.
_ALIAS_HEX_TO_LEVEL: dict[str, str] = {
    "#B3B3B3": "level-1",
    "#999999": "level-1",
    "#33CCFF": "level-2",
    "#0000FF": "level-3",
    "#F4F4F4": "ghost",
}

_ROLE_SEARCH_ORDER: tuple[ColorRole, ...] = ("bg", "text", "stroke", "accent")


def normalize_hex(hex_color: str | None) -> str | None:
    """Normalize a hex color string to canonical uppercase ``#RRGGBB`` format.

    Accepts 3-digit or 6-digit hex strings with or without a leading ``#``.
    Returns ``None`` when the input is empty or not a valid hex color.
    """
    if not hex_color:
        return None
    match = _HEX_RE.match(hex_color.strip())
    if not match:
        return None
    digits = match.group(1).upper()
    if len(digits) == 3:
        digits = "".join(ch * 2 for ch in digits)
    return f"#{digits}"


def normalize_token(token: str) -> str:
    """Normalize a CSS custom property reference into canonical ``--token-name`` form."""
    cleaned = token.strip()
    var_match = _VAR_WRAPPER_RE.match(cleaned)
    if var_match:
        cleaned = var_match.group(1).strip()
    if cleaned and not cleaned.startswith("--"):
        cleaned = f"--{cleaned.lstrip('-')}"
    return cleaned.lower()


def format_css_var(token: str) -> str:
    """Wrap a semantic token name in CSS ``var(...)`` syntax."""
    return f"var({normalize_token(token)})"


def token_role(token: str) -> ColorRole | None:
    """Return the semantic role (``bg``, ``text``, ``stroke``, ``accent``) for a known token."""
    normalized = normalize_token(token)
    for role, table in MBS_TOKENS_BY_ROLE.items():
        if normalized in table:
            return role
    return None


def token_to_hex(token: str) -> str | None:
    """Resolve an MBS semantic CSS token to its canonical uppercase ``#RRGGBB`` hex value."""
    if not token:
        return None
    return MBS_THEME_TOKENS.get(normalize_token(token))


def hex_to_token(
    hex_color: str | None,
    *,
    role: ColorRole | None = None,
    include_aliases: bool = False,
) -> str | None:
    """Resolve a hex color to an MBS semantic CSS token.

    When ``role`` is provided (``"bg"``, ``"text"``, ``"stroke"``, or ``"accent"``),
    lookups are scoped strictly to that role's tokens. When ``role`` is omitted,
    roles are searched in deterministic order: ``bg`` -> ``text`` -> ``stroke`` -> ``accent``.
    Set ``include_aliases=True`` to also map documented PowerPoint palette hex aliases
    (such as ``#0000FF`` -> ``--*-level-3`` and ``#33CCFF`` -> ``--*-level-2``).
    """
    canonical = normalize_hex(hex_color)
    if canonical is None:
        return None

    if role is not None:
        exact = _HEX_TO_TOKEN_BY_ROLE[role].get(canonical)
        if exact is not None:
            return exact
        if include_aliases and role in ("bg", "text", "stroke"):
            suffix = _ALIAS_HEX_TO_LEVEL.get(canonical)
            if suffix is not None:
                candidate = f"--{role}-{suffix}"
                if candidate in MBS_TOKENS_BY_ROLE[role]:
                    return candidate
        return None

    for candidate_role in _ROLE_SEARCH_ORDER:
        exact = _HEX_TO_TOKEN_BY_ROLE[candidate_role].get(canonical)
        if exact is not None:
            return exact

    if include_aliases:
        suffix = _ALIAS_HEX_TO_LEVEL.get(canonical)
        if suffix is not None:
            candidate = f"--bg-{suffix}"
            if candidate in MBS_BG_TOKENS:
                return candidate

    return None


def hex_to_tokens(
    hex_color: str | None,
    *,
    role: ColorRole | None = None,
) -> list[str]:
    """Return all exact MBS semantic tokens matching a hex color (optionally scoped by role)."""
    canonical = normalize_hex(hex_color)
    if canonical is None:
        return []
    roles: tuple[ColorRole, ...] = (role,) if role is not None else _ROLE_SEARCH_ORDER
    matches: list[str] = []
    for candidate_role in roles:
        token = _HEX_TO_TOKEN_BY_ROLE[candidate_role].get(canonical)
        if token is not None:
            matches.append(token)
    return matches


def enrich_color_value(
    color: ColorValue,
    *,
    role: ColorRole | None = None,
    include_aliases: bool = False,
) -> ColorValue:
    """Return a copy of ``ColorValue`` enriched with canonical hex and optional ``mbs_token``.

    Performs bidirectional completion:
    - Populates ``mbs_token`` from ``hex`` when ``mbs_token`` is unset (checking the scoped
      role first, then accent tokens for highlight/success hexes).
    - Populates ``hex`` from ``mbs_token`` when ``hex`` is unset and ``mbs_token`` is known.
    """
    normalized_hex = normalize_hex(color.hex) if color.hex is not None else None
    resolved_token = normalize_token(color.mbs_token) if color.mbs_token else None

    if resolved_token is not None and normalized_hex is None:
        normalized_hex = token_to_hex(resolved_token)

    if resolved_token is None and normalized_hex is not None:
        resolved_token = hex_to_token(
            normalized_hex,
            role=role,
            include_aliases=include_aliases,
        )
        if resolved_token is None and role is not None and role != "accent":
            resolved_token = hex_to_token(normalized_hex, role="accent")

    updates: dict[str, str | None] = {}
    if normalized_hex is not None and normalized_hex != color.hex:
        updates["hex"] = normalized_hex
    if resolved_token is not None and resolved_token != color.mbs_token:
        updates["mbs_token"] = resolved_token

    if not updates:
        return color.model_copy()
    return color.model_copy(update=updates)


def parse_theme_css(css_text: str) -> dict[str, str]:
    """Parse ``--bg-*``, ``--text-*``, ``--stroke-*``, and ``--color-*`` hex tokens from CSS."""
    parsed: dict[str, str] = {}
    for match in _CSS_HEX_DECL_RE.finditer(css_text):
        token = normalize_token(match.group(1))
        hex_val = normalize_hex(match.group(2))
        if hex_val is not None:
            parsed[token] = hex_val
    return parsed


def load_theme_css(path: Path) -> dict[str, str]:
    """Read an MBS ``theme.css`` stylesheet from disk and parse its hex color tokens."""
    return parse_theme_css(path.read_text(encoding="utf-8"))


__all__ = [
    "ColorRole",
    "MBS_ACCENT_TOKENS",
    "MBS_BG_TOKENS",
    "MBS_STROKE_TOKENS",
    "MBS_TEXT_TOKENS",
    "MBS_THEME_TOKENS",
    "MBS_TOKENS_BY_ROLE",
    "enrich_color_value",
    "format_css_var",
    "hex_to_token",
    "hex_to_tokens",
    "load_theme_css",
    "normalize_hex",
    "normalize_token",
    "parse_theme_css",
    "token_role",
    "token_to_hex",
]
