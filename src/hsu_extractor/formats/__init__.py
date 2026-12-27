"""Wire format serializers, MBS theme palette registry, and JSON Schema helpers."""

from hsu_extractor.formats.mbs_json import (
    format_display_file_path,
    serialize_mbs_json,
    write_mbs_json,
)
from hsu_extractor.formats.mbs_theme import (
    MBS_ACCENT_TOKENS,
    MBS_BG_TOKENS,
    MBS_STROKE_TOKENS,
    MBS_TEXT_TOKENS,
    MBS_THEME_TOKENS,
    MBS_TOKENS_BY_ROLE,
    ColorRole,
    enrich_color_value,
    format_css_var,
    hex_to_token,
    hex_to_tokens,
    load_theme_css,
    normalize_hex,
    normalize_token,
    parse_theme_css,
    token_role,
    token_to_hex,
)
from hsu_extractor.formats.preview import (
    render_deck_preview_html,
    render_mbs_json_preview_html,
    write_deck_preview_html,
)
from hsu_extractor.formats.schema import (
    DECK_DOCUMENT_SCHEMA_ID,
    JSON_SCHEMA_DRAFT_2020_12,
    generate_deck_document_schema,
    validate_deck_document,
    write_deck_document_schema,
)

__all__ = [
    "ColorRole",
    "DECK_DOCUMENT_SCHEMA_ID",
    "JSON_SCHEMA_DRAFT_2020_12",
    "MBS_ACCENT_TOKENS",
    "MBS_BG_TOKENS",
    "MBS_STROKE_TOKENS",
    "MBS_TEXT_TOKENS",
    "MBS_THEME_TOKENS",
    "MBS_TOKENS_BY_ROLE",
    "enrich_color_value",
    "format_css_var",
    "format_display_file_path",
    "generate_deck_document_schema",
    "hex_to_token",
    "hex_to_tokens",
    "load_theme_css",
    "normalize_hex",
    "normalize_token",
    "parse_theme_css",
    "render_deck_preview_html",
    "render_mbs_json_preview_html",
    "serialize_mbs_json",
    "token_role",
    "token_to_hex",
    "validate_deck_document",
    "write_deck_document_schema",
    "write_deck_preview_html",
    "write_mbs_json",
]
