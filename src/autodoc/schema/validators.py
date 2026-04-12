"""Cross-field validation for DocumentConfig."""

from __future__ import annotations

from autodoc.schema.defaults import PAGE_SIZES
from autodoc.schema.models import (
    ContentBlock,
    DocumentConfig,
    HeadingBlock,
    ImageBlock,
    ListBlock,
    ListItemConfig,
    ParagraphBlock,
    TableBlock,
)

_VALID_PLACEMENTS = {"inline", "floating", "anchor"}
_BUILTIN_STYLES = {
    "Normal",
    "Heading 1",
    "Heading 2",
    "Heading 3",
    "Heading 4",
    "Heading 5",
    "Heading 6",
    "Heading 7",
    "Heading 8",
    "Heading 9",
    "Title",
    "Subtitle",
    "List Bullet",
    "List Number",
    "No Spacing",
    "Quote",
    "TOC Heading",
    "Header",
    "Footer",
    "Caption",
    "Table Grid",
    "Default Paragraph Font",
}


def _collect_defined_style_names(config: DocumentConfig) -> set[str]:
    """Return the set of user-defined style names."""
    return {s.name for s in config.document.styles}


def _check_list_item_levels(
    items: list[ListItemConfig],
    messages: list[str],
    path: str = "list",
) -> None:
    """Recursively validate list item levels (0-8)."""
    for idx, item in enumerate(items):
        if item.level < 0 or item.level > 8:
            messages.append(
                f"Warning: {path}[{idx}] has level {item.level}, "
                f"valid range is 0-8."
            )
        if item.items:
            _check_list_item_levels(
                item.items, messages, path=f"{path}[{idx}].items"
            )


def _check_content_blocks(
    blocks: list[ContentBlock],  # type: ignore[type-arg]
    defined_styles: set[str],
    messages: list[str],
    path: str = "content",
) -> None:
    """Walk through content blocks and emit warnings / errors."""
    for idx, block in enumerate(blocks):
        block_path = f"{path}[{idx}]"

        # Style reference checks (warnings only)
        style_name: str | None = None
        if isinstance(block, (ParagraphBlock, HeadingBlock, TableBlock)):
            style_name = getattr(block, "style", None)
        if (
            style_name
            and style_name not in defined_styles
            and style_name not in _BUILTIN_STYLES
        ):
            messages.append(
                f"Warning: {block_path} references style '{style_name}' "
                f"which is not defined in this config."
            )

        # Image-specific checks
        if isinstance(block, ImageBlock):
            if block.placement not in _VALID_PLACEMENTS:
                messages.append(
                    f"Error: {block_path} has invalid placement "
                    f"'{block.placement}', expected one of {_VALID_PLACEMENTS}."
                )

        # List-specific checks
        if isinstance(block, ListBlock):
            _check_list_item_levels(block.items, messages, path=block_path)


def validate_config(config: DocumentConfig) -> list[str]:
    """Validate a ``DocumentConfig`` and return a list of warning/error strings.

    An empty list means no problems were detected.
    """
    messages: list[str] = []

    # --- Page size -----------------------------------------------------------
    page = config.document.page
    if page.size not in PAGE_SIZES:
        if page.width is None or page.height is None:
            messages.append(
                f"Error: page size '{page.size}' is not a known preset "
                f"({', '.join(PAGE_SIZES)}). Provide explicit width and height."
            )

    # --- Style base_style references -----------------------------------------
    defined_styles = _collect_defined_style_names(config)
    all_known = defined_styles | _BUILTIN_STYLES

    for style in config.document.styles:
        if style.base_style not in all_known:
            messages.append(
                f"Warning: style '{style.name}' references base_style "
                f"'{style.base_style}' which is not defined."
            )

    # --- Content blocks ------------------------------------------------------
    _check_content_blocks(
        config.document.content, defined_styles, messages  # type: ignore[arg-type]
    )

    # --- Header / Footer content ---------------------------------------------
    for section_name, hf_config in [
        ("header", config.document.header),
        ("footer", config.document.footer),
    ]:
        if hf_config is None:
            continue
        for zone_name in ("default", "first_page", "odd_page", "even_page"):
            zone = getattr(hf_config, zone_name, None)
            if zone is not None:
                _check_content_blocks(
                    zone.content,  # type: ignore[arg-type]
                    defined_styles,
                    messages,
                    path=f"{section_name}.{zone_name}",
                )

    return messages
