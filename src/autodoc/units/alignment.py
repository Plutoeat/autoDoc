"""Paragraph alignment mapping.

Maps Chinese and English alignment names to WD_PARAGRAPH_ALIGNMENT enum values.
"""

from docx.enum.text import WD_PARAGRAPH_ALIGNMENT


ALIGNMENT_MAP = {
    # Chinese names
    '左对齐': WD_PARAGRAPH_ALIGNMENT.LEFT,
    '居中': WD_PARAGRAPH_ALIGNMENT.CENTER,
    '右对齐': WD_PARAGRAPH_ALIGNMENT.RIGHT,
    '两端对齐': WD_PARAGRAPH_ALIGNMENT.JUSTIFY,
    '分散对齐': WD_PARAGRAPH_ALIGNMENT.DISTRIBUTE,
    # English names (lowercase)
    'left': WD_PARAGRAPH_ALIGNMENT.LEFT,
    'center': WD_PARAGRAPH_ALIGNMENT.CENTER,
    'right': WD_PARAGRAPH_ALIGNMENT.RIGHT,
    'justify': WD_PARAGRAPH_ALIGNMENT.JUSTIFY,
    'distribute': WD_PARAGRAPH_ALIGNMENT.DISTRIBUTE,
}


def get_alignment(value: str) -> WD_PARAGRAPH_ALIGNMENT:
    """Resolve an alignment name to a WD_PARAGRAPH_ALIGNMENT enum value.

    Args:
        value: A Chinese alignment name (e.g. '居中') or an English name
               (e.g. 'center'). English names are case-insensitive.

    Returns:
        The corresponding WD_PARAGRAPH_ALIGNMENT enum value.

    Raises:
        ValueError: If the value is not a recognised alignment name.
    """
    # Direct lookup (handles Chinese names)
    if value in ALIGNMENT_MAP:
        return ALIGNMENT_MAP[value]

    # Case-insensitive lookup for English names
    lower = value.strip().lower()
    if lower in ALIGNMENT_MAP:
        return ALIGNMENT_MAP[lower]

    raise ValueError(
        f"Unknown alignment: '{value}'. "
        f"Expected one of: {', '.join(ALIGNMENT_MAP.keys())}"
    )
