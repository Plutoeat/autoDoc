"""Line spacing rule mapping.

Maps Chinese and English spacing rule names to WD_LINE_SPACING enum values.
"""

from docx.enum.text import WD_LINE_SPACING


SPACING_RULE_MAP = {
    # Chinese names
    '单倍行距': WD_LINE_SPACING.SINGLE,
    '1.5倍行距': WD_LINE_SPACING.ONE_POINT_FIVE,
    '1.5 倍行距': WD_LINE_SPACING.ONE_POINT_FIVE,
    '2倍行距': WD_LINE_SPACING.DOUBLE,
    '2 倍行距': WD_LINE_SPACING.DOUBLE,
    '最小值': WD_LINE_SPACING.AT_LEAST,
    '固定值': WD_LINE_SPACING.EXACTLY,
    '多倍行距': WD_LINE_SPACING.MULTIPLE,
    # English names (lowercase)
    'single': WD_LINE_SPACING.SINGLE,
    'one_point_five': WD_LINE_SPACING.ONE_POINT_FIVE,
    '1.5': WD_LINE_SPACING.ONE_POINT_FIVE,
    'double': WD_LINE_SPACING.DOUBLE,
    'at_least': WD_LINE_SPACING.AT_LEAST,
    'exactly': WD_LINE_SPACING.EXACTLY,
    'multiple': WD_LINE_SPACING.MULTIPLE,
}


def get_spacing_rule(value: str) -> WD_LINE_SPACING:
    """Resolve a spacing rule name to a WD_LINE_SPACING enum value.

    Args:
        value: A Chinese spacing rule name (e.g. '单倍行距') or an English name
               (e.g. 'single', '1.5'). English names are case-insensitive.

    Returns:
        The corresponding WD_LINE_SPACING enum value.

    Raises:
        ValueError: If the value is not a recognised spacing rule name.
    """
    # Direct lookup (handles Chinese names and exact matches)
    if value in SPACING_RULE_MAP:
        return SPACING_RULE_MAP[value]

    # Case-insensitive lookup for English names
    lower = value.strip().lower()
    if lower in SPACING_RULE_MAP:
        return SPACING_RULE_MAP[lower]

    raise ValueError(
        f"Unknown spacing rule: '{value}'. "
        f"Expected one of: {', '.join(SPACING_RULE_MAP.keys())}"
    )
