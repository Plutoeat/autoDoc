"""Underline type mapping.

Maps Chinese and English underline type names to WD_UNDERLINE enum values.
"""

from typing import Union

from docx.enum.text import WD_UNDERLINE


UNDERLINE_MAP = {
    # Chinese names
    '无': WD_UNDERLINE.NONE,
    '单线': WD_UNDERLINE.SINGLE,
    '仅限单词': WD_UNDERLINE.WORDS,
    '双线': WD_UNDERLINE.DOUBLE,
    '点线': WD_UNDERLINE.DOTTED,
    '粗线': WD_UNDERLINE.THICK,
    '虚线': WD_UNDERLINE.DASH,
    '点划线': WD_UNDERLINE.DOT_DASH,
    '双点划线': WD_UNDERLINE.DOT_DOT_DASH,
    '波浪线': WD_UNDERLINE.WAVY,
    '粗波浪线': WD_UNDERLINE.WAVY_HEAVY,
    '双波浪线': WD_UNDERLINE.WAVY_DOUBLE,
    '粗点线': WD_UNDERLINE.DOTTED_HEAVY,
    '粗虚线': WD_UNDERLINE.DASH_HEAVY,
    '粗点划线': WD_UNDERLINE.DOT_DASH_HEAVY,
    '粗双点划线': WD_UNDERLINE.DOT_DOT_DASH_HEAVY,
    '长虚线': WD_UNDERLINE.DASH_LONG,
    '粗长虚线': WD_UNDERLINE.DASH_LONG_HEAVY,
    # English names (lowercase)
    'none': WD_UNDERLINE.NONE,
    'single': WD_UNDERLINE.SINGLE,
    'words': WD_UNDERLINE.WORDS,
    'double': WD_UNDERLINE.DOUBLE,
    'dotted': WD_UNDERLINE.DOTTED,
    'thick': WD_UNDERLINE.THICK,
    'dash': WD_UNDERLINE.DASH,
    'dot_dash': WD_UNDERLINE.DOT_DASH,
    'dot_dot_dash': WD_UNDERLINE.DOT_DOT_DASH,
    'wavy': WD_UNDERLINE.WAVY,
    'heavy_wavy': WD_UNDERLINE.WAVY_HEAVY,
    'wavy_heavy': WD_UNDERLINE.WAVY_HEAVY,
    'double_wavy': WD_UNDERLINE.WAVY_DOUBLE,
    'wavy_double': WD_UNDERLINE.WAVY_DOUBLE,
    'dotted_heavy': WD_UNDERLINE.DOTTED_HEAVY,
    'dash_heavy': WD_UNDERLINE.DASH_HEAVY,
    'dot_dash_heavy': WD_UNDERLINE.DOT_DASH_HEAVY,
    'dot_dot_dash_heavy': WD_UNDERLINE.DOT_DOT_DASH_HEAVY,
    'dash_long': WD_UNDERLINE.DASH_LONG,
    'dash_long_heavy': WD_UNDERLINE.DASH_LONG_HEAVY,
    'heavy': WD_UNDERLINE.THICK,  # alias: 'heavy' maps to THICK
}


def get_underline(value: Union[str, bool]) -> Union[WD_UNDERLINE, bool]:
    """Resolve an underline value to a WD_UNDERLINE enum value.

    Args:
        value: A Chinese underline name (e.g. '单线'), an English name
               (e.g. 'single'), or a boolean (True for SINGLE, False for NONE).

    Returns:
        The corresponding WD_UNDERLINE enum value, or a bool for True/False input.

    Raises:
        ValueError: If the string value is not a recognised underline name.
    """
    # Handle booleans first (must check before str, since bool is subclass of int)
    if isinstance(value, bool):
        return WD_UNDERLINE.SINGLE if value else WD_UNDERLINE.NONE

    if isinstance(value, str):
        # Direct lookup (handles Chinese names)
        if value in UNDERLINE_MAP:
            return UNDERLINE_MAP[value]

        # Case-insensitive lookup for English names
        lower = value.strip().lower()
        if lower in UNDERLINE_MAP:
            return UNDERLINE_MAP[lower]

        raise ValueError(
            f"Unknown underline type: '{value}'. "
            f"Expected one of: {', '.join(UNDERLINE_MAP.keys())}"
        )

    raise TypeError(
        f"Expected str or bool for underline, got {type(value).__name__}"
    )
