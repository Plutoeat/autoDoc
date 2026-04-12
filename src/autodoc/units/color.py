"""Color parsing utilities.

Parses hex strings, English color names, and Chinese color names into RGBColor objects.
"""

from typing import Optional, Union

from docx.shared import RGBColor


# Named color map: name -> hex string (without '#')
COLOR_NAME_MAP = {
    # English names (lowercase)
    'black': '000000',
    'white': 'FFFFFF',
    'red': 'FF0000',
    'green': '008000',
    'blue': '0000FF',
    'yellow': 'FFFF00',
    'gray': '808080',
    'grey': '808080',
    'orange': 'FFA500',
    'purple': '800080',
    'pink': 'FFC0CB',
    'brown': 'A52A2A',
    'cyan': '00FFFF',
    'magenta': 'FF00FF',
    'lime': '00FF00',
    'navy': '000080',
    'maroon': '800000',
    'olive': '808000',
    'teal': '008080',
    'silver': 'C0C0C0',
    'darkgray': 'A9A9A9',
    'darkgrey': 'A9A9A9',
    'lightgray': 'D3D3D3',
    'lightgrey': 'D3D3D3',
    # Chinese names
    '黑色': '000000',
    '白色': 'FFFFFF',
    '红色': 'FF0000',
    '绿色': '008000',
    '蓝色': '0000FF',
    '黄色': 'FFFF00',
    '灰色': '808080',
    '橙色': 'FFA500',
    '紫色': '800080',
    '粉色': 'FFC0CB',
    '棕色': 'A52A2A',
    '青色': '00FFFF',
    '品红': 'FF00FF',
    '深灰': 'A9A9A9',
    '浅灰': 'D3D3D3',
}


def _hex_to_rgb(hex_str: str) -> RGBColor:
    """Convert a 6-character hex string to an RGBColor."""
    if len(hex_str) != 6:
        raise ValueError(f"Invalid hex color string: '{hex_str}' (expected 6 hex digits)")
    try:
        r = int(hex_str[0:2], 16)
        g = int(hex_str[2:4], 16)
        b = int(hex_str[4:6], 16)
    except ValueError:
        raise ValueError(f"Invalid hex color string: '{hex_str}' (not valid hexadecimal)")
    return RGBColor(r, g, b)


def get_color(value: Optional[Union[str, None]]) -> Optional[RGBColor]:
    """Parse a color value into an RGBColor object.

    Args:
        value: A hex string ('FF0000' or '#FF0000'), an English color name
               ('red'), a Chinese color name ('红色'), or None.

    Returns:
        An RGBColor object, or None if value is None.

    Raises:
        ValueError: If the value cannot be parsed as a color.
    """
    if value is None:
        return None

    if not isinstance(value, str):
        raise TypeError(f"Expected str or None for color, got {type(value).__name__}")

    stripped = value.strip()
    if not stripped:
        return None

    # Check named colors (direct lookup for Chinese)
    if stripped in COLOR_NAME_MAP:
        return _hex_to_rgb(COLOR_NAME_MAP[stripped])

    # Case-insensitive lookup for English names
    lower = stripped.lower()
    if lower in COLOR_NAME_MAP:
        return _hex_to_rgb(COLOR_NAME_MAP[lower])

    # Try parsing as hex string
    hex_str = stripped.lstrip('#')
    if len(hex_str) == 6:
        try:
            return _hex_to_rgb(hex_str)
        except ValueError:
            pass

    # Try 3-character shorthand hex (e.g. 'F00' -> 'FF0000')
    if len(hex_str) == 3:
        expanded = hex_str[0] * 2 + hex_str[1] * 2 + hex_str[2] * 2
        try:
            return _hex_to_rgb(expanded)
        except ValueError:
            pass

    raise ValueError(
        f"Cannot parse color: '{value}'. "
        f"Expected a hex string (e.g. 'FF0000', '#FF0000'), "
        f"an English name (e.g. 'red'), or a Chinese name (e.g. '红色')."
    )
