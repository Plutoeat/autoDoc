"""Font size mapping and resolution.

Maps Chinese font size names, English names, and numeric values to point sizes.
"""

from typing import Union

FONT_SIZE_MAP = {
    # Chinese names
    '初号': 42,
    '小初': 36,
    '一号': 26,
    '小一': 24,
    '二号': 22,
    '小二': 18,
    '三号': 16,
    '小三': 15,
    '四号': 14,
    '小四': 12,
    '五号': 10.5,
    '小五': 9,
    '六号': 7.5,
    '小六': 6.5,
    '七号': 5.5,
    '八号': 5,
    # English names (common point sizes)
    'chuhao': 42,
    'xiaochuhao': 36,
    'yihao': 26,
    'xiaoyihao': 24,
    'erhao': 22,
    'xiaoerhao': 18,
    'sanhao': 16,
    'xiaosanhao': 15,
    'sihao': 14,
    'xiaosihao': 12,
    'wuhao': 10.5,
    'xiaowuhao': 9,
    'liuhao': 7.5,
    'xiaoliuhao': 6.5,
    'qihao': 5.5,
    'bahao': 5,
}


def get_font_size(value: Union[str, int, float]) -> float:
    """Resolve a font size value to points.

    Args:
        value: A Chinese font size name (e.g. '四号'), an English/pinyin name
               (e.g. 'sihao'), or a numeric point value (int or float).

    Returns:
        The font size in points.

    Raises:
        ValueError: If the value is an unrecognised string name.
        TypeError: If the value is not str, int, or float.
    """
    if isinstance(value, (int, float)):
        return float(value)

    if isinstance(value, str):
        # Try direct lookup first
        if value in FONT_SIZE_MAP:
            return float(FONT_SIZE_MAP[value])

        # Try case-insensitive lookup for English names
        lower = value.lower().strip()
        for key, pt in FONT_SIZE_MAP.items():
            if key.lower() == lower:
                return float(pt)

        # Try parsing as a numeric string (e.g. "12" or "10.5")
        try:
            return float(value)
        except ValueError:
            pass

        raise ValueError(
            f"Unknown font size name: '{value}'. "
            f"Expected a Chinese name (e.g. '四号'), pinyin name (e.g. 'sihao'), "
            f"or a numeric point value."
        )

    raise TypeError(
        f"Expected str, int, or float for font size, got {type(value).__name__}"
    )
