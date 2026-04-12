"""Custom Jinja2 filters for document templates."""
from datetime import datetime


def format_date(value, fmt="%Y年%m月%d日"):
    if isinstance(value, str):
        try:
            value = datetime.fromisoformat(value)
        except ValueError:
            return value
    return value.strftime(fmt)


def chinese_number(value: int) -> str:
    CN_NUMS = "零一二三四五六七八九十"
    if 0 <= value <= 10:
        return CN_NUMS[value]
    elif value < 20:
        return f"十{CN_NUMS[value - 10]}" if value > 10 else "十"
    elif value < 100:
        tens = value // 10
        ones = value % 10
        return f"{CN_NUMS[tens]}十{CN_NUMS[ones] if ones else ''}"
    return str(value)


def upper_first(value: str) -> str:
    return value[0].upper() + value[1:] if value else value


def register_filters(env):
    env.filters["format_date"] = format_date
    env.filters["chinese_number"] = chinese_number
    env.filters["upper_first"] = upper_first
