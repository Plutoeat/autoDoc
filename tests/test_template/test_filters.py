"""Tests for autodoc.template.filters module."""
import pytest
from autodoc.template.filters import chinese_number, upper_first, format_date


class TestChineseNumber:
    """Tests for chinese_number filter."""

    def test_zero(self):
        assert chinese_number(0) == "零"

    def test_one(self):
        assert chinese_number(1) == "一"

    def test_ten(self):
        assert chinese_number(10) == "十"

    def test_two(self):
        assert chinese_number(2) == "二"

    def test_nine(self):
        assert chinese_number(9) == "九"

    def test_eleven(self):
        assert chinese_number(11) == "十一"

    def test_twenty(self):
        assert chinese_number(20) == "二十"

    def test_twenty_five(self):
        assert chinese_number(25) == "二十五"

    def test_large_number_returns_string(self):
        # Numbers >= 100 return the str representation
        assert chinese_number(100) == "100"


class TestUpperFirst:
    """Tests for upper_first filter."""

    def test_basic(self):
        assert upper_first("hello") == "Hello"

    def test_already_upper(self):
        assert upper_first("Hello") == "Hello"

    def test_single_char(self):
        assert upper_first("a") == "A"

    def test_empty_string(self):
        assert upper_first("") == ""

    def test_all_lower(self):
        assert upper_first("world") == "World"


class TestFormatDate:
    """Tests for format_date filter."""

    def test_iso_string(self):
        result = format_date("2024-01-15")
        assert "2024" in result
        assert "01" in result
        assert "15" in result

    def test_invalid_string_passthrough(self):
        result = format_date("not a date")
        assert result == "not a date"
