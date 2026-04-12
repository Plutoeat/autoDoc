"""Tests for autodoc.units.color module."""
import pytest
from docx.shared import RGBColor
from autodoc.units.color import get_color


class TestGetColor:
    """Tests for get_color function."""

    def test_hex_string_no_hash(self):
        result = get_color("FF0000")
        assert isinstance(result, RGBColor)
        assert str(result) == "FF0000"

    def test_hex_string_with_hash(self):
        result = get_color("#00FF00")
        assert isinstance(result, RGBColor)
        assert str(result) == "00FF00"

    def test_named_red(self):
        result = get_color("red")
        assert isinstance(result, RGBColor)
        assert str(result) == "FF0000"

    def test_chinese_red(self):
        result = get_color("红色")
        assert isinstance(result, RGBColor)
        assert str(result) == "FF0000"

    def test_named_blue(self):
        result = get_color("blue")
        assert isinstance(result, RGBColor)
        assert str(result) == "0000FF"

    def test_chinese_blue(self):
        result = get_color("蓝色")
        assert isinstance(result, RGBColor)
        assert str(result) == "0000FF"

    def test_none_returns_none(self):
        assert get_color(None) is None

    def test_empty_string_returns_none(self):
        assert get_color("") is None

    def test_whitespace_returns_none(self):
        assert get_color("   ") is None

    def test_case_insensitive(self):
        result = get_color("RED")
        assert isinstance(result, RGBColor)
        assert str(result) == "FF0000"

    def test_shorthand_hex(self):
        result = get_color("F00")
        assert isinstance(result, RGBColor)
        assert str(result) == "FF0000"

    def test_invalid_raises(self):
        with pytest.raises(ValueError, match="Cannot parse color"):
            get_color("not_a_color_at_all")

    def test_invalid_type_raises(self):
        with pytest.raises(TypeError):
            get_color(123)
