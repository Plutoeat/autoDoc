"""Tests for autodoc.units.font_size module."""
import pytest
from autodoc.units.font_size import get_font_size


class TestGetFontSize:
    """Tests for get_font_size function."""

    def test_chinese_name_chuhao(self):
        assert get_font_size("初号") == 42.0

    def test_chinese_name_xiaosi(self):
        assert get_font_size("小四") == 12.0

    def test_chinese_name_sanhao(self):
        assert get_font_size("三号") == 16.0

    def test_chinese_name_bahao(self):
        assert get_font_size("八号") == 5.0

    def test_chinese_name_wuhao(self):
        assert get_font_size("五号") == 10.5

    def test_int_passthrough(self):
        assert get_font_size(14) == 14.0

    def test_float_passthrough(self):
        assert get_font_size(10.5) == 10.5

    def test_numeric_string(self):
        assert get_font_size("12") == 12.0

    def test_pinyin_name(self):
        assert get_font_size("sihao") == 14.0

    def test_pinyin_case_insensitive(self):
        assert get_font_size("SiHao") == 14.0

    def test_invalid_string_raises(self):
        with pytest.raises(ValueError, match="Unknown font size name"):
            get_font_size("bogus_size")

    def test_invalid_type_raises(self):
        with pytest.raises(TypeError):
            get_font_size([12])
