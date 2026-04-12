"""Tests for autodoc.units.spacing module."""
import pytest
from docx.enum.text import WD_LINE_SPACING
from autodoc.units.spacing import get_spacing_rule


class TestGetSpacingRule:
    """Tests for get_spacing_rule function."""

    def test_chinese_single(self):
        assert get_spacing_rule("单倍行距") == WD_LINE_SPACING.SINGLE

    def test_chinese_exactly(self):
        assert get_spacing_rule("固定值") == WD_LINE_SPACING.EXACTLY

    def test_chinese_one_point_five(self):
        assert get_spacing_rule("1.5倍行距") == WD_LINE_SPACING.ONE_POINT_FIVE

    def test_chinese_double(self):
        assert get_spacing_rule("2倍行距") == WD_LINE_SPACING.DOUBLE

    def test_chinese_at_least(self):
        assert get_spacing_rule("最小值") == WD_LINE_SPACING.AT_LEAST

    def test_english_single(self):
        assert get_spacing_rule("single") == WD_LINE_SPACING.SINGLE

    def test_english_double(self):
        assert get_spacing_rule("double") == WD_LINE_SPACING.DOUBLE

    def test_english_exactly(self):
        assert get_spacing_rule("exactly") == WD_LINE_SPACING.EXACTLY

    def test_english_case_insensitive(self):
        assert get_spacing_rule("SINGLE") == WD_LINE_SPACING.SINGLE

    def test_numeric_string_1_5(self):
        assert get_spacing_rule("1.5") == WD_LINE_SPACING.ONE_POINT_FIVE

    def test_invalid_raises(self):
        with pytest.raises(ValueError, match="Unknown spacing rule"):
            get_spacing_rule("triple_spacing")
