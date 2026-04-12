"""Tests for autodoc.units.alignment module."""
import pytest
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from autodoc.units.alignment import get_alignment


class TestGetAlignment:
    """Tests for get_alignment function."""

    def test_chinese_center(self):
        assert get_alignment("居中") == WD_PARAGRAPH_ALIGNMENT.CENTER

    def test_chinese_left(self):
        assert get_alignment("左对齐") == WD_PARAGRAPH_ALIGNMENT.LEFT

    def test_chinese_justify(self):
        assert get_alignment("两端对齐") == WD_PARAGRAPH_ALIGNMENT.JUSTIFY

    def test_chinese_right(self):
        assert get_alignment("右对齐") == WD_PARAGRAPH_ALIGNMENT.RIGHT

    def test_chinese_distribute(self):
        assert get_alignment("分散对齐") == WD_PARAGRAPH_ALIGNMENT.DISTRIBUTE

    def test_english_center(self):
        assert get_alignment("center") == WD_PARAGRAPH_ALIGNMENT.CENTER

    def test_english_right(self):
        assert get_alignment("right") == WD_PARAGRAPH_ALIGNMENT.RIGHT

    def test_english_case_insensitive(self):
        assert get_alignment("CENTER") == WD_PARAGRAPH_ALIGNMENT.CENTER

    def test_english_with_whitespace(self):
        assert get_alignment("  left  ") == WD_PARAGRAPH_ALIGNMENT.LEFT

    def test_invalid_raises(self):
        with pytest.raises(ValueError, match="Unknown alignment"):
            get_alignment("invalid_alignment")
