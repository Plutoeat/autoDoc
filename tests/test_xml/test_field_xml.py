"""Tests for autodoc.xml.field_xml module."""
import pytest
from lxml import etree
from autodoc.xml.field_xml import (
    build_toc_field,
    build_page_number_field,
    build_seq_field,
    build_field_simple,
    build_field_complex,
)
from autodoc.xml.namespaces import qn


class TestBuildTocField:
    """Tests for build_toc_field."""

    def test_returns_five_runs(self):
        runs = build_toc_field()
        assert len(runs) == 5

    def test_all_elements_are_runs(self):
        runs = build_toc_field()
        for r in runs:
            assert r.tag == qn("w:r")

    def test_begin_char(self):
        runs = build_toc_field()
        fld_char = runs[0].find(qn("w:fldChar"))
        assert fld_char is not None
        assert fld_char.get(qn("w:fldCharType")) == "begin"

    def test_end_char(self):
        runs = build_toc_field()
        fld_char = runs[4].find(qn("w:fldChar"))
        assert fld_char is not None
        assert fld_char.get(qn("w:fldCharType")) == "end"

    def test_instruction_contains_toc(self):
        runs = build_toc_field()
        instr = runs[1].find(qn("w:instrText"))
        assert instr is not None
        assert "TOC" in instr.text

    def test_custom_depth(self):
        runs = build_toc_field(depth=5)
        instr = runs[1].find(qn("w:instrText"))
        assert '"1-5"' in instr.text


class TestBuildPageNumberField:
    """Tests for build_page_number_field."""

    def test_returns_runs(self):
        runs = build_page_number_field()
        assert len(runs) == 5

    def test_instruction_contains_page(self):
        runs = build_page_number_field()
        instr = runs[1].find(qn("w:instrText"))
        assert "PAGE" in instr.text


class TestBuildSeqField:
    """Tests for build_seq_field."""

    def test_returns_fld_simple(self):
        elem = build_seq_field("Figure")
        assert elem.tag == qn("w:fldSimple")

    def test_instruction_attribute(self):
        elem = build_seq_field("Figure")
        instr = elem.get(qn("w:instr"))
        assert "SEQ Figure" in instr
        assert "ARABIC" in instr

    def test_with_chapter_level(self):
        elem = build_seq_field("Table", chapter_sep_level=1)
        instr = elem.get(qn("w:instr"))
        assert "\\s 1" in instr

    def test_non_arabic(self):
        elem = build_seq_field("Figure", arabic=False)
        instr = elem.get(qn("w:instr"))
        assert "ARABIC" not in instr
