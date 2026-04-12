"""Tests for autodoc.xml.border_xml module."""
import pytest
from lxml import etree
from autodoc.xml.border_xml import (
    build_border_element,
    build_paragraph_borders,
    build_shading,
)
from autodoc.xml.namespaces import qn


class TestBuildBorderElement:
    """Tests for build_border_element."""

    def test_basic_border(self):
        elem = build_border_element("w:top", "single", 0.5, "000000")
        assert elem.get(qn("w:val")) == "single"
        assert elem.get(qn("w:sz")) == "4"  # 0.5pt * 8 = 4
        assert elem.get(qn("w:color")) == "000000"
        assert elem.get(qn("w:space")) == "1"

    def test_custom_width(self):
        elem = build_border_element("w:bottom", "double", 1.0, "FF0000", 2)
        assert elem.get(qn("w:val")) == "double"
        assert elem.get(qn("w:sz")) == "8"  # 1.0pt * 8 = 8
        assert elem.get(qn("w:color")) == "FF0000"
        assert elem.get(qn("w:space")) == "2"

    def test_tag_is_qualified(self):
        elem = build_border_element("w:left", "single", 0.5, "000000")
        assert elem.tag == qn("w:left")


class TestBuildParagraphBorders:
    """Tests for build_paragraph_borders."""

    def test_top_and_bottom(self):
        config = {
            "top": {"style": "single", "width": 1.0, "color": "FF0000", "spacing": 1},
            "bottom": {"style": "dashed", "width": 0.5, "color": "0000FF", "spacing": 2},
        }
        elem = build_paragraph_borders(config)
        assert elem.tag == qn("w:pBdr")

        children = list(elem)
        assert len(children) == 2

        top = children[0]
        assert top.tag == qn("w:top")
        assert top.get(qn("w:val")) == "single"

        bottom = children[1]
        assert bottom.tag == qn("w:bottom")
        assert bottom.get(qn("w:val")) == "dashed"

    def test_empty_config(self):
        elem = build_paragraph_borders({})
        assert elem.tag == qn("w:pBdr")
        assert len(list(elem)) == 0


class TestBuildShading:
    """Tests for build_shading."""

    def test_fill_color(self):
        elem = build_shading("FF0000")
        assert elem.tag == qn("w:shd")
        assert elem.get(qn("w:val")) == "clear"
        assert elem.get(qn("w:color")) == "auto"
        assert elem.get(qn("w:fill")) == "FF0000"

    def test_different_color(self):
        elem = build_shading("CCCCCC")
        assert elem.get(qn("w:fill")) == "CCCCCC"
