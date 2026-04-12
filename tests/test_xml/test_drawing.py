"""Tests for autodoc.xml.drawing module."""
import pytest
from lxml import etree
from autodoc.xml.drawing import build_inline_drawing, build_anchor_drawing
from autodoc.xml.namespaces import qn


class TestBuildInlineDrawing:
    """Tests for build_inline_drawing."""

    def test_creates_drawing_element(self):
        elem = build_inline_drawing("rId1", 1000000, 500000)
        assert elem.tag == qn("w:drawing")

    def test_has_inline_child(self):
        elem = build_inline_drawing("rId1", 1000000, 500000)
        inline = elem.find(qn("wp:inline"))
        assert inline is not None

    def test_inline_extent(self):
        elem = build_inline_drawing("rId1", 1000000, 500000)
        inline = elem.find(qn("wp:inline"))
        extent = inline.find(qn("wp:extent"))
        assert extent is not None
        assert extent.get("cx") == "1000000"
        assert extent.get("cy") == "500000"

    def test_doc_pr(self):
        elem = build_inline_drawing("rId1", 1000000, 500000, image_name="MyPic", alt_text="A picture")
        inline = elem.find(qn("wp:inline"))
        doc_pr = inline.find(qn("wp:docPr"))
        assert doc_pr is not None
        assert doc_pr.get("name") == "MyPic"
        assert doc_pr.get("descr") == "A picture"

    def test_contains_graphic(self):
        elem = build_inline_drawing("rId1", 1000000, 500000)
        inline = elem.find(qn("wp:inline"))
        graphic = inline.find(qn("a:graphic"))
        assert graphic is not None


class TestBuildAnchorDrawing:
    """Tests for build_anchor_drawing."""

    def test_creates_drawing_element(self):
        elem = build_anchor_drawing("rId1", 1000000, 500000)
        assert elem.tag == qn("w:drawing")

    def test_has_anchor_child(self):
        elem = build_anchor_drawing("rId1", 1000000, 500000)
        anchor = elem.find(qn("wp:anchor"))
        assert anchor is not None

    def test_square_wrap(self):
        elem = build_anchor_drawing("rId1", 1000000, 500000, wrap_type="square")
        anchor = elem.find(qn("wp:anchor"))
        wrap = anchor.find(qn("wp:wrapSquare"))
        assert wrap is not None
        assert wrap.get("wrapText") == "bothSides"

    def test_behind_wrap_sets_behind_doc(self):
        elem = build_anchor_drawing("rId1", 1000000, 500000, wrap_type="behind")
        anchor = elem.find(qn("wp:anchor"))
        assert anchor.get("behindDoc") == "1"

        # Should have wrapNone
        wrap_none = anchor.find(qn("wp:wrapNone"))
        assert wrap_none is not None

    def test_front_wrap(self):
        elem = build_anchor_drawing("rId1", 1000000, 500000, wrap_type="front")
        anchor = elem.find(qn("wp:anchor"))
        assert anchor.get("behindDoc") == "0"

    def test_behind_doc_flag(self):
        elem = build_anchor_drawing("rId1", 1000000, 500000, wrap_type="square", behind_doc=True)
        anchor = elem.find(qn("wp:anchor"))
        assert anchor.get("behindDoc") == "1"

    def test_position_alignment(self):
        elem = build_anchor_drawing("rId1", 1000000, 500000, pos_h="center", pos_v="top")
        anchor = elem.find(qn("wp:anchor"))
        pos_h_el = anchor.find(qn("wp:positionH"))
        align_h = pos_h_el.find(qn("wp:align"))
        assert align_h.text == "center"

    def test_position_offset(self):
        elem = build_anchor_drawing("rId1", 1000000, 500000, offset_x_emu=100000)
        anchor = elem.find(qn("wp:anchor"))
        pos_h_el = anchor.find(qn("wp:positionH"))
        offset = pos_h_el.find(qn("wp:posOffset"))
        assert offset.text == "100000"
