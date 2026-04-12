"""Tests for autodoc.xml.numbering_xml module."""
import pytest
from lxml import etree
from autodoc.xml.numbering_xml import (
    build_abstract_num,
    build_num,
    build_level_override,
)
from autodoc.xml.namespaces import qn


class TestBuildAbstractNum:
    """Tests for build_abstract_num."""

    def test_bullet_type_num_fmt(self):
        elem = build_abstract_num(0, "bullet", num_levels=3)
        assert elem.tag == qn("w:abstractNum")
        assert elem.get(qn("w:abstractNumId")) == "0"

        levels = elem.findall(qn("w:lvl"))
        assert len(levels) == 3

        # Check first level has bullet numFmt
        first_level = levels[0]
        num_fmt = first_level.find(qn("w:numFmt"))
        assert num_fmt is not None
        assert num_fmt.get(qn("w:val")) == "bullet"

    def test_number_type(self):
        elem = build_abstract_num(1, "number", num_levels=2)
        levels = elem.findall(qn("w:lvl"))
        assert len(levels) == 2

        first_level = levels[0]
        num_fmt = first_level.find(qn("w:numFmt"))
        assert num_fmt.get(qn("w:val")) == "decimal"

        lvl_text = first_level.find(qn("w:lvlText"))
        assert lvl_text.get(qn("w:val")) == "%1."

    def test_multi_level_type(self):
        elem = build_abstract_num(0, "bullet")
        multi_type = elem.find(qn("w:multiLevelType"))
        assert multi_type is not None
        assert multi_type.get(qn("w:val")) == "hybridMultilevel"

    def test_default_nine_levels(self):
        elem = build_abstract_num(0, "bullet")
        levels = elem.findall(qn("w:lvl"))
        assert len(levels) == 9

    def test_custom_levels(self):
        custom = [{"format": "decimal", "text": "%1)", "indent": 720}]
        elem = build_abstract_num(0, "number", levels=custom, num_levels=2)
        levels = elem.findall(qn("w:lvl"))
        first = levels[0]
        lvl_text = first.find(qn("w:lvlText"))
        assert lvl_text.get(qn("w:val")) == "%1)"


class TestBuildNum:
    """Tests for build_num."""

    def test_basic_num(self):
        elem = build_num(1, 0)
        assert elem.tag == qn("w:num")
        assert elem.get(qn("w:numId")) == "1"

        abstract_ref = elem.find(qn("w:abstractNumId"))
        assert abstract_ref is not None
        assert abstract_ref.get(qn("w:val")) == "0"

    def test_different_ids(self):
        elem = build_num(5, 3)
        assert elem.get(qn("w:numId")) == "5"
        abstract_ref = elem.find(qn("w:abstractNumId"))
        assert abstract_ref.get(qn("w:val")) == "3"


class TestBuildLevelOverride:
    """Tests for build_level_override."""

    def test_override_structure(self):
        elem = build_level_override(2, 0, 1)
        assert elem.tag == qn("w:num")
        assert elem.get(qn("w:numId")) == "2"

        override = elem.find(qn("w:lvlOverride"))
        assert override is not None
        assert override.get(qn("w:ilvl")) == "0"

        start = override.find(qn("w:startOverride"))
        assert start is not None
        assert start.get(qn("w:val")) == "1"

    def test_different_level(self):
        elem = build_level_override(3, 2, 5)
        override = elem.find(qn("w:lvlOverride"))
        assert override.get(qn("w:ilvl")) == "2"
        start = override.find(qn("w:startOverride"))
        assert start.get(qn("w:val")) == "5"
