"""Tests for autodoc.builders.style_builder module."""
import pytest
from docx import Document
from docx.shared import Pt

from autodoc.builders.style_builder import StyleBuilder
from autodoc.core.document import AutoDocDocument
from autodoc.core.context import BuildContext
from autodoc.schema.models import (
    StyleConfig,
    FontConfig,
    ParagraphFormatConfig,
    DocumentConfig,
    DocumentSpec,
)
from autodoc.xml.namespaces import qn


def _make_context():
    """Create a minimal BuildContext for testing."""
    doc = AutoDocDocument()
    config = DocumentConfig(
        document=DocumentSpec(content=[])
    )
    return BuildContext(document=doc, config=config)


class TestStyleBuilder:
    """Tests for StyleBuilder."""

    def test_add_style_with_font(self):
        context = _make_context()
        builder = StyleBuilder()

        style_config = StyleConfig(
            name="TestStyle",
            method="add",
            font=FontConfig(cn="黑体", en="Arial", size="三号", bold=True),
        )
        builder.build(context, style_config)

        doc = context.document.doc
        style = doc.styles["TestStyle"]
        assert style is not None
        assert style.font.name == "Arial"
        assert style.font.size == Pt(16)  # 三号 = 16pt
        assert style.font.bold is True

    def test_modify_normal_style(self):
        context = _make_context()
        builder = StyleBuilder()

        style_config = StyleConfig(
            name="Normal",
            method="modify",
            font=FontConfig(cn="宋体", size="小四"),
        )
        builder.build(context, style_config)

        doc = context.document.doc
        style = doc.styles["Normal"]
        assert style.font.size == Pt(12)  # 小四 = 12pt

    def test_east_asian_font_set(self):
        context = _make_context()
        builder = StyleBuilder()

        style_config = StyleConfig(
            name="CJKStyle",
            method="add",
            font=FontConfig(cn="黑体"),
        )
        builder.build(context, style_config)

        style = context.document.doc.styles["CJKStyle"]
        rpr = style.element.find(qn("w:rPr"))
        assert rpr is not None

        rfonts = rpr.find(qn("w:rFonts"))
        assert rfonts is not None
        assert rfonts.get(qn("w:eastAsia")) == "黑体"

    def test_style_registered_in_context(self):
        context = _make_context()
        builder = StyleBuilder()

        style_config = StyleConfig(name="RegTest", method="add")
        builder.build(context, style_config)

        assert "RegTest" in context.style_registry

    def test_add_style_with_paragraph_format(self):
        context = _make_context()
        builder = StyleBuilder()

        style_config = StyleConfig(
            name="Formatted",
            method="add",
            font=FontConfig(cn="宋体", size="小四"),
            paragraph=ParagraphFormatConfig(
                alignment="居中",
                space_before=6,
                space_after=6,
            ),
        )
        builder.build(context, style_config)

        style = context.document.doc.styles["Formatted"]
        from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
        assert style.paragraph_format.alignment == WD_PARAGRAPH_ALIGNMENT.CENTER
