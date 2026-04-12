"""Tests for autodoc.builders.paragraph_builder module."""
import pytest
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT

from autodoc.builders.paragraph_builder import ParagraphBuilder
from autodoc.core.document import AutoDocDocument
from autodoc.core.context import BuildContext
from autodoc.schema.models import (
    ParagraphBlock,
    RunConfig,
    FontConfig,
    ParagraphFormatConfig,
    DocumentConfig,
    DocumentSpec,
)


def _make_context():
    """Create a minimal BuildContext for testing."""
    doc = AutoDocDocument()
    config = DocumentConfig(
        document=DocumentSpec(content=[])
    )
    return BuildContext(document=doc, config=config)


class TestParagraphBuilder:
    """Tests for ParagraphBuilder."""

    def test_simple_paragraph(self):
        context = _make_context()
        builder = ParagraphBuilder()

        block = ParagraphBlock(text="Hello world")
        para = builder.build(context, block)

        assert para.text == "Hello world"

    def test_paragraph_with_runs(self):
        context = _make_context()
        builder = ParagraphBuilder()

        block = ParagraphBlock(
            runs=[
                RunConfig(text="Bold text", font=FontConfig(bold=True)),
                RunConfig(text=" Normal text"),
            ]
        )
        para = builder.build(context, block)

        assert len(para.runs) == 2
        assert para.runs[0].text == "Bold text"
        assert para.runs[0].font.bold is True
        assert para.runs[1].text == " Normal text"

    def test_paragraph_with_alignment_override(self):
        context = _make_context()
        builder = ParagraphBuilder()

        block = ParagraphBlock(
            text="Centered text",
            alignment="居中",
        )
        para = builder.build(context, block)

        assert para.alignment == WD_PARAGRAPH_ALIGNMENT.CENTER

    def test_paragraph_with_english_alignment(self):
        context = _make_context()
        builder = ParagraphBuilder()

        block = ParagraphBlock(
            text="Right-aligned",
            alignment="right",
        )
        para = builder.build(context, block)

        assert para.alignment == WD_PARAGRAPH_ALIGNMENT.RIGHT

    def test_empty_paragraph(self):
        context = _make_context()
        builder = ParagraphBuilder()

        block = ParagraphBlock()
        para = builder.build(context, block)

        assert para.text == ""
