"""Tests for autodoc.builders.table_builder module."""
import pytest

from autodoc.builders.table_builder import TableBuilder
from autodoc.core.document import AutoDocDocument
from autodoc.core.context import BuildContext
from autodoc.schema.models import (
    TableBlock,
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


class TestTableBuilder:
    """Tests for TableBuilder."""

    def test_basic_table(self):
        context = _make_context()
        builder = TableBuilder()

        block = TableBlock(rows=3, cols=4)
        table = builder.build(context, block)

        assert len(table.rows) == 3
        assert len(table.columns) == 4

    def test_column_count(self):
        context = _make_context()
        builder = TableBuilder()

        block = TableBlock(rows=2, cols=5)
        table = builder.build(context, block)

        assert len(table.columns) == 5

    def test_single_cell_table(self):
        context = _make_context()
        builder = TableBuilder()

        block = TableBlock(rows=1, cols=1)
        table = builder.build(context, block)

        assert len(table.rows) == 1
        assert len(table.columns) == 1

    def test_table_with_alignment(self):
        context = _make_context()
        builder = TableBuilder()

        block = TableBlock(rows=2, cols=2, alignment="center")
        table = builder.build(context, block)

        from docx.enum.table import WD_TABLE_ALIGNMENT
        assert table.alignment == WD_TABLE_ALIGNMENT.CENTER
