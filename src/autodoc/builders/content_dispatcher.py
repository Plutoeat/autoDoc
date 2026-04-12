"""Content dispatcher: routes content blocks to appropriate builders."""
from __future__ import annotations

from autodoc.core.context import BuildContext
from autodoc.schema.models import (
    ParagraphBlock, HeadingBlock, ImageBlock, TableBlock,
    FormulaBlock, ListBlock, BreakBlock, SectionBlock, TocInsertBlock,
)
from autodoc.builders.base import BaseBuilder
from autodoc.builders.paragraph_builder import ParagraphBuilder
from autodoc.builders.table_builder import TableBuilder
from autodoc.builders.list_builder import ListBuilder
from autodoc.builders.image_builder import ImageBuilder
from autodoc.builders.formula_builder import FormulaBuilder
from autodoc.builders.break_builder import BreakBuilder
from autodoc.builders.toc_builder import TocBuilder
from autodoc.builders.section_builder import SectionBuilder
from autodoc.builders.footnote_builder import FootnoteBuilder
from autodoc.builders.hyperlink_builder import HyperlinkBuilder
from autodoc.builders.textbox_builder import TextBoxBuilder
from autodoc.builders.comment_builder import CommentBuilder


class ContentDispatcher(BaseBuilder):
    """Routes content blocks to the appropriate builder based on block type."""

    def __init__(self):
        self._paragraph_builder = ParagraphBuilder()
        self._table_builder = TableBuilder()
        self._list_builder = ListBuilder()
        self._image_builder = ImageBuilder()
        self._formula_builder = FormulaBuilder()
        self._break_builder = BreakBuilder()
        self._toc_builder = TocBuilder()
        self._section_builder = SectionBuilder()
        self._footnote_builder = FootnoteBuilder()
        self._hyperlink_builder = HyperlinkBuilder()
        self._textbox_builder = TextBoxBuilder()
        self._comment_builder = CommentBuilder()

    def dispatch(self, context: BuildContext, block) -> None:
        """Dispatch a content block to its appropriate builder.

        Args:
            context: The current build context.
            block: A content block (ParagraphBlock, HeadingBlock, etc.)
                   with a ``type`` attribute indicating its kind.
        """
        block_type = getattr(block, 'type', None)

        if block_type == "paragraph":
            self._paragraph_builder.build(context, block)

        elif block_type == "heading":
            self._build_heading(context, block)

        elif block_type == "image":
            self._image_builder.build(context, block)

        elif block_type == "table":
            self._table_builder.build(context, block)

        elif block_type == "formula":
            self._formula_builder.build(context, block)

        elif block_type == "list":
            self._list_builder.build(context, block)

        elif block_type == "break":
            self._break_builder.build(context, block)

        elif block_type == "section":
            self._build_section(context, block)

        elif block_type == "toc_insert":
            self._build_toc_insert(context, block)

        elif block_type == "footnote":
            self._footnote_builder.build_footnote(context, block)

        elif block_type == "endnote":
            self._footnote_builder.build_endnote(context, block)

        elif block_type == "hyperlink":
            self._hyperlink_builder.build(context, block)

        elif block_type == "textbox":
            self._textbox_builder.build(context, block)

        elif block_type == "comment":
            self._comment_builder.build(context, block)

    def _build_heading(self, context: BuildContext, block: HeadingBlock) -> None:
        """Build a heading using ParagraphBuilder with heading style.

        Converts a HeadingBlock into a ParagraphBlock with the appropriate
        heading style and delegates to ParagraphBuilder.
        """
        # Determine heading style
        if block.style:
            style = block.style
        else:
            style = f"Heading {block.level}"

        para_block = ParagraphBlock(
            type="paragraph",
            text=block.text,
            style=style,
        )
        self._paragraph_builder.build(context, para_block)

    def _build_section(self, context: BuildContext, block: SectionBlock) -> None:
        """Build a section break with optional page reconfiguration."""
        from docx.enum.section import WD_SECTION_START

        start_type_map = {
            "new_page": WD_SECTION_START.NEW_PAGE,
            "continuous": WD_SECTION_START.CONTINUOUS,
            "odd_page": WD_SECTION_START.ODD_PAGE,
            "even_page": WD_SECTION_START.EVEN_PAGE,
            "new_column": WD_SECTION_START.NEW_COLUMN,
        }

        start_type = start_type_map.get(block.break_type, WD_SECTION_START.NEW_PAGE)
        new_section = context.document.add_section(start_type)
        context.advance_section()

        # Apply page config to the new section if provided
        if block.page:
            self._section_builder.apply_to_section(new_section, block.page)

    def _build_toc_insert(self, context: BuildContext, block: TocInsertBlock) -> None:
        """Insert a table of contents at the current position.

        Uses the TOC config from the document config if available.
        """
        toc_config = None
        if hasattr(context.config, 'document') and context.config.document:
            toc_config = context.config.document.toc
        self._toc_builder.build(context, toc_config)
