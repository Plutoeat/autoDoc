"""Caption builder: creates auto-numbered captions for images, tables, and formulas."""
from __future__ import annotations

from autodoc.core.context import BuildContext
from autodoc.schema.models import CaptionConfig
from autodoc.xml import caption_xml
from autodoc.builders.base import BaseBuilder


class CaptionBuilder(BaseBuilder):
    """Creates auto-numbered captions and appends them to the document body."""

    def build(self, context: BuildContext, config: CaptionConfig):
        """Build a caption paragraph and append to the document body.

        Args:
            context: The current build context.
            config: Caption configuration with text, category, numbering options.

        Returns:
            The caption XML element that was appended.
        """
        doc = context.document

        caption_para = caption_xml.build_caption_paragraph(
            text=config.text,
            category=config.category,
            style=config.style,
            chapter_prefix=config.chapter_prefix,
            chapter_level=config.chapter_level,
            separator=config.separator,
        )

        doc.body.append(caption_para)
        return caption_para
