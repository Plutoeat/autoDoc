"""Break builder: inserts line, page, and column breaks."""
from __future__ import annotations

from docx.enum.text import WD_BREAK

from autodoc.core.context import BuildContext
from autodoc.schema.models import BreakBlock
from autodoc.builders.base import BaseBuilder


# Break type mapping
_BREAK_TYPE_MAP = {
    "line": WD_BREAK.LINE,
    "page": WD_BREAK.PAGE,
    "column": WD_BREAK.COLUMN,
}


class BreakBuilder(BaseBuilder):
    """Inserts line, page, and column breaks into the document."""

    def build(self, context: BuildContext, config: BreakBlock) -> None:
        """Build a break element and add it to the document.

        Args:
            context: The current build context.
            config: Break block configuration with break_type.
        """
        doc = context.document

        break_type = _BREAK_TYPE_MAP.get(config.break_type)
        if break_type is None:
            # Default to page break for unknown types
            break_type = WD_BREAK.PAGE

        paragraph = doc.add_paragraph()
        run = paragraph.add_run()
        run.add_break(break_type)
