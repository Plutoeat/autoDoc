"""Comment/annotation builder."""
from __future__ import annotations
from autodoc.builders.base import BaseBuilder
from autodoc.core.context import BuildContext
from autodoc.xml.comment_xml import (
    build_comment_range_start, build_comment_range_end,
    build_comment_reference, build_comment, _next_comment_id,
)


class CommentBuilder(BaseBuilder):
    """Builds comments/annotations on text."""

    def build(self, context: BuildContext, config) -> None:
        """Add a comment to the document.

        Creates a paragraph with the commented text, wrapped in
        comment range markers, with a comment reference.
        """
        comment_id = _next_comment_id()
        doc = context.document.doc

        # Add paragraph with comment range
        p = doc.add_paragraph()
        p_elem = p._element

        # Comment range start
        p_elem.append(build_comment_range_start(comment_id))

        # The text being commented on
        run = p.add_run(config.text)

        # Comment range end
        p_elem.append(build_comment_range_end(comment_id))

        # Comment reference
        p_elem.append(build_comment_reference(comment_id))
