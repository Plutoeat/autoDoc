"""Hyperlink builder."""
from __future__ import annotations
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from autodoc.builders.base import BaseBuilder
from autodoc.core.context import BuildContext
from autodoc.xml.hyperlink_xml import build_hyperlink_external, build_hyperlink_bookmark


class HyperlinkBuilder(BaseBuilder):
    """Builds hyperlinks (external URLs and internal bookmarks)."""

    def build(self, context: BuildContext, config) -> None:
        """Add a hyperlink to the document."""
        doc = context.document.doc

        if config.url:
            # External hyperlink - need to add relationship
            r_id = doc.part.relate_to(
                config.url,
                RT.HYPERLINK,
                is_external=True,
            )
            hyperlink_elem = build_hyperlink_external(r_id, config.text)
        elif config.bookmark:
            hyperlink_elem = build_hyperlink_bookmark(config.bookmark, config.text)
        else:
            return

        # Add hyperlink to a new paragraph
        p = doc.add_paragraph()
        p._element.append(hyperlink_elem)
