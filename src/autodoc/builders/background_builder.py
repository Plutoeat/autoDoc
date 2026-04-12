"""Page background builder."""
from __future__ import annotations
from autodoc.builders.base import BaseBuilder
from autodoc.core.context import BuildContext
from autodoc.xml.background_xml import build_page_background
from autodoc.xml.watermark_xml import build_text_watermark


class BackgroundBuilder(BaseBuilder):
    """Builds page background color and watermark."""

    def build(self, context: BuildContext, config) -> None:
        """Apply page background settings."""
        doc = context.document.doc

        # Page background color
        if config.color:
            bg = build_page_background(config.color)
            # Insert as first child of w:document, before w:body
            doc_elem = doc.element
            body = doc_elem.body
            doc_elem.insert(list(doc_elem).index(body), bg)

        # Watermark text (added to header)
        if config.watermark_text:
            for section in doc.sections:
                header = section.header
                header.is_linked_to_previous = False
                p = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
                wm = build_text_watermark(
                    text=config.watermark_text,
                    font=config.watermark_font,
                    color=config.watermark_color,
                    rotation=config.watermark_rotation,
                )
                p._element.append(wm)
