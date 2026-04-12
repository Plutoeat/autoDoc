"""Text box builder."""
from __future__ import annotations
from autodoc.builders.base import BaseBuilder
from autodoc.core.context import BuildContext
from autodoc.xml.textbox_xml import build_textbox
from autodoc.units import get_font_size


class TextBoxBuilder(BaseBuilder):
    """Builds floating text boxes."""

    def build(self, context: BuildContext, config) -> None:
        """Add a floating text box to the document."""
        doc = context.document.doc

        font_size = None
        if config.font and config.font.size:
            font_size = get_font_size(config.font.size)

        border_dict = None
        if config.border:
            border_dict = {
                'width': config.border.width,
                'color': config.border.color,
            }

        pos_h = "center"
        pos_v = "top"
        rel_h = "margin"
        rel_v = "paragraph"
        if config.position:
            pos_h = config.position.horizontal
            pos_v = config.position.vertical
            rel_h = config.position.relative_to_h
            rel_v = config.position.relative_to_v

        drawing = build_textbox(
            text=config.text,
            width_cm=config.width,
            height_cm=config.height,
            pos_h=pos_h,
            pos_v=pos_v,
            rel_h=rel_h,
            rel_v=rel_v,
            border=border_dict,
            shading=config.shading,
            font_size_pt=font_size,
        )

        # Add to a new paragraph
        p = doc.add_paragraph()
        run = p.add_run()
        run._element.append(drawing)
