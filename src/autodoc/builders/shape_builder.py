"""Basic shape builder."""
from autodoc.builders.base import BaseBuilder
from autodoc.core.context import BuildContext
from autodoc.xml.shape_xml import build_shape
from autodoc.units import get_font_size


class ShapeBuilder(BaseBuilder):
    def build(self, context, config):
        doc = context.document.doc

        font_size = None
        if config.font and config.font.size:
            font_size = get_font_size(config.font.size)

        border_dict = None
        if config.border:
            border_dict = {'width': config.border.width, 'color': config.border.color}

        pos_h, pos_v, rel_h, rel_v = "center", "top", "margin", "paragraph"
        if config.position:
            pos_h = config.position.horizontal
            pos_v = config.position.vertical
            rel_h = config.position.relative_to_h
            rel_v = config.position.relative_to_v

        drawing = build_shape(
            shape_type=config.shape_type,
            width_cm=config.width, height_cm=config.height,
            text=config.text, fill_color=config.fill_color,
            border=border_dict,
            pos_h=pos_h, pos_v=pos_v, rel_h=rel_h, rel_v=rel_v,
            font_size_pt=font_size,
        )

        p = doc.add_paragraph()
        run = p.add_run()
        run._element.append(drawing)
