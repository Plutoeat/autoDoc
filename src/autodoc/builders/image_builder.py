"""Image builder: inserts inline and floating images into the document."""
from __future__ import annotations

from docx.shared import Cm

from autodoc.core.context import BuildContext
from autodoc.schema.models import ImageBlock
from autodoc.units.converter import cm_to_emu
from autodoc.xml.namespaces import qn
from autodoc.xml.helpers import sub_element
from autodoc.xml.drawing import build_anchor_drawing
from autodoc.xml.image_xml import build_image_drawing
from autodoc.builders.base import BaseBuilder


class ImageBuilder(BaseBuilder):
    """Inserts inline and floating images into the document."""

    def build(self, context: BuildContext, config: ImageBlock):
        """Build an image element from config.

        For inline images, uses python-docx add_picture API.
        For floating images, builds anchor XML and inserts into a paragraph.

        Args:
            context: The current build context.
            config: Image block configuration.

        Returns:
            The paragraph containing the image.
        """
        doc = context.document

        if config.placement == "inline":
            return self._build_inline(context, config)
        else:
            return self._build_floating(context, config)

    def _build_inline(self, context: BuildContext, config: ImageBlock):
        """Insert an inline image using python-docx API."""
        doc = context.document

        width = Cm(config.width) if config.width else None
        height = Cm(config.height) if config.height else None

        paragraph = doc.doc.add_paragraph()
        run = paragraph.add_run()

        try:
            run.add_picture(config.path, width=width, height=height)
        except Exception:
            # If image can't be loaded, add placeholder text
            run.text = f"[Image: {config.path}]"

        # Handle caption
        if config.caption:
            from autodoc.builders.caption_builder import CaptionBuilder
            CaptionBuilder().build(context, config.caption)

        return paragraph

    def _build_floating(self, context: BuildContext, config: ImageBlock):
        """Insert a floating image using anchor XML."""
        doc = context.document

        # Add image as a relationship to get r_id
        try:
            from docx.shared import Inches
            from docx.opc.constants import RELATIONSHIP_TYPE as RT

            image_part, r_id = doc.doc.part.get_or_add_image_part(config.path)
        except Exception:
            # Fallback: just add a placeholder paragraph
            paragraph = doc.add_paragraph(f"[Floating Image: {config.path}]")
            return paragraph

        # Build position config dict for image_xml
        position = config.position
        pos_config = {
            'width': config.width,
            'height': config.height,
            'placement': 'floating',
            'wrapping': config.wrapping or 'square',
            'alt_text': config.alt_text or '',
            'transparency': config.transparency,
            'rotation': config.rotation,
        }

        if config.crop:
            pos_config['crop'] = {
                'left': config.crop.left,
                'right': config.crop.right,
                'top': config.crop.top,
                'bottom': config.crop.bottom,
            }

        if config.border:
            pos_config['border'] = {
                'style': config.border.style,
                'width': config.border.width,
                'color': config.border.color,
            }

        if getattr(config, 'effects', None):
            effects_dict = {}
            if getattr(config.effects, 'glow', None):
                effects_dict['glow'] = {
                    'radius': getattr(config.effects.glow, 'radius', 228600),
                    'color': getattr(config.effects.glow, 'color', 'FF0000'),
                    'alpha': getattr(config.effects.glow, 'alpha', 40000),
                }
            if getattr(config.effects, 'soft_edge', None):
                effects_dict['soft_edge'] = {
                    'radius': getattr(config.effects.soft_edge, 'radius', 63500),
                }
            if getattr(config.effects, 'reflection', None):
                effects_dict['reflection'] = {
                    'blur_radius': getattr(config.effects.reflection, 'blur_radius', 6350),
                    'start_alpha': getattr(config.effects.reflection, 'start_alpha', 50000),
                    'end_alpha': getattr(config.effects.reflection, 'end_alpha', 300),
                    'end_pos': getattr(config.effects.reflection, 'end_pos', 55500),
                    'direction': getattr(config.effects.reflection, 'direction', 5400000),
                }
            if effects_dict:
                pos_config['effects'] = effects_dict

        if position:
            pos_config['position'] = {
                'pos_h': position.horizontal,
                'pos_v': position.vertical,
                'rel_h': position.relative_to_h,
                'rel_v': position.relative_to_v,
                'offset_x': position.offset_x,
                'offset_y': position.offset_y,
            }

        drawing_element = build_image_drawing(r_id, pos_config)

        # Create a paragraph and insert the drawing
        paragraph = doc.add_paragraph()
        run = paragraph.add_run()
        run._element.append(drawing_element)

        # Handle caption
        if config.caption:
            from autodoc.builders.caption_builder import CaptionBuilder
            CaptionBuilder().build(context, config.caption)

        return paragraph
