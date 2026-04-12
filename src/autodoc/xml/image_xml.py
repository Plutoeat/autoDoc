"""High-level image XML builder -- convenience wrapper around drawing.py."""
from autodoc.units.converter import cm_to_emu
from autodoc.xml.drawing import build_inline_drawing, build_anchor_drawing


def _get(config, key, default=None):
    """Get a value from a dict or object attribute."""
    if isinstance(config, dict):
        return config.get(key, default)
    return getattr(config, key, default)


def build_image_drawing(r_id: str, config) -> "etree._Element":
    """Build a complete drawing element for an image block.

    Args:
        r_id: Relationship ID for the embedded image.
        config: Configuration as a dict or object with attributes:
            - width (float, cm, optional, default 5.0)
            - height (float, cm, optional, default 0 meaning auto)
            - placement (str, "inline" or "floating", default "inline")
            - wrapping (str, wrap type for floating, default "square")
            - position (dict or object with pos_h, pos_v, rel_h, rel_v,
              offset_x, offset_y)
            - transparency (float, 0.0-1.0, optional)
            - crop (dict with left/right/top/bottom percentages, optional)
            - rotation (float, degrees, optional)
            - alt_text (str, optional)
            - border (dict with style, width, color, optional)
            - image_name (str, optional)

    Returns:
        A <w:drawing> element ready for insertion into a run or paragraph.
    """
    # Convert dimensions from cm to EMU
    width_cm = _get(config, 'width', None)
    width_emu = cm_to_emu(width_cm) if width_cm else cm_to_emu(5.0)

    height_cm = _get(config, 'height', None)
    height_emu = cm_to_emu(height_cm) if height_cm else 0

    # Common kwargs
    image_name = _get(config, 'image_name', 'Picture') or 'Picture'
    alt_text = _get(config, 'alt_text', '') or ''

    placement = _get(config, 'placement', 'inline')

    if placement == 'floating':
        # Extract position settings
        position = _get(config, 'position', None) or {}
        pos_h = _get(position, 'pos_h', 'left') or 'left'
        pos_v = _get(position, 'pos_v', 'top') or 'top'
        rel_h = _get(position, 'rel_h', 'column') or 'column'
        rel_v = _get(position, 'rel_v', 'paragraph') or 'paragraph'

        offset_x = _get(position, 'offset_x', 0) or 0
        offset_y = _get(position, 'offset_y', 0) or 0
        offset_x_emu = cm_to_emu(offset_x) if offset_x else 0
        offset_y_emu = cm_to_emu(offset_y) if offset_y else 0

        wrapping = _get(config, 'wrapping', 'square') or 'square'
        behind_doc = bool(_get(config, 'behind_doc', False))
        transparency = _get(config, 'transparency', None)
        crop = _get(config, 'crop', None)
        rotation = _get(config, 'rotation', None)
        border = _get(config, 'border', None)
        effects = _get(config, 'effects', None)

        return build_anchor_drawing(
            r_id=r_id,
            width_emu=width_emu,
            height_emu=height_emu,
            wrap_type=wrapping,
            pos_h=pos_h,
            pos_v=pos_v,
            rel_h=rel_h,
            rel_v=rel_v,
            offset_x_emu=offset_x_emu,
            offset_y_emu=offset_y_emu,
            behind_doc=behind_doc,
            image_name=image_name,
            alt_text=alt_text,
            transparency=transparency,
            crop=crop,
            rotation_degrees=rotation,
            border=border,
            effects=effects,
        )
    else:
        # Inline placement
        return build_inline_drawing(
            r_id=r_id,
            width_emu=width_emu,
            height_emu=height_emu,
            image_name=image_name,
            alt_text=alt_text,
        )
