"""DrawingML inline and anchor scaffolding for images in OOXML."""
from lxml import etree
from autodoc.xml.namespaces import qn, NSMAP
from autodoc.xml.helpers import make_element, sub_element
from autodoc.units.converter import pt_to_emu

# Module-level counter for unique drawing IDs
_drawing_id = 0

_PIC_URI = "http://schemas.openxmlformats.org/drawingml/2006/picture"


def _next_id() -> int:
    """Return the next unique drawing ID."""
    global _drawing_id
    _drawing_id += 1
    return _drawing_id


def _build_pic_element(r_id: str, width_emu: int, height_emu: int,
                       image_name: str = "Picture",
                       transparency: float | None = None,
                       crop: dict | None = None,
                       rotation_degrees: float | None = None,
                       border: dict | None = None) -> etree._Element:
    """Build the <pic:pic> element shared by inline and anchor drawings.

    Args:
        r_id: Relationship ID for the embedded image.
        width_emu: Image width in EMUs.
        height_emu: Image height in EMUs.
        image_name: Name for the picture.
        transparency: 0.0-1.0, applied as alphaModFix.
        crop: Dict with keys left, right, top, bottom (percentages 0-100).
        rotation_degrees: Rotation in degrees.
        border: Dict with style, width (pt), color for line element.

    Returns:
        A <pic:pic> element.
    """
    pic = make_element('pic:pic')

    # nvPicPr
    nv = sub_element(pic, 'pic:nvPicPr')
    sub_element(nv, 'pic:cNvPr', {
        'id': '0',
        'name': image_name,
    })
    sub_element(nv, 'pic:cNvPicPr')

    # blipFill
    blip_fill = sub_element(pic, 'pic:blipFill')
    blip_attrib = {qn('r:embed'): r_id}
    blip = sub_element(blip_fill, 'a:blip', blip_attrib)

    if transparency is not None and 0.0 < transparency <= 1.0:
        amt = int((1.0 - transparency) * 100000)
        sub_element(blip, 'a:alphaModFix', {'amt': str(amt)})

    if crop is not None:
        crop_attrib = {}
        for side in ('l', 'r', 't', 'b'):
            full_name = {'l': 'left', 'r': 'right', 't': 'top', 'b': 'bottom'}[side]
            val = crop.get(full_name, 0)
            if val:
                crop_attrib[side] = str(int(val * 1000))
        if crop_attrib:
            sub_element(blip_fill, 'a:srcRect', crop_attrib)

    stretch = sub_element(blip_fill, 'a:stretch')
    sub_element(stretch, 'a:fillRect')

    # spPr
    sp_pr = sub_element(pic, 'pic:spPr')

    xfrm_attrib = {}
    if rotation_degrees is not None:
        rot_val = int(rotation_degrees * 60000)
        xfrm_attrib['rot'] = str(rot_val)

    xfrm = sub_element(sp_pr, 'a:xfrm', xfrm_attrib if xfrm_attrib else None)
    sub_element(xfrm, 'a:off', {'x': '0', 'y': '0'})
    sub_element(xfrm, 'a:ext', {'cx': str(width_emu), 'cy': str(height_emu)})

    prst_geom = sub_element(sp_pr, 'a:prstGeom', {'prst': 'rect'})
    sub_element(prst_geom, 'a:avLst')

    if border is not None:
        border_width = pt_to_emu(border.get('width', 1.0))
        ln = sub_element(sp_pr, 'a:ln', {'w': str(border_width)})
        solid_fill = sub_element(ln, 'a:solidFill')
        sub_element(solid_fill, 'a:srgbClr', {'val': border.get('color', '000000')})

    return pic


def _build_graphic(r_id: str, width_emu: int, height_emu: int,
                   image_name: str = "Picture",
                   transparency: float | None = None,
                   crop: dict | None = None,
                   rotation_degrees: float | None = None,
                   border: dict | None = None) -> etree._Element:
    """Build the <a:graphic> element wrapping the picture."""
    graphic = make_element('a:graphic')
    graphic_data = sub_element(graphic, 'a:graphicData', {'uri': _PIC_URI})

    pic = _build_pic_element(
        r_id, width_emu, height_emu, image_name,
        transparency=transparency, crop=crop,
        rotation_degrees=rotation_degrees, border=border,
    )
    graphic_data.append(pic)
    return graphic


def build_inline_drawing(r_id: str, width_emu: int, height_emu: int,
                         image_name: str = "Picture",
                         alt_text: str = "") -> etree._Element:
    """Build <w:drawing><wp:inline>...</wp:inline></w:drawing> for an inline image.

    Args:
        r_id: Relationship ID for the embedded image.
        width_emu: Image width in EMUs.
        height_emu: Image height in EMUs.
        image_name: Display name for the image.
        alt_text: Alternative text description.

    Returns:
        A <w:drawing> element containing a <wp:inline> child with the full
        DrawingML structure for an inline image.
    """
    drawing = make_element('w:drawing')
    inline = sub_element(drawing, 'wp:inline', {
        'distT': '0',
        'distB': '0',
        'distL': '0',
        'distR': '0',
    })

    sub_element(inline, 'wp:extent', {
        'cx': str(width_emu),
        'cy': str(height_emu),
    })

    doc_id = _next_id()
    sub_element(inline, 'wp:docPr', {
        'id': str(doc_id),
        'name': image_name,
        'descr': alt_text,
    })

    graphic = _build_graphic(r_id, width_emu, height_emu, image_name)
    inline.append(graphic)

    return drawing


def _build_wrap_element(parent: etree._Element, wrap_type: str) -> None:
    """Add the appropriate wrap element to the anchor parent.

    Args:
        parent: The <wp:anchor> element.
        wrap_type: One of "square", "tight", "through", "top_bottom",
                   "behind", "front", "none".
    """
    if wrap_type == "square":
        sub_element(parent, 'wp:wrapSquare', {'wrapText': 'bothSides'})
    elif wrap_type in ("tight", "through"):
        tag = 'wp:wrapTight' if wrap_type == "tight" else 'wp:wrapThrough'
        wrap_el = sub_element(parent, tag, {'wrapText': 'bothSides'})
        polygon = sub_element(wrap_el, 'wp:wrapPolygon', {'edited': '0'})
        sub_element(polygon, 'wp:start', {'x': '0', 'y': '0'})
        sub_element(polygon, 'wp:lineTo', {'x': '21600', 'y': '0'})
        sub_element(polygon, 'wp:lineTo', {'x': '21600', 'y': '21600'})
        sub_element(polygon, 'wp:lineTo', {'x': '0', 'y': '21600'})
        sub_element(polygon, 'wp:lineTo', {'x': '0', 'y': '0'})
    elif wrap_type == "top_bottom":
        sub_element(parent, 'wp:wrapTopAndBottom')
    elif wrap_type in ("behind", "front", "none"):
        sub_element(parent, 'wp:wrapNone')
    else:
        # Default to square
        sub_element(parent, 'wp:wrapSquare', {'wrapText': 'bothSides'})


def build_anchor_drawing(r_id: str, width_emu: int, height_emu: int,
                         wrap_type: str = "square",
                         pos_h: str = "left", pos_v: str = "top",
                         rel_h: str = "column", rel_v: str = "paragraph",
                         offset_x_emu: int = 0, offset_y_emu: int = 0,
                         behind_doc: bool = False,
                         image_name: str = "Picture", alt_text: str = "",
                         transparency: float | None = None,
                         crop: dict | None = None,
                         rotation_degrees: float | None = None,
                         border: dict | None = None,
                         effects: dict | None = None) -> etree._Element:
    """Build <w:drawing><wp:anchor>...</wp:anchor></w:drawing> for a floating image.

    Args:
        r_id: Relationship ID for the embedded image.
        width_emu: Image width in EMUs.
        height_emu: Image height in EMUs.
        wrap_type: Text wrapping mode. One of "square", "tight", "through",
                   "top_bottom", "behind", "front", "none".
        pos_h: Horizontal position name ("left", "center", "right") for
               alignment mode, or ignored when using offset_x_emu.
        pos_v: Vertical position name ("top", "center", "bottom") for
               alignment mode, or ignored when using offset_y_emu.
        rel_h: Horizontal relative-from reference: "page", "margin", "column".
        rel_v: Vertical relative-from reference: "page", "margin", "paragraph".
        offset_x_emu: Absolute horizontal offset in EMUs. If non-zero, used
                      instead of pos_h alignment.
        offset_y_emu: Absolute vertical offset in EMUs. If non-zero, used
                      instead of pos_v alignment.
        behind_doc: If True, place the image behind document text.
        image_name: Display name for the image.
        alt_text: Alternative text description.
        transparency: 0.0-1.0, applied as alphaModFix amt = (1-transparency)*100000.
        crop: Dict with keys left, right, top, bottom (percentages 0-100).
        rotation_degrees: Rotation in degrees, converted to 60000ths for rot attribute.
        border: Dict with style, width (pt), color for a:ln element on pic:spPr.
        effects: Dict with optional keys 'glow', 'soft_edge', 'reflection' for
                 DrawingML effect list on the picture.

    Returns:
        A <w:drawing> element containing a <wp:anchor> child with the full
        DrawingML structure for a floating image.
    """
    # Determine behindDoc value
    if wrap_type == "behind":
        behind_doc_val = "1"
    elif wrap_type == "front":
        behind_doc_val = "0"
    else:
        behind_doc_val = "1" if behind_doc else "0"

    drawing = make_element('w:drawing')
    anchor = sub_element(drawing, 'wp:anchor', {
        'distT': '0',
        'distB': '0',
        'distL': '114300',
        'distR': '114300',
        'simplePos': '0',
        'relativeHeight': '0',
        'behindDoc': behind_doc_val,
        'locked': '0',
        'layoutInCell': '1',
        'allowOverlap': '1',
    })

    # Simple position (required but not used when simplePos="0")
    sub_element(anchor, 'wp:simplePosition', {'x': '0', 'y': '0'})

    # Horizontal positioning
    pos_h_el = sub_element(anchor, 'wp:positionH', {'relativeFrom': rel_h})
    if offset_x_emu != 0:
        sub_element(pos_h_el, 'wp:posOffset', text=str(offset_x_emu))
    else:
        sub_element(pos_h_el, 'wp:align', text=pos_h)

    # Vertical positioning
    pos_v_el = sub_element(anchor, 'wp:positionV', {'relativeFrom': rel_v})
    if offset_y_emu != 0:
        sub_element(pos_v_el, 'wp:posOffset', text=str(offset_y_emu))
    else:
        sub_element(pos_v_el, 'wp:align', text=pos_v)

    # Extent
    sub_element(anchor, 'wp:extent', {
        'cx': str(width_emu),
        'cy': str(height_emu),
    })

    # Wrap element
    _build_wrap_element(anchor, wrap_type)

    # Document properties
    doc_id = _next_id()
    sub_element(anchor, 'wp:docPr', {
        'id': str(doc_id),
        'name': image_name,
        'descr': alt_text,
    })

    # Graphic
    graphic = _build_graphic(
        r_id, width_emu, height_emu, image_name,
        transparency=transparency, crop=crop,
        rotation_degrees=rotation_degrees, border=border,
    )
    anchor.append(graphic)

    # Effects list (applied to the pic:spPr inside the graphic)
    if effects:
        # Find pic:spPr element to append effectLst
        pic_elem = graphic.find('.//' + qn('pic:spPr'))
        if pic_elem is not None:
            effect_lst = sub_element(pic_elem, 'a:effectLst')

            glow = effects.get('glow')
            if glow:
                glow_elem = sub_element(effect_lst, 'a:glow', {
                    'rad': str(glow.get('radius', 228600)),
                })
                glow_clr = sub_element(glow_elem, 'a:srgbClr', {
                    'val': glow.get('color', 'FF0000'),
                })
                sub_element(glow_clr, 'a:alpha', {
                    'val': str(glow.get('alpha', 40000)),
                })

            soft_edge = effects.get('soft_edge')
            if soft_edge:
                sub_element(effect_lst, 'a:softEdge', {
                    'rad': str(soft_edge.get('radius', 63500)),
                })

            reflection = effects.get('reflection')
            if reflection:
                sub_element(effect_lst, 'a:reflection', {
                    'blurRad': str(reflection.get('blur_radius', 6350)),
                    'stA': str(reflection.get('start_alpha', 50000)),
                    'endA': str(reflection.get('end_alpha', 300)),
                    'endPos': str(reflection.get('end_pos', 55500)),
                    'dir': str(reflection.get('direction', 5400000)),
                })

    return drawing
