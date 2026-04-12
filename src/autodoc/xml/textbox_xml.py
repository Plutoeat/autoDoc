"""Text box (floating text frame) XML builder."""
from lxml import etree
from autodoc.xml.namespaces import qn, NSMAP
from autodoc.xml.helpers import make_element, sub_element
from autodoc.units.converter import cm_to_emu, pt_to_emu


def build_textbox(text: str, width_cm: float = 5.0, height_cm: float = 3.0,
                  pos_h: str = "center", pos_v: str = "top",
                  rel_h: str = "margin", rel_v: str = "paragraph",
                  border: dict | None = None,
                  shading: str | None = None,
                  font_size_pt: float | None = None) -> etree._Element:
    """Build a floating text box using DrawingML wordprocessingShape.

    Returns a <w:drawing> element containing a wp:anchor with a text box shape.
    """
    width_emu = cm_to_emu(width_cm)
    height_emu = cm_to_emu(height_cm)

    drawing = make_element('w:drawing')

    # Anchor
    anchor = sub_element(drawing, 'wp:anchor', {
        'distT': '0', 'distB': '0', 'distL': '114300', 'distR': '114300',
        'simplePos': '0', 'relativeHeight': '251659264',
        'behindDoc': '0', 'locked': '0', 'layoutInCell': '1', 'allowOverlap': '1',
    })

    sub_element(anchor, 'wp:simplePosition', {'x': '0', 'y': '0'})

    # Position
    pos_h_elem = sub_element(anchor, 'wp:positionH', {'relativeFrom': rel_h})
    sub_element(pos_h_elem, 'wp:align', text=pos_h)
    pos_v_elem = sub_element(anchor, 'wp:positionV', {'relativeFrom': rel_v})
    sub_element(pos_v_elem, 'wp:align', text=pos_v)

    sub_element(anchor, 'wp:extent', {'cx': str(width_emu), 'cy': str(height_emu)})
    sub_element(anchor, 'wp:wrapSquare', {'wrapText': 'bothSides'})
    sub_element(anchor, 'wp:docPr', {'id': '100', 'name': 'Text Box'})

    # Graphic
    graphic = sub_element(anchor, 'a:graphic')
    graphic_data = sub_element(graphic, 'a:graphicData', {
        'uri': 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape'
    })

    # WordprocessingShape
    wsp = sub_element(graphic_data, 'wps:wsp')
    sub_element(wsp, 'wps:cNvSpPr', {'txBox': '1'})

    # Shape properties
    sppr = sub_element(wsp, 'wps:spPr')
    xfrm = sub_element(sppr, 'a:xfrm')
    sub_element(xfrm, 'a:off', {'x': '0', 'y': '0'})
    sub_element(xfrm, 'a:ext', {'cx': str(width_emu), 'cy': str(height_emu)})
    sub_element(sub_element(sppr, 'a:prstGeom', {'prst': 'rect'}), 'a:avLst')

    # Fill
    if shading:
        solid = sub_element(sppr, 'a:solidFill')
        sub_element(solid, 'a:srgbClr', {'val': shading})
    else:
        sub_element(sppr, 'a:noFill')

    # Border
    if border:
        ln = sub_element(sppr, 'a:ln', {'w': str(pt_to_emu(border.get('width', 0.5)))})
        solid = sub_element(ln, 'a:solidFill')
        sub_element(solid, 'a:srgbClr', {'val': border.get('color', '000000')})
    else:
        ln = sub_element(sppr, 'a:ln')
        sub_element(ln, 'a:noFill')

    # Text body
    txbx = sub_element(wsp, 'wps:txbx')
    txbx_content = sub_element(txbx, 'w:txbxContent')
    p = sub_element(txbx_content, 'w:p')
    r = sub_element(p, 'w:r')
    if font_size_pt:
        rpr = sub_element(r, 'w:rPr')
        sub_element(rpr, 'w:sz', {qn('w:val'): str(int(font_size_pt * 2))})
    sub_element(r, 'w:t', text=text)

    # Body properties
    sub_element(wsp, 'wps:bodyPr', {
        'rot': '0', 'vert': 'horz', 'wrap': 'square',
        'lIns': '91440', 'tIns': '45720', 'rIns': '91440', 'bIns': '45720',
        'anchor': 't', 'anchorCtr': '0',
    })

    return drawing
