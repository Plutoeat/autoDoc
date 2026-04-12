"""Watermark XML builder using VML shapes for Word document headers."""
from lxml import etree
from autodoc.xml.namespaces import qn, NSMAP
from autodoc.xml.helpers import make_element, sub_element


def build_text_watermark(text: str = "CONFIDENTIAL",
                         font: str = "\u5b8b\u4f53",
                         color: str = "C0C0C0",
                         size: str = "1pt",
                         rotation: int = -45) -> etree._Element:
    """Build a VML text watermark shape for insertion into a document header.

    Creates a WordArt-style VML shape that renders as a diagonal text watermark.
    The returned element should be placed inside a header paragraph.

    Args:
        text: The watermark text to display (e.g. "CONFIDENTIAL", "DRAFT").
        font: Font family name for the watermark text. Default is "宋体".
        color: Hex color string (without #) for the watermark fill.
               Default "C0C0C0" (light gray).
        size: Font size for the watermark text (CSS format, e.g. "1pt").
        rotation: Rotation angle in degrees. Default -45 for diagonal.

    Returns:
        A <w:r> element containing a <w:pict> with the VML watermark shape.
        Insert this into a header paragraph: header_para.append(result).
    """
    r = make_element('w:r')
    pict = sub_element(r, 'w:pict')

    # VML namespace URIs
    shape_ns = NSMAP['v']
    office_ns = NSMAP['o']

    # Shape type definition for WordArt text path
    shapetype = etree.SubElement(
        pict,
        f'{{{shape_ns}}}shapetype',
        attrib={
            'id': '_x0000_t136',
            'coordsize': '21600,21600',
            f'{{{office_ns}}}spt': '136',
            'path': 'm@7,l@8,m@5,21600l@6,21600e',
        },
    )

    # The actual watermark shape
    shape = etree.SubElement(
        pict,
        f'{{{shape_ns}}}shape',
        attrib={
            'id': 'PowerPlusWaterMarkObject',
            f'{{{office_ns}}}spid': '_x0000_s2049',
            'type': '#_x0000_t136',
            'style': (
                f'position:absolute;'
                f'margin-left:0;margin-top:0;'
                f'width:468pt;height:234pt;'
                f'z-index:-251657216;'
                f'mso-position-horizontal:center;'
                f'mso-position-horizontal-relative:margin;'
                f'mso-position-vertical:center;'
                f'mso-position-vertical-relative:margin;'
                f'rotation:{rotation}'
            ),
            f'{{{office_ns}}}allowincell': 'f',
            'fillcolor': f'#{color}',
            'stroked': 'f',
        },
    )

    # Fill element
    etree.SubElement(
        shape,
        f'{{{shape_ns}}}fill',
        attrib={
            'opacity': '.5',
        },
    )

    # Text path element -- defines the actual watermark text and font
    etree.SubElement(
        shape,
        f'{{{shape_ns}}}textpath',
        attrib={
            'style': f'font-family:"{font}";font-size:{size}',
            'string': text,
        },
    )

    return r
