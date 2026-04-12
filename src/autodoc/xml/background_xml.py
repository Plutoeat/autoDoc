"""Page background XML builder."""
from lxml import etree
from autodoc.xml.namespaces import qn
from autodoc.xml.helpers import make_element, sub_element


def build_page_background(color: str) -> etree._Element:
    """Build a page background color element.

    <w:background w:color="{color}" w:themeColor="background1"/>

    This element is added as a child of the w:document element.
    """
    return make_element('w:background', {
        qn('w:color'): color,
    })
