"""Common XML element creation utilities."""
from lxml import etree
from autodoc.xml.namespaces import qn, nsmap

def make_element(tag: str, attrib: dict[str, str] | None = None, text: str | None = None) -> etree._Element:
    """Create an XML element with qualified tag name.

    Args:
        tag: Namespace-prefixed tag like 'w:p'
        attrib: Optional attributes dict with qualified keys
        text: Optional text content
    """
    elem = etree.SubElement(etree.Element('_dummy'), qn(tag))
    # Detach from dummy parent
    elem.getparent().remove(elem)
    if attrib:
        for k, v in attrib.items():
            elem.set(k, v)
    if text is not None:
        elem.text = text
    return elem


def sub_element(parent: etree._Element, tag: str, attrib: dict[str, str] | None = None, text: str | None = None) -> etree._Element:
    """Add a child element to parent.

    Args:
        parent: Parent element
        tag: Namespace-prefixed tag like 'w:r'
        attrib: Optional attributes with qualified keys
        text: Optional text content
    """
    elem = etree.SubElement(parent, qn(tag))
    if attrib:
        for k, v in attrib.items():
            elem.set(k, v)
    if text is not None:
        elem.text = text
    return elem


def set_val(parent: etree._Element, tag: str, value: str) -> etree._Element:
    """Add a child element with w:val attribute.

    Example: set_val(rpr, 'w:b', 'true') -> <w:b w:val="true"/>
    """
    return sub_element(parent, tag, {qn('w:val'): value})
