"""Hyperlink XML builders."""
from lxml import etree
from autodoc.xml.namespaces import qn, NSMAP
from autodoc.xml.helpers import make_element, sub_element


def build_hyperlink_external(r_id: str, text: str, font_elements: list | None = None) -> etree._Element:
    """Build an external hyperlink element.

    <w:hyperlink r:id="{r_id}">
      <w:r>
        <w:rPr>
          <w:rStyle w:val="Hyperlink"/>
        </w:rPr>
        <w:t>{text}</w:t>
      </w:r>
    </w:hyperlink>
    """
    hyperlink = make_element('w:hyperlink', {qn('r:id'): r_id})
    r = sub_element(hyperlink, 'w:r')
    rpr = sub_element(r, 'w:rPr')
    sub_element(rpr, 'w:rStyle', {qn('w:val'): 'Hyperlink'})
    if font_elements:
        for fe in font_elements:
            rpr.append(fe)
    sub_element(r, 'w:t', text=text)
    return hyperlink


def build_hyperlink_bookmark(bookmark_name: str, text: str) -> etree._Element:
    """Build an internal hyperlink (to a bookmark).

    <w:hyperlink w:anchor="{bookmark_name}">
      <w:r>
        <w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr>
        <w:t>{text}</w:t>
      </w:r>
    </w:hyperlink>
    """
    hyperlink = make_element('w:hyperlink', {qn('w:anchor'): bookmark_name})
    r = sub_element(hyperlink, 'w:r')
    rpr = sub_element(r, 'w:rPr')
    sub_element(rpr, 'w:rStyle', {qn('w:val'): 'Hyperlink'})
    sub_element(r, 'w:t', text=text)
    return hyperlink
