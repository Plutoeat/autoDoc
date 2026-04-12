"""Revision tracking (track changes) XML builder."""
from lxml import etree
from autodoc.xml.namespaces import qn
from autodoc.xml.helpers import make_element, sub_element

_revision_id = 0


def _next_rev_id() -> int:
    global _revision_id
    _revision_id += 1
    return _revision_id


def build_insertion(text: str, author: str = "", date: str | None = None) -> etree._Element:
    """Build an insertion revision element.

    <w:ins w:id="N" w:author="..." w:date="...">
      <w:r><w:t>text</w:t></w:r>
    </w:ins>
    """
    attrib = {qn('w:id'): str(_next_rev_id())}
    if author:
        attrib[qn('w:author')] = author
    if date:
        attrib[qn('w:date')] = date

    ins = make_element('w:ins', attrib)
    r = sub_element(ins, 'w:r')
    sub_element(r, 'w:t', {qn('xml:space'): 'preserve'}, text=text)
    return ins


def build_deletion(text: str, author: str = "", date: str | None = None) -> etree._Element:
    """Build a deletion revision element.

    <w:del w:id="N" w:author="..." w:date="...">
      <w:r><w:delText>text</w:delText></w:r>
    </w:del>
    """
    attrib = {qn('w:id'): str(_next_rev_id())}
    if author:
        attrib[qn('w:author')] = author
    if date:
        attrib[qn('w:date')] = date

    delete = make_element('w:del', attrib)
    r = sub_element(delete, 'w:r')
    sub_element(r, 'w:delText', {qn('xml:space'): 'preserve'}, text=text)
    return delete
