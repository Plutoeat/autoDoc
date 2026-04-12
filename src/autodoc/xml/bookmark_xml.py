"""Bookmark and cross-reference XML builders."""
from lxml import etree
from autodoc.xml.namespaces import qn
from autodoc.xml.helpers import make_element, sub_element

_bookmark_id_counter = 0

def _next_bookmark_id() -> int:
    global _bookmark_id_counter
    _bookmark_id_counter += 1
    return _bookmark_id_counter


def build_bookmark_start(name: str, bookmark_id: int | None = None) -> etree._Element:
    """<w:bookmarkStart w:id="N" w:name="name"/>"""
    bid = bookmark_id if bookmark_id is not None else _next_bookmark_id()
    return make_element('w:bookmarkStart', {
        qn('w:id'): str(bid),
        qn('w:name'): name,
    })


def build_bookmark_end(bookmark_id: int) -> etree._Element:
    """<w:bookmarkEnd w:id="N"/>"""
    return make_element('w:bookmarkEnd', {qn('w:id'): str(bookmark_id)})


def build_cross_reference(bookmark_name: str, display_text: str = "") -> list[etree._Element]:
    """Build a cross-reference using REF field code.

    Returns list of run elements forming: <w:fldSimple w:instr=" REF bookmark_name \\h">
    """
    from autodoc.xml.field_xml import build_field_simple
    instruction = f' REF {bookmark_name} \\h '
    field = build_field_simple(instruction)
    if display_text:
        # Override the placeholder text
        for child in field:
            t_elem = child.find(qn('w:t'))
            if t_elem is not None:
                t_elem.text = display_text
    return [field]
