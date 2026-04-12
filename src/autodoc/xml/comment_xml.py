"""Comment/annotation XML builders."""
from lxml import etree
from autodoc.xml.namespaces import qn
from autodoc.xml.helpers import make_element, sub_element

_comment_id_counter = 0

def _next_comment_id() -> int:
    global _comment_id_counter
    _comment_id_counter += 1
    return _comment_id_counter


def build_comment_range_start(comment_id: int) -> etree._Element:
    """<w:commentRangeStart w:id="N"/>"""
    return make_element('w:commentRangeStart', {qn('w:id'): str(comment_id)})


def build_comment_range_end(comment_id: int) -> etree._Element:
    """<w:commentRangeEnd w:id="N"/>"""
    return make_element('w:commentRangeEnd', {qn('w:id'): str(comment_id)})


def build_comment_reference(comment_id: int) -> etree._Element:
    """Build a comment reference run.

    <w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="N"/></w:r>
    """
    r = make_element('w:r')
    rpr = sub_element(r, 'w:rPr')
    sub_element(rpr, 'w:rStyle', {qn('w:val'): 'CommentReference'})
    sub_element(r, 'w:commentReference', {qn('w:id'): str(comment_id)})
    return r


def build_comment(comment_id: int, text: str, author: str = "", date: str | None = None) -> etree._Element:
    """Build a comment element for the comments part.

    <w:comment w:id="N" w:author="author" w:date="date">
      <w:p>
        <w:r><w:t>{text}</w:t></w:r>
      </w:p>
    </w:comment>
    """
    attrib = {qn('w:id'): str(comment_id)}
    if author:
        attrib[qn('w:author')] = author
    if date:
        attrib[qn('w:date')] = date

    comment = make_element('w:comment', attrib)
    p = sub_element(comment, 'w:p')
    r = sub_element(p, 'w:r')
    sub_element(r, 'w:t', text=text)
    return comment
