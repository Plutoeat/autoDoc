"""Footnote and endnote XML builders."""
from lxml import etree
from autodoc.xml.namespaces import qn
from autodoc.xml.helpers import make_element, sub_element


def build_footnote_reference(footnote_id: int) -> etree._Element:
    """Build a footnote reference run to insert in the paragraph.

    <w:r>
      <w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr>
      <w:footnoteReference w:id="{footnote_id}"/>
    </w:r>
    """
    r = make_element('w:r')
    rpr = sub_element(r, 'w:rPr')
    sub_element(rpr, 'w:rStyle', {qn('w:val'): 'FootnoteReference'})
    sub_element(r, 'w:footnoteReference', {qn('w:id'): str(footnote_id)})
    return r


def build_footnote(footnote_id: int, text: str, style: str | None = None) -> etree._Element:
    """Build a footnote element for the footnotes part.

    <w:footnote w:id="{footnote_id}">
      <w:p>
        <w:pPr><w:pStyle w:val="{style or 'FootnoteText'}"/></w:pPr>
        <w:r>
          <w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr>
          <w:footnoteRef/>
        </w:r>
        <w:r><w:t xml:space="preserve"> {text}</w:t></w:r>
      </w:p>
    </w:footnote>
    """
    fn = make_element('w:footnote', {qn('w:id'): str(footnote_id)})
    p = sub_element(fn, 'w:p')
    if style:
        ppr = sub_element(p, 'w:pPr')
        sub_element(ppr, 'w:pStyle', {qn('w:val'): style})
    # Footnote reference mark
    r1 = sub_element(p, 'w:r')
    rpr = sub_element(r1, 'w:rPr')
    sub_element(rpr, 'w:rStyle', {qn('w:val'): 'FootnoteReference'})
    sub_element(r1, 'w:footnoteRef')
    # Footnote text
    r2 = sub_element(p, 'w:r')
    sub_element(r2, 'w:t', {qn('xml:space'): 'preserve'}, text=f' {text}')
    return fn


def build_endnote_reference(endnote_id: int) -> etree._Element:
    """Build an endnote reference run."""
    r = make_element('w:r')
    rpr = sub_element(r, 'w:rPr')
    sub_element(rpr, 'w:rStyle', {qn('w:val'): 'EndnoteReference'})
    sub_element(r, 'w:endnoteReference', {qn('w:id'): str(endnote_id)})
    return r


def build_endnote(endnote_id: int, text: str, style: str | None = None) -> etree._Element:
    """Build an endnote element for the endnotes part."""
    en = make_element('w:endnote', {qn('w:id'): str(endnote_id)})
    p = sub_element(en, 'w:p')
    if style:
        ppr = sub_element(p, 'w:pPr')
        sub_element(ppr, 'w:pStyle', {qn('w:val'): style})
    r1 = sub_element(p, 'w:r')
    rpr = sub_element(r1, 'w:rPr')
    sub_element(rpr, 'w:rStyle', {qn('w:val'): 'EndnoteReference'})
    sub_element(r1, 'w:endnoteRef')
    r2 = sub_element(p, 'w:r')
    sub_element(r2, 'w:t', {qn('xml:space'): 'preserve'}, text=f' {text}')
    return en
