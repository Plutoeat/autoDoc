"""Structured Document Tag (SDT / Content Control) XML builder."""
from lxml import etree
from autodoc.xml.namespaces import qn
from autodoc.xml.helpers import make_element, sub_element


def build_sdt(sdt_type: str = "plain_text", tag: str = "", title: str = "",
              text: str = "", options: list[str] = None,
              date_format: str | None = None) -> etree._Element:
    """Build a structured document tag (content control).

    sdt_type: plain_text, rich_text, date, dropdown
    """
    sdt = make_element('w:sdt')

    # SDT properties
    sdt_pr = sub_element(sdt, 'w:sdtPr')
    if tag:
        sub_element(sdt_pr, 'w:tag', {qn('w:val'): tag})
    if title:
        sub_element(sdt_pr, 'w:alias', {qn('w:val'): title})

    # Type-specific properties
    if sdt_type == "plain_text":
        sub_element(sdt_pr, 'w:text')
    elif sdt_type == "rich_text":
        pass  # No additional element needed
    elif sdt_type == "date":
        date_elem = sub_element(sdt_pr, 'w:date')
        if date_format:
            sub_element(date_elem, 'w:dateFormat', {qn('w:val'): date_format})
    elif sdt_type == "dropdown":
        dd = sub_element(sdt_pr, 'w:dropDownList')
        for opt in (options or []):
            sub_element(dd, 'w:listItem', {
                qn('w:displayText'): opt,
                qn('w:value'): opt,
            })

    # SDT content
    sdt_content = sub_element(sdt, 'w:sdtContent')
    p = sub_element(sdt_content, 'w:p')
    if text:
        r = sub_element(p, 'w:r')
        sub_element(r, 'w:t', text=text)

    return sdt
