"""Form field XML builders (text input, checkbox, dropdown)."""
from lxml import etree
from autodoc.xml.namespaces import qn
from autodoc.xml.helpers import make_element, sub_element


def build_form_text_field(name: str = "", default: str = "") -> list[etree._Element]:
    """Build a FORMTEXT form field. Returns list of run elements."""
    elements = []

    # Begin field char with ffData
    r1 = make_element('w:r')
    fld_char = sub_element(r1, 'w:fldChar', {qn('w:fldCharType'): 'begin'})
    ff_data = sub_element(fld_char, 'w:ffData')
    if name:
        sub_element(ff_data, 'w:name', {qn('w:val'): name})
    sub_element(ff_data, 'w:enabled')
    text_input = sub_element(ff_data, 'w:textInput')
    if default:
        sub_element(text_input, 'w:default', {qn('w:val'): default})
    elements.append(r1)

    # Instruction
    r2 = make_element('w:r')
    sub_element(r2, 'w:instrText', {qn('xml:space'): 'preserve'}, text=' FORMTEXT ')
    elements.append(r2)

    # Separate
    r3 = make_element('w:r')
    sub_element(r3, 'w:fldChar', {qn('w:fldCharType'): 'separate'})
    elements.append(r3)

    # Default text
    r4 = make_element('w:r')
    sub_element(r4, 'w:t', text=default or '     ')
    elements.append(r4)

    # End
    r5 = make_element('w:r')
    sub_element(r5, 'w:fldChar', {qn('w:fldCharType'): 'end'})
    elements.append(r5)

    return elements


def build_form_checkbox(name: str = "", checked: bool = False) -> list[etree._Element]:
    """Build a FORMCHECKBOX form field."""
    elements = []

    r1 = make_element('w:r')
    fld_char = sub_element(r1, 'w:fldChar', {qn('w:fldCharType'): 'begin'})
    ff_data = sub_element(fld_char, 'w:ffData')
    if name:
        sub_element(ff_data, 'w:name', {qn('w:val'): name})
    sub_element(ff_data, 'w:enabled')
    cb = sub_element(ff_data, 'w:checkBox')
    sub_element(cb, 'w:sizeAuto')
    if checked:
        sub_element(cb, 'w:default', {qn('w:val'): '1'})
    elements.append(r1)

    r2 = make_element('w:r')
    sub_element(r2, 'w:instrText', {qn('xml:space'): 'preserve'}, text=' FORMCHECKBOX ')
    elements.append(r2)

    r3 = make_element('w:r')
    sub_element(r3, 'w:fldChar', {qn('w:fldCharType'): 'separate'})
    elements.append(r3)

    r4 = make_element('w:r')
    sub_element(r4, 'w:fldChar', {qn('w:fldCharType'): 'end'})
    elements.append(r4)

    return elements


def build_form_dropdown(name: str = "", options: list[str] = None, default: str = "") -> list[etree._Element]:
    """Build a FORMDROPDOWN form field."""
    elements = []

    r1 = make_element('w:r')
    fld_char = sub_element(r1, 'w:fldChar', {qn('w:fldCharType'): 'begin'})
    ff_data = sub_element(fld_char, 'w:ffData')
    if name:
        sub_element(ff_data, 'w:name', {qn('w:val'): name})
    sub_element(ff_data, 'w:enabled')
    dd_list = sub_element(ff_data, 'w:ddList')
    for opt in (options or []):
        sub_element(dd_list, 'w:listEntry', {qn('w:val'): opt})
    elements.append(r1)

    r2 = make_element('w:r')
    sub_element(r2, 'w:instrText', {qn('xml:space'): 'preserve'}, text=' FORMDROPDOWN ')
    elements.append(r2)

    r3 = make_element('w:r')
    sub_element(r3, 'w:fldChar', {qn('w:fldCharType'): 'separate'})
    elements.append(r3)

    r4 = make_element('w:r')
    sub_element(r4, 'w:t', text=default or (options[0] if options else ''))
    elements.append(r4)

    r5 = make_element('w:r')
    sub_element(r5, 'w:fldChar', {qn('w:fldCharType'): 'end'})
    elements.append(r5)

    return elements
