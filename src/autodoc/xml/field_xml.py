"""Field codes XML builders (TOC, page numbers, SEQ, etc.)."""
from lxml import etree
from autodoc.xml.namespaces import qn
from autodoc.xml.helpers import make_element, sub_element


def build_field_simple(instruction: str) -> etree._Element:
    """Create a simple field element.

    Args:
        instruction: Field instruction string (e.g. ' PAGE ')

    Returns:
        <w:fldSimple w:instr="INSTRUCTION"><w:r><w:t>PLACEHOLDER</w:t></w:r></w:fldSimple>
    """
    fld_simple = make_element('w:fldSimple', {qn('w:instr'): instruction})
    r = sub_element(fld_simple, 'w:r')
    sub_element(r, 'w:t', text='PLACEHOLDER')
    return fld_simple


def build_field_complex(instruction: str, placeholder: str = "") -> list[etree._Element]:
    """Create a complex field sequence as a list of run elements.

    The sequence is: begin fldChar, instrText run, separate fldChar, text run, end fldChar.

    Args:
        instruction: Field instruction string
        placeholder: Optional placeholder text to display

    Returns:
        List of <w:r> elements forming the complex field.
    """
    runs = []

    # Begin field char run
    r_begin = make_element('w:r')
    sub_element(r_begin, 'w:fldChar', {qn('w:fldCharType'): 'begin'})
    runs.append(r_begin)

    # Instruction text run
    r_instr = make_element('w:r')
    instr_text = sub_element(r_instr, 'w:instrText', {qn('xml:space'): 'preserve'}, text=instruction)
    runs.append(r_instr)

    # Separate field char run
    r_sep = make_element('w:r')
    sub_element(r_sep, 'w:fldChar', {qn('w:fldCharType'): 'separate'})
    runs.append(r_sep)

    # Text/placeholder run
    r_text = make_element('w:r')
    sub_element(r_text, 'w:t', {qn('xml:space'): 'preserve'}, text=placeholder)
    runs.append(r_text)

    # End field char run
    r_end = make_element('w:r')
    sub_element(r_end, 'w:fldChar', {qn('w:fldCharType'): 'end'})
    runs.append(r_end)

    return runs


def build_toc_field(depth: int = 3, hyperlinks: bool = True) -> list[etree._Element]:
    """Create a Table of Contents field.

    Args:
        depth: Heading depth to include (default 3)
        hyperlinks: Whether to include hyperlinks (default True)

    Returns:
        List of <w:r> elements for the TOC complex field.
    """
    instruction = f' TOC \\o "1-{depth}" \\h \\z \\u ' if hyperlinks else f' TOC \\o "1-{depth}" \\z \\u '
    return build_field_complex(instruction, placeholder="[Table of Contents]")


def build_page_number_field() -> list[etree._Element]:
    """Create a page number field.

    Returns:
        List of <w:r> elements for the PAGE complex field.
    """
    return build_field_complex(' PAGE ', placeholder='1')


def build_seq_field(category: str, arabic: bool = True,
                    chapter_sep_level: int | None = None) -> etree._Element:
    """Create a SEQ (sequence) field.

    Args:
        category: Sequence category name (e.g. 'Figure', 'Table')
        arabic: Whether to use arabic numbering (default True)
        chapter_sep_level: Optional heading level for chapter-based numbering

    Returns:
        <w:fldSimple> element with SEQ instruction.
    """
    fmt = ' \\* ARABIC' if arabic else ''
    if chapter_sep_level is not None:
        instruction = f' SEQ {category}{fmt} \\s {chapter_sep_level} '
    else:
        instruction = f' SEQ {category}{fmt} '
    return build_field_simple(instruction)


def build_styleref_field(level: int) -> etree._Element:
    """Create a STYLEREF field for chapter number references.

    Args:
        level: Heading level to reference

    Returns:
        <w:fldSimple> element with STYLEREF instruction.
    """
    instruction = f' STYLEREF {level} \\s '
    return build_field_simple(instruction)


def build_xe_field(entry: str) -> etree._Element:
    """Build an XE (index entry) field."""
    return build_field_simple(f' XE "{entry}" ')


def build_index_field() -> list[etree._Element]:
    """Build an INDEX field."""
    return build_field_complex(' INDEX \\h "A" \\c "2" ')
