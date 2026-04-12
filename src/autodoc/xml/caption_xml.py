"""Caption and auto-numbering XML builders using SEQ and STYLEREF fields."""
from lxml import etree
from autodoc.xml.namespaces import qn
from autodoc.xml.helpers import make_element, sub_element
from autodoc.xml.field_xml import build_seq_field, build_styleref_field, build_field_simple

# Category label mapping (Chinese labels for common document element types)
CATEGORY_LABELS = {
    "figure": "\u56fe",
    "table": "\u8868",
    "equation": "\u516c\u5f0f",
}


def build_caption_paragraph(text: str, category: str = "figure",
                            style: str | None = None,
                            chapter_prefix: bool = False,
                            chapter_level: int = 1,
                            separator: str = "-") -> etree._Element:
    """Build a caption paragraph with auto-numbering.

    Produces a paragraph like:
    - chapter_prefix=False: "图 1 描述文字"
    - chapter_prefix=True:  "图 1-1 描述文字"

    The number is generated via SEQ fields so that Word auto-updates it.

    Args:
        text: The caption description text.
        category: Category name. Built-in labels: "figure" -> "图",
                  "table" -> "表", "equation" -> "公式". Any other string
                  is used as-is.
        style: Optional paragraph style ID to apply (e.g. "Caption").
        chapter_prefix: If True, prefix the number with the chapter number
                        using a STYLEREF field.
        chapter_level: Heading level for chapter numbering (1-9).
        separator: Character between chapter number and sequence number.

    Returns:
        A <w:p> element with label, auto-number fields, and caption text.
    """
    label = CATEGORY_LABELS.get(category, category)

    p = make_element('w:p')

    # Apply style if provided
    if style:
        ppr = sub_element(p, 'w:pPr')
        sub_element(ppr, 'w:pStyle', {qn('w:val'): style})

    # Label text: "图 "
    r_label = sub_element(p, 'w:r')
    sub_element(r_label, 'w:t', {qn('xml:space'): 'preserve'}, text=f'{label} ')

    if chapter_prefix:
        # STYLEREF field for chapter number
        styleref = build_styleref_field(chapter_level)
        p.append(styleref)

        # Separator
        r_sep = sub_element(p, 'w:r')
        sub_element(r_sep, 'w:t', text=separator)

        # SEQ field with chapter reset
        seq = build_seq_field(category, chapter_sep_level=chapter_level)
        p.append(seq)
    else:
        # SEQ field without chapter prefix
        seq = build_seq_field(category)
        p.append(seq)

    # Caption text
    if text:
        r_text = sub_element(p, 'w:r')
        sub_element(r_text, 'w:t', {qn('xml:space'): 'preserve'}, text=f' {text}')

    return p


def build_equation_number(category: str = "equation",
                          fmt: str = "({number})",
                          chapter_prefix: bool = False,
                          chapter_level: int = 1,
                          separator: str = "-") -> list[etree._Element]:
    """Build equation number runs for right-aligned placement.

    Returns a list of <w:r> and <w:fldSimple> elements that together form
    an equation number like "(1)" or "(1-1)".

    The caller is responsible for placing these elements after a right-aligned
    tab stop in a paragraph. See math_xml.build_formula_with_number().

    Args:
        category: Sequence category name, default "equation".
        fmt: Format string with {number} placeholder. The text before
             {number} is the prefix and after is the suffix.
             Default "({number})" produces "(1)".
        chapter_prefix: If True, include chapter number via STYLEREF.
        chapter_level: Heading level for chapter numbering (1-9).
        separator: Character between chapter number and sequence number.

    Returns:
        A list of XML elements forming the equation number.
    """
    elements = []

    # Parse format string, e.g. "({number})" -> prefix="(", suffix=")"
    if "{number}" in fmt:
        parts = fmt.split("{number}")
        prefix = parts[0]
        suffix = parts[1]
    else:
        prefix = "("
        suffix = ")"

    # Prefix run
    if prefix:
        r_pre = make_element('w:r')
        sub_element(r_pre, 'w:t', text=prefix)
        elements.append(r_pre)

    if chapter_prefix:
        elements.append(build_styleref_field(chapter_level))
        r_sep = make_element('w:r')
        sub_element(r_sep, 'w:t', text=separator)
        elements.append(r_sep)
        elements.append(build_seq_field(category, chapter_sep_level=chapter_level))
    else:
        elements.append(build_seq_field(category))

    # Suffix run
    if suffix:
        r_suf = make_element('w:r')
        sub_element(r_suf, 'w:t', text=suffix)
        elements.append(r_suf)

    return elements
