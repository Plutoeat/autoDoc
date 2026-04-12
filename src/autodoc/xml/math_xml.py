"""LaTeX formula to OMML conversion.

Pipeline: LaTeX -> MathML (via latex2mathml) -> OMML (via XSLT with MML2OMML.xsl)
"""
from pathlib import Path
from lxml import etree
from autodoc.xml.namespaces import qn
from autodoc.xml.helpers import make_element, sub_element

_xslt_transform = None


def _load_xslt() -> etree.XSLT:
    """Lazy-load the MML2OMML.xsl stylesheet.

    Looks for the stylesheet at autodoc/resources/MML2OMML.xsl.

    Returns:
        An lxml XSLT transformer.

    Raises:
        FileNotFoundError: If MML2OMML.xsl is not found.
    """
    global _xslt_transform
    if _xslt_transform is None:
        xsl_path = Path(__file__).parent.parent / "resources" / "MML2OMML.xsl"
        if not xsl_path.exists():
            raise FileNotFoundError(
                f"MML2OMML.xsl not found at {xsl_path}. "
                "Please place the Microsoft MML2OMML.xsl stylesheet in the resources directory."
            )
        xsl_tree = etree.parse(str(xsl_path))
        _xslt_transform = etree.XSLT(xsl_tree)
    return _xslt_transform


def latex_to_omml(latex_str: str) -> etree._Element:
    """Convert LaTeX formula string to OMML element.

    Uses latex2mathml to convert LaTeX to MathML, then applies the
    MML2OMML.xsl XSLT stylesheet to produce an <m:oMath> element.

    Args:
        latex_str: A LaTeX math expression (without delimiters),
                   e.g. "x^2 + y^2 = z^2".

    Returns:
        An <m:oMath> element suitable for insertion into a Word document.

    Raises:
        FileNotFoundError: If MML2OMML.xsl is not available.
        ImportError: If latex2mathml is not installed.
    """
    import latex2mathml.converter

    mathml_str = latex2mathml.converter.convert(latex_str)
    mathml_tree = etree.fromstring(mathml_str.encode('utf-8'))
    xslt = _load_xslt()
    omml_tree = xslt(mathml_tree)
    return omml_tree.getroot()


def build_formula_paragraph(latex_str: str, display: str = "inline") -> etree._Element:
    """Build an element containing a formula.

    For display="block": wraps the OMML in <m:oMathPara> for display mode.
    For display="inline": returns the <m:oMath> element directly (caller
    adds it to a paragraph).

    If MML2OMML.xsl is not available or conversion fails, creates a
    fallback text placeholder paragraph.

    Args:
        latex_str: LaTeX math expression string.
        display: "inline" or "block". Block mode centers the formula.

    Returns:
        An XML element -- either <m:oMathPara>, <m:oMath>, or a fallback
        <w:p> with the formula as plain text.
    """
    try:
        omml = latex_to_omml(latex_str)
    except (FileNotFoundError, ImportError, Exception):
        # Fallback: create a text placeholder
        p = make_element('w:p')
        r = sub_element(p, 'w:r')
        sub_element(r, 'w:t', text=f'[Formula: {latex_str}]')
        return p

    if display == "block":
        # Wrap in oMathPara for display mode
        omath_para = make_element('m:oMathPara')
        omath_para.append(omml)
        return omath_para
    else:
        return omml


def build_formula_with_number(latex_str: str, seq_elements: list) -> etree._Element:
    """Build a paragraph with centered formula and right-aligned equation number.

    Uses tab stops to position the formula at the center and the equation
    number at the right margin:
    - Center tab at 4680 twips (approx half of standard 9360 twip page width)
    - Right tab at 9360 twips (right margin)

    Args:
        latex_str: LaTeX math expression string.
        seq_elements: List of XML elements (runs and field elements) forming
                      the equation number, e.g. "(1)" or "(1-1)". Typically
                      produced by caption_xml.build_equation_number().

    Returns:
        A <w:p> element with tab-positioned formula and equation number.
    """
    p = make_element('w:p')
    ppr = sub_element(p, 'w:pPr')
    tabs = sub_element(ppr, 'w:tabs')
    sub_element(tabs, 'w:tab', {qn('w:val'): 'center', qn('w:pos'): '4680'})
    sub_element(tabs, 'w:tab', {qn('w:val'): 'right', qn('w:pos'): '9360'})

    # First tab (move to center)
    r1 = sub_element(p, 'w:r')
    sub_element(r1, 'w:tab')

    # Formula
    try:
        omml = latex_to_omml(latex_str)
        p.append(omml)
    except Exception:
        r_fallback = sub_element(p, 'w:r')
        sub_element(r_fallback, 'w:t', text=f'[Formula: {latex_str}]')

    # Second tab (move to right)
    r2 = sub_element(p, 'w:r')
    sub_element(r2, 'w:tab')

    # Equation number elements
    for elem in seq_elements:
        p.append(elem)

    return p
