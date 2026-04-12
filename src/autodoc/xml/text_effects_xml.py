"""Text effects and character properties XML builders."""
from lxml import etree
from autodoc.xml.namespaces import qn
from autodoc.xml.helpers import sub_element, set_val


def apply_shadow(rpr: etree._Element) -> None:
    """Add shadow effect to run properties."""
    set_val(rpr, 'w:shadow', 'true')


def apply_outline(rpr: etree._Element) -> None:
    """Add outline effect to run properties."""
    set_val(rpr, 'w:outline', 'true')


def apply_emboss(rpr: etree._Element) -> None:
    """Add emboss effect to run properties."""
    set_val(rpr, 'w:emboss', 'true')


def apply_engrave(rpr: etree._Element) -> None:
    """Add engrave (imprint) effect to run properties."""
    set_val(rpr, 'w:imprint', 'true')


def apply_character_spacing(rpr: etree._Element, spacing_pt: float) -> None:
    """Add character spacing to run properties.

    Args:
        rpr: Run properties element
        spacing_pt: Spacing in points, converted to twips (pt * 20)
    """
    twips = int(spacing_pt * 20)
    sub_element(rpr, 'w:spacing', {qn('w:val'): str(twips)})


def apply_small_caps(rpr: etree._Element) -> None:
    """Add small caps to run properties."""
    set_val(rpr, 'w:smallCaps', 'true')


def apply_all_caps(rpr: etree._Element) -> None:
    """Add all caps to run properties."""
    set_val(rpr, 'w:caps', 'true')


def apply_hidden(rpr: etree._Element) -> None:
    """Add hidden (vanish) to run properties."""
    set_val(rpr, 'w:vanish', 'true')


def apply_east_asian_font(rpr: etree._Element, font_name: str) -> None:
    """Set East Asian font on run properties.

    Creates <w:rFonts> element if not present, then sets w:eastAsia attribute.

    Args:
        rpr: Run properties element
        font_name: East Asian font name
    """
    rfonts = rpr.find(qn('w:rFonts'))
    if rfonts is None:
        rfonts = sub_element(rpr, 'w:rFonts')
    rfonts.set(qn('w:eastAsia'), font_name)


def apply_double_strikethrough(rpr: etree._Element) -> None:
    """Add double strikethrough to run properties."""
    set_val(rpr, 'w:dstrike', 'true')
