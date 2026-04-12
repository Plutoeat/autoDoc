"""Border XML builders for paragraph, table, cell, and page borders."""
from lxml import etree
from autodoc.xml.namespaces import qn
from autodoc.xml.helpers import make_element, sub_element
from autodoc.units.converter import eighths_pt


def build_border_element(tag: str, style: str, width_pt: float, color: str, spacing_pt: float = 1) -> etree._Element:
    """Create a single border element.

    Args:
        tag: Namespace-prefixed tag like 'w:top'
        style: Border style, e.g. 'single', 'double', 'dashed'
        width_pt: Border width in points, converted to eighth-points for sz attr
        color: Border color as hex string (e.g. '000000')
        spacing_pt: Spacing in points

    Returns:
        Border element, e.g. <w:top w:val="single" w:sz="4" w:space="1" w:color="000000"/>
    """
    attrib = {
        qn('w:val'): style,
        qn('w:sz'): str(eighths_pt(width_pt)),
        qn('w:space'): str(int(spacing_pt)),
        qn('w:color'): color,
    }
    return make_element(tag, attrib)


def _build_borders_container(container_tag: str, config: dict, valid_sides: list[str],
                             container_attrib: dict[str, str] | None = None) -> etree._Element:
    """Internal helper to build a borders container element from config.

    Args:
        container_tag: The container element tag, e.g. 'w:pBdr'
        config: Dict with border side keys. Each value is a dict with
                keys: style, width, color, spacing (optional).
                Special key 'all' applies the same config to all valid_sides.
        valid_sides: List of valid side tag names (without namespace prefix),
                     e.g. ['top', 'bottom', 'left', 'right']
        container_attrib: Optional attributes for the container element

    Returns:
        The container element with border children.
    """
    container = make_element(container_tag, container_attrib)

    # Handle 'all' shorthand
    if 'all' in config:
        all_cfg = config['all']
        for side in valid_sides:
            if side not in config:
                config[side] = all_cfg

    for side in valid_sides:
        side_cfg = config.get(side)
        if side_cfg is None:
            continue
        style = side_cfg.get('style', 'single')
        width = side_cfg.get('width', 0.5)
        color = side_cfg.get('color', '000000')
        spacing = side_cfg.get('spacing', 1)
        border_elem = build_border_element(f'w:{side}', style, width, color, spacing)
        container.append(border_elem)

    return container


def build_paragraph_borders(config: dict) -> etree._Element:
    """Build paragraph borders element.

    Args:
        config: Dict with keys: top, bottom, left, right, between.
                Each value is a dict with style, width, color, spacing keys, or None.

    Returns:
        <w:pBdr> element with border children.
    """
    return _build_borders_container('w:pBdr', config,
                                    ['top', 'bottom', 'left', 'right', 'between'])


def build_table_borders(config: dict) -> etree._Element:
    """Build table borders element.

    Args:
        config: Dict with keys: top, bottom, left, right, insideH, insideV
                (or 'all' shorthand to apply same config to all sides).

    Returns:
        <w:tblBorders> element with border children.
    """
    return _build_borders_container('w:tblBorders', config,
                                    ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'])


def build_cell_borders(config: dict) -> etree._Element:
    """Build cell borders element.

    Args:
        config: Dict with keys: top, bottom, left, right.

    Returns:
        <w:tcBorders> element with border children.
    """
    tc_borders = _build_borders_container('w:tcBorders', config,
                                    ['top', 'left', 'bottom', 'right'])
    if config.get("tl_to_br"):
        tc_borders.append(build_border_element("w:tl2br", **config["tl_to_br"]))
    if config.get("tr_to_bl"):
        tc_borders.append(build_border_element("w:tr2bl", **config["tr_to_bl"]))
    return tc_borders


def build_page_borders(config: dict) -> etree._Element:
    """Build page borders element.

    Args:
        config: Dict with keys: top, bottom, left, right.

    Returns:
        <w:pgBorders> element with w:offsetFrom="page" attribute.
    """
    return _build_borders_container('w:pgBorders', config,
                                    ['top', 'left', 'bottom', 'right'],
                                    container_attrib={qn('w:offsetFrom'): 'page'})


def build_shading(color_hex: str) -> etree._Element:
    """Build a shading element.

    Args:
        color_hex: Fill color as hex string (e.g. 'FF0000')

    Returns:
        <w:shd w:val="clear" w:color="auto" w:fill="XXXXXX"/> element.
    """
    return make_element('w:shd', {
        qn('w:val'): 'clear',
        qn('w:color'): 'auto',
        qn('w:fill'): color_hex,
    })
