"""List numbering definitions XML builders."""
from lxml import etree
from autodoc.xml.namespaces import qn
from autodoc.xml.helpers import make_element, sub_element, set_val

DEFAULT_BULLETS = ["●", "○", "■", "◆", "►", "•", "‣", "⁃", "∙"]


def build_abstract_num(abstract_num_id: int, list_type: str,
                       levels: list[dict] | None = None,
                       num_levels: int = 9) -> etree._Element:
    """Create an abstractNum element with level definitions.

    Args:
        abstract_num_id: Unique ID for this abstract numbering definition
        list_type: 'bullet' or 'number'
        levels: Optional list of level config dicts. Each dict may contain:
                - format: numFmt value (e.g. 'decimal', 'bullet')
                - bullet: bullet character (for bullet type)
                - text: lvlText value (e.g. '%1.')
                - indent: left indent in twips
        num_levels: Number of levels to generate (default 9)

    Returns:
        <w:abstractNum> element with <w:lvl> children.
    """
    abstract_num = make_element('w:abstractNum', {
        qn('w:abstractNumId'): str(abstract_num_id),
    })

    # Add multiLevelType
    set_val(abstract_num, 'w:multiLevelType', 'hybridMultilevel')

    for i in range(num_levels):
        lvl = sub_element(abstract_num, 'w:lvl', {qn('w:ilvl'): str(i)})

        if levels and i < len(levels):
            # Use provided level config
            level_cfg = levels[i]
            fmt = level_cfg.get('format', 'bullet' if list_type == 'bullet' else 'decimal')
            set_val(lvl, 'w:numFmt', fmt)

            if 'text' in level_cfg:
                text = level_cfg['text']
            elif 'bullet' in level_cfg:
                text = level_cfg['bullet']
            elif list_type == 'bullet':
                text = DEFAULT_BULLETS[i % len(DEFAULT_BULLETS)]
            else:
                text = f'%{i + 1}.'
            set_val(lvl, 'w:lvlText', text)

            indent = level_cfg.get('indent', (i + 1) * 720)
            set_val(lvl, 'w:lvlJc', 'left')

            # Add pPr with indent
            ppr = sub_element(lvl, 'w:pPr')
            sub_element(ppr, 'w:ind', {
                qn('w:left'): str(indent),
                qn('w:hanging'): '360',
            })

            # For bullet type, add rPr with font for symbol rendering
            if fmt == 'bullet':
                rpr = sub_element(lvl, 'w:rPr')
                sub_element(rpr, 'w:rFonts', {
                    qn('w:ascii'): 'Symbol',
                    qn('w:hAnsi'): 'Symbol',
                    qn('w:hint'): 'default',
                })
        else:
            # Generate default level config
            if list_type == 'bullet':
                set_val(lvl, 'w:numFmt', 'bullet')
                bullet_char = DEFAULT_BULLETS[i % len(DEFAULT_BULLETS)]
                set_val(lvl, 'w:lvlText', bullet_char)
                set_val(lvl, 'w:lvlJc', 'left')

                ppr = sub_element(lvl, 'w:pPr')
                sub_element(ppr, 'w:ind', {
                    qn('w:left'): str((i + 1) * 720),
                    qn('w:hanging'): '360',
                })

                rpr = sub_element(lvl, 'w:rPr')
                sub_element(rpr, 'w:rFonts', {
                    qn('w:ascii'): 'Symbol',
                    qn('w:hAnsi'): 'Symbol',
                    qn('w:hint'): 'default',
                })
            else:
                # Numbered list
                set_val(lvl, 'w:numFmt', 'decimal')
                set_val(lvl, 'w:lvlText', f'%{i + 1}.')
                set_val(lvl, 'w:lvlJc', 'left')

                ppr = sub_element(lvl, 'w:pPr')
                sub_element(ppr, 'w:ind', {
                    qn('w:left'): str((i + 1) * 720),
                    qn('w:hanging'): '360',
                })

    return abstract_num


def build_num(num_id: int, abstract_num_id: int) -> etree._Element:
    """Create a num element referencing an abstract numbering definition.

    Args:
        num_id: Unique numbering ID
        abstract_num_id: ID of the abstract numbering definition to reference

    Returns:
        <w:num w:numId="N"><w:abstractNumId w:val="M"/></w:num>
    """
    num = make_element('w:num', {qn('w:numId'): str(num_id)})
    set_val(num, 'w:abstractNumId', str(abstract_num_id))
    return num


def build_level_override(num_id: int, level: int, start: int) -> etree._Element:
    """Create a num element with a level override for restarting numbering.

    Args:
        num_id: Numbering ID
        level: Level index (0-based)
        start: Starting number for the override

    Returns:
        <w:num> element with <w:lvlOverride> child containing <w:startOverride>.
    """
    num = make_element('w:num', {qn('w:numId'): str(num_id)})
    lvl_override = sub_element(num, 'w:lvlOverride', {qn('w:ilvl'): str(level)})
    set_val(lvl_override, 'w:startOverride', str(start))
    return num
