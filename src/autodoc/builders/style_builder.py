"""Style builder: creates or modifies paragraph styles in a document."""
from __future__ import annotations

from docx.shared import Pt, Cm, RGBColor
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_LINE_SPACING

from autodoc.core.context import BuildContext
from autodoc.schema.models import StyleConfig, FontConfig, ParagraphFormatConfig
from autodoc.units import (
    get_font_size, get_alignment, get_spacing_rule, get_underline, get_color,
)
from autodoc.xml.namespaces import qn
from autodoc.xml.helpers import set_val, sub_element
from autodoc.xml import border_xml, text_effects_xml
from autodoc.builders.base import BaseBuilder


class StyleBuilder(BaseBuilder):
    """Creates or modifies document styles."""

    def build(self, context: BuildContext, config: StyleConfig) -> None:
        """Build or modify a style according to config.

        Args:
            context: The current build context.
            config: Style configuration specifying name, font, paragraph format, etc.
        """
        doc = context.document.doc

        if config.method == "add":
            try:
                style = doc.styles.add_style(config.name, WD_STYLE_TYPE.PARAGRAPH)
            except ValueError:
                # Style already exists, fall back to modify
                style = doc.styles[config.name]
            if config.base_style:
                try:
                    style.base_style = doc.styles[config.base_style]
                except KeyError:
                    pass
        else:
            # modify existing style
            try:
                style = doc.styles[config.name]
            except KeyError:
                # If the style doesn't exist, create it instead
                style = doc.styles.add_style(config.name, WD_STYLE_TYPE.PARAGRAPH)

        # Apply font properties
        if config.font:
            self._apply_font(style, config.font)

        # Apply paragraph formatting
        if config.paragraph:
            self._apply_paragraph_format(style, config.paragraph, config.font)

        # Set next style
        if config.next_style:
            try:
                style.next_paragraph_style = doc.styles[config.next_style]
            except KeyError:
                pass

        # Register in style registry
        context.style_registry[config.name] = style

    def _apply_font(self, style, font_config: FontConfig) -> None:
        """Apply font properties to a style."""
        font = style.font

        # Font names
        if font_config.en:
            font.name = font_config.en
        elif font_config.cn:
            font.name = font_config.cn

        # Font size
        if font_config.size is not None:
            font.size = Pt(get_font_size(font_config.size))

        # Bold / Italic
        if font_config.bold:
            font.bold = True
        if font_config.italic:
            font.italic = True

        # Underline
        if font_config.underline:
            font.underline = get_underline(font_config.underline)

        # Color
        if font_config.color:
            color = get_color(font_config.color)
            if color is not None:
                font.color.rgb = color

        # Strikethrough
        if font_config.strikethrough:
            font.strike = True

        # Superscript / Subscript
        if font_config.superscript:
            font.superscript = True
        if font_config.subscript:
            font.subscript = True

        # Highlight
        if font_config.highlight:
            try:
                from docx.enum.text import WD_COLOR_INDEX
                highlight_map = {
                    "yellow": WD_COLOR_INDEX.YELLOW,
                    "green": WD_COLOR_INDEX.BRIGHT_GREEN,
                    "cyan": WD_COLOR_INDEX.TURQUOISE,
                    "pink": WD_COLOR_INDEX.PINK,
                    "blue": WD_COLOR_INDEX.BLUE,
                    "red": WD_COLOR_INDEX.RED,
                    "dark_blue": WD_COLOR_INDEX.DARK_BLUE,
                    "teal": WD_COLOR_INDEX.TEAL,
                    "gray": WD_COLOR_INDEX.GRAY_25,
                    "grey": WD_COLOR_INDEX.GRAY_25,
                }
                hl_value = highlight_map.get(font_config.highlight.lower())
                if hl_value is not None:
                    font.highlight_color = hl_value
            except (ImportError, AttributeError):
                pass

        # East Asian font via XML
        rpr = style.element.find(qn('w:rPr'))
        if rpr is None:
            rpr = sub_element(style.element, 'w:rPr')

        if font_config.cn:
            text_effects_xml.apply_east_asian_font(rpr, font_config.cn)

        # Text effects
        if font_config.effects:
            if font_config.effects.shadow:
                text_effects_xml.apply_shadow(rpr)
            if font_config.effects.outline:
                text_effects_xml.apply_outline(rpr)
            if font_config.effects.emboss:
                text_effects_xml.apply_emboss(rpr)
            if font_config.effects.engrave:
                text_effects_xml.apply_engrave(rpr)

        # Character spacing
        if font_config.spacing is not None:
            text_effects_xml.apply_character_spacing(rpr, font_config.spacing)

        # Small caps / All caps / Hidden / Double strikethrough
        if font_config.small_caps:
            text_effects_xml.apply_small_caps(rpr)
        if font_config.all_caps:
            text_effects_xml.apply_all_caps(rpr)
        if font_config.hidden:
            text_effects_xml.apply_hidden(rpr)
        if font_config.double_strikethrough:
            text_effects_xml.apply_double_strikethrough(rpr)

        # Emphasis mark / Ligatures / RTL
        if font_config.emphasis_mark:
            text_effects_xml.apply_emphasis_mark(rpr, font_config.emphasis_mark)
        if font_config.ligatures:
            text_effects_xml.apply_ligatures(rpr, font_config.ligatures)
        if font_config.rtl:
            text_effects_xml.apply_rtl(rpr)

    def _apply_paragraph_format(self, style, fmt: ParagraphFormatConfig,
                                font_config: FontConfig | None = None) -> None:
        """Apply paragraph formatting to a style."""
        pf = style.paragraph_format

        # Alignment
        if fmt.alignment:
            pf.alignment = get_alignment(fmt.alignment)

        # Indentation
        if fmt.left_indent:
            pf.left_indent = Pt(fmt.left_indent)
        if fmt.right_indent:
            pf.right_indent = Pt(fmt.right_indent)

        # First line indent
        if fmt.first_line_indent:
            if fmt.first_line_indent is True or fmt.first_line_indent == "2chars":
                font_size = 12  # default
                if font_config and font_config.size is not None:
                    font_size = get_font_size(font_config.size)
                pf.first_line_indent = Pt(font_size * 2)
            elif isinstance(fmt.first_line_indent, (int, float)):
                pf.first_line_indent = Pt(fmt.first_line_indent)

        # Hanging indent
        if fmt.hanging_indent is not None:
            pf.first_line_indent = Pt(-fmt.hanging_indent)

        # Spacing
        if fmt.space_before:
            pf.space_before = Pt(fmt.space_before)
        if fmt.space_after:
            pf.space_after = Pt(fmt.space_after)

        # Line spacing
        if fmt.line_spacing_rule:
            rule = get_spacing_rule(fmt.line_spacing_rule)
            pf.line_spacing_rule = rule
            if fmt.line_spacing is not None:
                if rule in (WD_LINE_SPACING.EXACTLY, WD_LINE_SPACING.AT_LEAST):
                    pf.line_spacing = Pt(fmt.line_spacing)
                elif rule == WD_LINE_SPACING.MULTIPLE:
                    pf.line_spacing = fmt.line_spacing
                else:
                    pf.line_spacing = fmt.line_spacing

        # Keep with next / Keep together / Page break before / Widow orphan
        if fmt.keep_with_next:
            pf.keep_with_next = True
        if fmt.keep_together:
            pf.keep_together = True
        if fmt.page_break_before:
            pf.page_break_before = True
        pf.widow_control = fmt.widow_orphan_control

        # Outline level via XML
        if fmt.outline_level is not None:
            ppr = style.element.find(qn('w:pPr'))
            if ppr is None:
                ppr = sub_element(style.element, 'w:pPr')
            set_val(ppr, 'w:outlineLvl', str(fmt.outline_level))

        # Borders
        if fmt.borders:
            borders_dict = {}
            for side in ('top', 'bottom', 'left', 'right', 'between'):
                border_cfg = getattr(fmt.borders, side, None)
                if border_cfg is not None:
                    borders_dict[side] = {
                        'style': border_cfg.style,
                        'width': border_cfg.width,
                        'color': border_cfg.color,
                        'spacing': border_cfg.spacing,
                    }
            if borders_dict:
                ppr = style.element.find(qn('w:pPr'))
                if ppr is None:
                    ppr = sub_element(style.element, 'w:pPr')
                pbdr = border_xml.build_paragraph_borders(borders_dict)
                ppr.append(pbdr)

        # Shading
        if fmt.shading:
            ppr = style.element.find(qn('w:pPr'))
            if ppr is None:
                ppr = sub_element(style.element, 'w:pPr')
            shd = border_xml.build_shading(fmt.shading)
            ppr.append(shd)

        # Tab stops
        if fmt.tab_stops:
            ppr = style.element.find(qn('w:pPr'))
            if ppr is None:
                ppr = sub_element(style.element, 'w:pPr')
            tabs = sub_element(ppr, 'w:tabs')
            for ts in fmt.tab_stops:
                attrib = {
                    qn('w:val'): ts.alignment,
                    qn('w:pos'): str(int(ts.position * 20)),  # cm-ish to twips
                }
                if ts.leader and ts.leader != "none":
                    attrib[qn('w:leader')] = ts.leader
                sub_element(tabs, 'w:tab', attrib)
