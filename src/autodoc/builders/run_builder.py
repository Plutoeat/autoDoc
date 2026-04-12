"""Run builder: creates and formats individual text runs within a paragraph."""
from __future__ import annotations

from docx.shared import Pt, RGBColor

from autodoc.core.context import BuildContext
from autodoc.schema.models import RunConfig, FontConfig
from autodoc.units import get_font_size, get_underline, get_color
from autodoc.xml.namespaces import qn
from autodoc.xml.helpers import sub_element
from autodoc.xml import text_effects_xml
from autodoc.builders.base import BaseBuilder


class RunBuilder(BaseBuilder):
    """Creates and formats text runs within paragraphs."""

    def build(self, context: BuildContext, paragraph, config: RunConfig):
        """Build a run and add it to a paragraph.

        Args:
            context: The current build context.
            paragraph: A python-docx Paragraph object to add the run to.
            config: Run configuration with text and optional font settings.

        Returns:
            The created python-docx Run object.
        """
        run = paragraph.add_run(config.text)

        if config.font:
            self._apply_font(run, config.font)

        return run

    def _apply_font(self, run, font_config: FontConfig) -> None:
        """Apply font configuration to a run."""
        font = run.font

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

        # East Asian font and text effects via XML
        rpr = run._element.find(qn('w:rPr'))
        if rpr is None:
            rpr = sub_element(run._element, 'w:rPr')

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
