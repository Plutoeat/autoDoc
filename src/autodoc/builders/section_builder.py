"""Section builder: configures page layout for a document section."""
from __future__ import annotations

from docx.shared import Cm
from docx.enum.section import WD_ORIENTATION

from autodoc.core.context import BuildContext
from autodoc.schema.models import PageConfig
from autodoc.schema.defaults import PAGE_SIZES
from autodoc.xml.namespaces import qn
from autodoc.xml.helpers import sub_element, set_val
from autodoc.xml import border_xml
from autodoc.builders.base import BaseBuilder


class SectionBuilder(BaseBuilder):
    """Configures page layout on a document section."""

    def build(self, context: BuildContext, config: PageConfig) -> None:
        """Apply page configuration to the first (or current) section.

        Args:
            context: The current build context.
            config: Page configuration with size, orientation, margins, etc.
        """
        section = context.document.doc.sections[0]
        self._apply_to_section(section, config)

    def apply_to_section(self, section, config: PageConfig) -> None:
        """Apply page configuration to a specific section object.

        Public method so other builders (cover, content_dispatcher) can
        configure arbitrary sections.
        """
        self._apply_to_section(section, config)

    def _apply_to_section(self, section, config: PageConfig) -> None:
        """Internal: apply all page config properties to a section."""
        # Resolve page size
        width_cm, height_cm = self._resolve_size(config)

        # Orientation
        if config.orientation and config.orientation.lower() == "landscape":
            section.orientation = WD_ORIENTATION.LANDSCAPE
            # Swap width/height for landscape
            section.page_width = Cm(height_cm)
            section.page_height = Cm(width_cm)
        else:
            section.orientation = WD_ORIENTATION.PORTRAIT
            section.page_width = Cm(width_cm)
            section.page_height = Cm(height_cm)

        # Margins
        if config.margins:
            section.top_margin = Cm(config.margins.top)
            section.bottom_margin = Cm(config.margins.bottom)
            section.left_margin = Cm(config.margins.left)
            section.right_margin = Cm(config.margins.right)
            section.header_distance = Cm(config.margins.header_distance)
            section.footer_distance = Cm(config.margins.footer_distance)

        # Gutter
        if config.gutter:
            section.gutter = Cm(config.gutter)

        # Columns
        if config.columns:
            self._apply_columns(section, config.columns)

        # Page borders
        if config.page_borders:
            self._apply_page_borders(section, config.page_borders)

        # Line numbers
        if config.line_numbers:
            self._apply_line_numbers(section, config.line_numbers)

        # Vertical alignment
        if config.vertical_alignment:
            self._apply_vertical_alignment(section, config.vertical_alignment)

        # Page number format
        if config.page_number_format or config.page_number_start is not None:
            self._apply_page_number_format(section, config)

    def _resolve_size(self, config: PageConfig) -> tuple[float, float]:
        """Resolve page width and height in cm."""
        if config.width is not None and config.height is not None:
            return config.width, config.height

        # Look up from PAGE_SIZES
        size_key = config.size or "A4"
        default_w, default_h = PAGE_SIZES.get(size_key, PAGE_SIZES["A4"])

        width = config.width if config.width is not None else default_w
        height = config.height if config.height is not None else default_h
        return width, height

    def _apply_columns(self, section, columns_config) -> None:
        """Apply multi-column layout via XML."""
        sect_pr = section._sectPr
        # Remove existing cols element
        for old in sect_pr.findall(qn('w:cols')):
            sect_pr.remove(old)

        attrib = {
            qn('w:num'): str(columns_config.count),
            qn('w:space'): str(int(Cm(columns_config.spacing))),
        }
        if columns_config.equal_width:
            attrib[qn('w:equalWidth')] = '1'
        else:
            attrib[qn('w:equalWidth')] = '0'

        if columns_config.separator:
            attrib[qn('w:sep')] = '1'

        sub_element(sect_pr, 'w:cols', attrib)

        # Balance columns: set section type to "continuous" so Word balances them
        if columns_config.balance:
            for old in sect_pr.findall(qn('w:type')):
                sect_pr.remove(old)
            set_val(sect_pr, 'w:type', 'continuous')

    def _apply_page_borders(self, section, borders_config) -> None:
        """Apply page borders via XML."""
        sect_pr = section._sectPr
        borders_dict = {}
        for side in ('top', 'bottom', 'left', 'right'):
            border_cfg = getattr(borders_config, side, None)
            if border_cfg is not None:
                borders_dict[side] = {
                    'style': border_cfg.style,
                    'width': border_cfg.width,
                    'color': border_cfg.color,
                    'spacing': border_cfg.spacing,
                }
        if borders_dict:
            pg_borders = border_xml.build_page_borders(borders_dict)
            sect_pr.append(pg_borders)

    def _apply_line_numbers(self, section, ln_config) -> None:
        """Apply line numbering via XML."""
        sect_pr = section._sectPr
        # Remove existing lnNumType
        for old in sect_pr.findall(qn('w:lnNumType')):
            sect_pr.remove(old)

        restart_map = {
            "each_page": "newPage",
            "continuous": "continuous",
            "each_section": "newSection",
        }
        attrib = {
            qn('w:start'): str(ln_config.start),
            qn('w:countBy'): str(ln_config.count_by),
            qn('w:restart'): restart_map.get(ln_config.restart, "newPage"),
        }
        sub_element(sect_pr, 'w:lnNumType', attrib)

    def _apply_vertical_alignment(self, section, v_align: str) -> None:
        """Apply vertical alignment via XML."""
        sect_pr = section._sectPr
        # Remove existing vAlign
        for old in sect_pr.findall(qn('w:vAlign')):
            sect_pr.remove(old)

        align_map = {
            "top": "top",
            "center": "center",
            "both": "both",
            "bottom": "bottom",
        }
        val = align_map.get(v_align.lower(), "top")
        set_val(sect_pr, 'w:vAlign', val)

    def _apply_page_number_format(self, section, config: PageConfig) -> None:
        """Apply page number format and start value via XML.

        Adds <w:pgNumType w:fmt="..." w:start="..."/> to the section properties.
        """
        sect_pr = section._sectPr

        # Remove existing pgNumType
        for old in sect_pr.findall(qn('w:pgNumType')):
            sect_pr.remove(old)

        format_map = {
            "arabic": "decimal",
            "roman": "lowerRoman",
            "roman_upper": "upperRoman",
            "letter": "lowerLetter",
            "letter_upper": "upperLetter",
        }

        attrib = {}
        if config.page_number_format:
            fmt = format_map.get(config.page_number_format, "decimal")
            attrib[qn('w:fmt')] = fmt
        if config.page_number_start is not None:
            attrib[qn('w:start')] = str(config.page_number_start)

        if attrib:
            sub_element(sect_pr, 'w:pgNumType', attrib)
