"""Header/footer builder: configures document headers and footers."""
from __future__ import annotations

from docx.shared import Pt
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT

from autodoc.core.context import BuildContext
from autodoc.schema.models import HeaderFooterConfig, HeaderFooterContent, RunConfig
from autodoc.units import get_alignment, get_font_size
from autodoc.xml.namespaces import qn
from autodoc.xml.helpers import sub_element, set_val
from autodoc.xml import border_xml, field_xml
from autodoc.builders.base import BaseBuilder


_PAGE_NUMBER_TOKEN = "PAGE_NUMBER"


class HeaderFooterBuilder(BaseBuilder):
    """Configures document headers and footers."""

    def build_header(self, context: BuildContext, config: HeaderFooterConfig) -> None:
        """Configure the document header.

        Args:
            context: The current build context.
            config: Header configuration with content variants.
        """
        section = context.document.doc.sections[0]

        # Enable different first page if needed
        if config.first_page:
            section.different_first_page_header_footer = True

        # Default header
        if config.default:
            header = section.header
            header.is_linked_to_previous = False
            self._populate_header_footer(context, header, config.default)

        # First page header
        if config.first_page:
            first_header = section.first_page_header
            first_header.is_linked_to_previous = False
            self._populate_header_footer(context, first_header, config.first_page)

        # Even page header
        if config.even_page:
            even_header = section.even_page_header
            even_header.is_linked_to_previous = False
            self._populate_header_footer(context, even_header, config.even_page)

        # Header border (bottom line under header)
        if config.border:
            self._apply_header_border(section, config.border)

    def build_footer(self, context: BuildContext, config: HeaderFooterConfig) -> None:
        """Configure the document footer.

        Args:
            context: The current build context.
            config: Footer configuration with content variants.
        """
        section = context.document.doc.sections[0]

        # Enable different first page if needed
        if config.first_page:
            section.different_first_page_header_footer = True

        # Default footer
        if config.default:
            footer = section.footer
            footer.is_linked_to_previous = False
            self._populate_header_footer(context, footer, config.default)

        # First page footer
        if config.first_page:
            first_footer = section.first_page_footer
            first_footer.is_linked_to_previous = False
            self._populate_header_footer(context, first_footer, config.first_page)

        # Even page footer
        if config.even_page:
            even_footer = section.even_page_footer
            even_footer.is_linked_to_previous = False
            self._populate_header_footer(context, even_footer, config.even_page)

        # Footer border (top line above footer)
        if config.border:
            self._apply_footer_border(section, config.border)

    def _populate_header_footer(self, context: BuildContext,
                                hf_obj, content: HeaderFooterContent) -> None:
        """Populate a header or footer object with content blocks.

        Handles the special PAGE_NUMBER token in run text by replacing it
        with a page number field.

        Args:
            context: The current build context.
            hf_obj: A python-docx Header or Footer object.
            content: The header/footer content configuration.
        """
        # Clear existing content (default empty paragraph)
        for p in hf_obj.paragraphs:
            p_elem = p._element
            p_elem.getparent().remove(p_elem)

        for block in content.content:
            block_type = getattr(block, 'type', None)

            if block_type == "paragraph":
                paragraph = hf_obj.add_paragraph()

                if block.style:
                    try:
                        paragraph.style = block.style
                    except KeyError:
                        pass

                if block.alignment:
                    paragraph.alignment = get_alignment(block.alignment)

                if block.runs:
                    for run_cfg in block.runs:
                        if run_cfg.text == _PAGE_NUMBER_TOKEN or run_cfg.type == "page_number":
                            # Insert page number field
                            page_field_runs = field_xml.build_page_number_field()
                            for field_run in page_field_runs:
                                paragraph._element.append(field_run)
                        else:
                            run = paragraph.add_run(run_cfg.text)
                            if run_cfg.font:
                                from autodoc.builders.paragraph_builder import ParagraphBuilder
                                ParagraphBuilder().apply_run_format(run, run_cfg.font)
                elif block.text:
                    if _PAGE_NUMBER_TOKEN in block.text:
                        # Split text around PAGE_NUMBER token
                        parts = block.text.split(_PAGE_NUMBER_TOKEN)
                        if parts[0]:
                            paragraph.add_run(parts[0])
                        page_field_runs = field_xml.build_page_number_field()
                        for field_run in page_field_runs:
                            paragraph._element.append(field_run)
                        if len(parts) > 1 and parts[1]:
                            paragraph.add_run(parts[1])
                    else:
                        paragraph.add_run(block.text)

                # Apply override formatting
                if block.override:
                    from autodoc.builders.paragraph_builder import ParagraphBuilder
                    ParagraphBuilder().apply_format(paragraph, block.override)

                # Apply tab stops from content config
                if content.tab_stops:
                    ppr = paragraph._element.find(qn('w:pPr'))
                    if ppr is None:
                        ppr = sub_element(paragraph._element, 'w:pPr')
                    tabs = sub_element(ppr, 'w:tabs')
                    for ts in content.tab_stops:
                        attrib = {
                            qn('w:val'): ts.alignment,
                            qn('w:pos'): str(int(ts.position * 20)),
                        }
                        if ts.leader and ts.leader != "none":
                            attrib[qn('w:leader')] = ts.leader
                        sub_element(tabs, 'w:tab', attrib)

    def _apply_header_border(self, section, border_config) -> None:
        """Apply a bottom border to the header (header line)."""
        header = section.header
        if header.paragraphs:
            para = header.paragraphs[-1]
        else:
            para = header.add_paragraph()

        ppr = para._element.find(qn('w:pPr'))
        if ppr is None:
            ppr = sub_element(para._element, 'w:pPr')

        borders_dict = {
            'bottom': {
                'style': border_config.style,
                'width': border_config.width,
                'color': border_config.color,
                'spacing': border_config.spacing,
            }
        }
        pbdr = border_xml.build_paragraph_borders(borders_dict)
        ppr.append(pbdr)

    def _apply_footer_border(self, section, border_config) -> None:
        """Apply a top border to the footer (footer line)."""
        footer = section.footer
        if footer.paragraphs:
            para = footer.paragraphs[0]
        else:
            para = footer.add_paragraph()

        ppr = para._element.find(qn('w:pPr'))
        if ppr is None:
            ppr = sub_element(para._element, 'w:pPr')

        borders_dict = {
            'top': {
                'style': border_config.style,
                'width': border_config.width,
                'color': border_config.color,
                'spacing': border_config.spacing,
            }
        }
        pbdr = border_xml.build_paragraph_borders(borders_dict)
        ppr.append(pbdr)
