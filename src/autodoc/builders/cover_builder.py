"""Cover builder: creates a cover/title page for the document."""
from __future__ import annotations

from docx.shared import Pt, Cm
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.enum.text import WD_BREAK

from autodoc.core.context import BuildContext
from autodoc.schema.models import CoverConfig, CoverElement, FontConfig
from autodoc.units import get_font_size, get_alignment, get_color, get_underline
from autodoc.xml.namespaces import qn
from autodoc.xml.helpers import sub_element
from autodoc.xml import border_xml
from autodoc.builders.base import BaseBuilder


class CoverBuilder(BaseBuilder):
    """Creates a cover/title page for the document."""

    def build(self, context: BuildContext, config: CoverConfig) -> None:
        """Build the cover page from config.

        Processes each element in config.elements and adds appropriate content.
        Optionally adds a page break after the cover.

        Args:
            context: The current build context.
            config: Cover page configuration.
        """
        doc = context.document

        for element in config.elements:
            elem_type = element.type

            if elem_type == "text":
                self._add_text(context, element)
            elif elem_type == "image":
                self._add_image(context, element)
            elif elem_type == "spacer":
                self._add_spacer(context, element)
            elif elem_type == "line":
                self._add_line(context, element)
            elif elem_type == "field_table":
                self._add_field_table(context, element)

        # Add page break after cover
        if config.page_break_after:
            paragraph = doc.add_paragraph()
            run = paragraph.add_run()
            run.add_break(WD_BREAK.PAGE)

    def _add_text(self, context: BuildContext, element: CoverElement) -> None:
        """Add a text element to the cover page."""
        doc = context.document
        paragraph = doc.add_paragraph()

        # Alignment
        if element.alignment:
            paragraph.alignment = get_alignment(element.alignment)
        else:
            paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

        # Add the text run
        run = paragraph.add_run(element.text or "")

        # Apply font
        if element.font:
            self._apply_font_to_run(run, element.font)

        # Spacing
        pf = paragraph.paragraph_format
        if element.spacing_before is not None:
            pf.space_before = Pt(element.spacing_before)
        if element.spacing_after is not None:
            pf.space_after = Pt(element.spacing_after)

    def _add_image(self, context: BuildContext, element: CoverElement) -> None:
        """Add an image element to the cover page."""
        doc = context.document

        if not element.path:
            return

        width = Cm(element.width) if element.width else None
        height = Cm(element.height) if element.height else None

        paragraph = doc.doc.add_paragraph()
        run = paragraph.add_run()

        # Set alignment
        if element.alignment:
            paragraph.alignment = get_alignment(element.alignment)
        else:
            paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

        try:
            run.add_picture(element.path, width=width, height=height)
        except Exception:
            run.text = f"[Image: {element.path}]"

    def _add_spacer(self, context: BuildContext, element: CoverElement) -> None:
        """Add a spacer (empty paragraph with height) to the cover page."""
        doc = context.document
        paragraph = doc.add_paragraph()

        if element.height is not None:
            # Use font size to simulate height
            pf = paragraph.paragraph_format
            pf.space_before = Pt(element.height)
            pf.space_after = Pt(0)
        else:
            # Default spacer with some spacing
            pf = paragraph.paragraph_format
            pf.space_before = Pt(24)
            pf.space_after = Pt(0)

    def _add_line(self, context: BuildContext, element: CoverElement) -> None:
        """Add a horizontal line element to the cover page."""
        doc = context.document
        paragraph = doc.add_paragraph()

        # Set alignment
        if element.alignment:
            paragraph.alignment = get_alignment(element.alignment)
        else:
            paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

        # Add bottom border to simulate a line
        ppr = paragraph._element.find(qn('w:pPr'))
        if ppr is None:
            ppr = sub_element(paragraph._element, 'w:pPr')

        border_style = element.style or "single"
        border_width = element.weight or 1.0
        border_color = element.color or "000000"

        borders_dict = {
            'bottom': {
                'style': border_style,
                'width': border_width,
                'color': border_color,
                'spacing': 1,
            }
        }
        pbdr = border_xml.build_paragraph_borders(borders_dict)
        ppr.append(pbdr)

    def _add_field_table(self, context: BuildContext, element: CoverElement) -> None:
        """Add a field table (label-value pairs) to the cover page.

        Creates a table with hidden borders where each row has a label and
        an underlined value field.
        """
        doc = context.document

        if not element.fields:
            return

        rows = len(element.fields)
        cols = 2

        table = doc.add_table(rows, cols)

        # Set alignment for the table
        alignment_str = element.alignment or "center"
        from docx.enum.table import WD_TABLE_ALIGNMENT
        align_map = {
            "left": WD_TABLE_ALIGNMENT.LEFT,
            "center": WD_TABLE_ALIGNMENT.CENTER,
            "right": WD_TABLE_ALIGNMENT.RIGHT,
        }
        table.alignment = align_map.get(alignment_str, WD_TABLE_ALIGNMENT.CENTER)

        # Set column widths
        label_width = element.label_width or 5.0
        value_width = element.value_width or 8.0
        if len(table.columns) >= 2:
            table.columns[0].width = Cm(label_width)
            table.columns[1].width = Cm(value_width)

        # Populate cells
        for i, field in enumerate(element.fields):
            # Label cell
            label_cell = table.cell(i, 0)
            label_para = label_cell.paragraphs[0] if label_cell.paragraphs else label_cell.add_paragraph()
            label_para.text = field.label

            if element.font:
                label_run = label_para.runs[0] if label_para.runs else label_para.add_run(field.label)
                if not label_para.runs:
                    label_para.text = ""
                self._apply_font_to_run(label_run, element.font)

            label_para.alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT

            # Value cell
            value_cell = table.cell(i, 1)
            value_para = value_cell.paragraphs[0] if value_cell.paragraphs else value_cell.add_paragraph()
            value_para.text = field.value

            if element.font:
                value_run = value_para.runs[0] if value_para.runs else value_para.add_run(field.value)
                if not value_para.runs:
                    value_para.text = ""
                self._apply_font_to_run(value_run, element.font)

            value_para.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

            # Add underline to value cell (bottom border)
            underline_style = element.underline_style or "single"
            tc_pr = value_cell._tc.find(qn('w:tcPr'))
            if tc_pr is None:
                tc_pr = sub_element(value_cell._tc, 'w:tcPr')
            tc_borders = border_xml.build_cell_borders({
                'bottom': {
                    'style': underline_style,
                    'width': 0.5,
                    'color': '000000',
                    'spacing': 0,
                }
            })
            tc_pr.append(tc_borders)

        # Make table borders invisible (hidden)
        self._hide_table_borders(table)

        # Row spacing
        if element.row_spacing:
            for row in table.rows:
                tr_pr = row._tr.find(qn('w:trPr'))
                if tr_pr is None:
                    tr_pr = sub_element(row._tr, 'w:trPr')
                # Set row height as spacing
                sub_element(tr_pr, 'w:trHeight', {
                    qn('w:val'): str(int(element.row_spacing * 20)),
                    qn('w:hRule'): 'atLeast',
                })

    def _hide_table_borders(self, table) -> None:
        """Set all table borders to 'none' (invisible)."""
        tbl_pr = table._tbl.find(qn('w:tblPr'))
        if tbl_pr is None:
            tbl_pr = sub_element(table._tbl, 'w:tblPr')

        # Remove existing borders
        for old in tbl_pr.findall(qn('w:tblBorders')):
            tbl_pr.remove(old)

        borders_dict = {}
        for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
            borders_dict[side] = {
                'style': 'none',
                'width': 0,
                'color': 'auto',
                'spacing': 0,
            }
        tbl_borders = border_xml.build_table_borders(borders_dict)
        tbl_pr.append(tbl_borders)

    def _apply_font_to_run(self, run, font_config: FontConfig) -> None:
        """Apply font configuration to a run."""
        font = run.font

        if font_config.en:
            font.name = font_config.en
        elif font_config.cn:
            font.name = font_config.cn

        if font_config.size is not None:
            font.size = Pt(get_font_size(font_config.size))

        if font_config.bold:
            font.bold = True
        if font_config.italic:
            font.italic = True

        if font_config.color:
            color = get_color(font_config.color)
            if color is not None:
                font.color.rgb = color

        if font_config.underline:
            font.underline = get_underline(font_config.underline)

        # East Asian font
        if font_config.cn:
            from autodoc.xml import text_effects_xml
            rpr = run._element.find(qn('w:rPr'))
            if rpr is None:
                rpr = sub_element(run._element, 'w:rPr')
            text_effects_xml.apply_east_asian_font(rpr, font_config.cn)
