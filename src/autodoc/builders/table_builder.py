"""Table builder: creates and formats tables with cell content and borders."""
from __future__ import annotations

from docx.shared import Pt, Cm
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT

from autodoc.core.context import BuildContext
from autodoc.schema.models import TableBlock, CellConfig, CaptionConfig
from autodoc.units import get_alignment
from autodoc.xml.namespaces import qn
from autodoc.xml.helpers import make_element, sub_element, set_val
from autodoc.xml import border_xml
from autodoc.builders.base import BaseBuilder


# Table alignment mapping
_TABLE_ALIGNMENT_MAP = {
    "left": WD_TABLE_ALIGNMENT.LEFT,
    "center": WD_TABLE_ALIGNMENT.CENTER,
    "right": WD_TABLE_ALIGNMENT.RIGHT,
    "左对齐": WD_TABLE_ALIGNMENT.LEFT,
    "居中": WD_TABLE_ALIGNMENT.CENTER,
    "右对齐": WD_TABLE_ALIGNMENT.RIGHT,
}

# Cell vertical alignment mapping
_VERT_ALIGN_MAP = {
    "top": WD_CELL_VERTICAL_ALIGNMENT.TOP,
    "center": WD_CELL_VERTICAL_ALIGNMENT.CENTER,
    "bottom": WD_CELL_VERTICAL_ALIGNMENT.BOTTOM,
}

# Text direction mapping (for vertical text in cells)
_TEXT_DIRECTION_MAP = {
    "horizontal": "lrTb",
    "vertical": "tbRl",
    "vertical_rl": "tbRl",
    "vertical_lr": "btLr",
    "rotate_270": "tbRl",
    "rotate_90": "btLr",
}


class TableBuilder(BaseBuilder):
    """Creates and formats document tables."""

    def build(self, context: BuildContext, config: TableBlock):
        """Build a table from config.

        Args:
            context: The current build context.
            config: Table block configuration.

        Returns:
            The created python-docx Table object.
        """
        doc = context.document

        # Create the table (style must be a table style, not paragraph)
        table_style = None
        if config.style:
            try:
                from docx.enum.style import WD_STYLE_TYPE
                style_obj = context.document.doc.styles[config.style]
                if style_obj.type == WD_STYLE_TYPE.TABLE:
                    table_style = config.style
            except (KeyError, ValueError):
                pass
        table = doc.add_table(config.rows, config.cols, table_style)

        # Table alignment
        if config.alignment:
            align = _TABLE_ALIGNMENT_MAP.get(config.alignment.lower())
            if align is not None:
                table.alignment = align

        # Column widths
        if config.col_widths:
            for i, width_cm in enumerate(config.col_widths):
                if i < len(table.columns):
                    table.columns[i].width = Cm(width_cm)

        # Row heights
        if config.row_heights:
            for i, height_cm in enumerate(config.row_heights):
                if i < len(table.rows):
                    table.rows[i].height = Cm(height_cm)

        # Autofit
        if config.autofit:
            self._apply_autofit(table, config.autofit)

        # Table borders
        if config.borders:
            self._apply_table_borders(table, config.borders)

        # Process cells
        if config.cells:
            self._process_cells(table, config.cells)

        # Repeat header row
        if config.repeat_header:
            self._set_repeat_header(table)

        # Caption
        if config.caption:
            from autodoc.builders.caption_builder import CaptionBuilder
            caption_builder = CaptionBuilder()
            caption_builder.build(context, config.caption)

        return table

    def _apply_autofit(self, table, autofit: str) -> None:
        """Apply autofit settings via XML."""
        tbl = table._tbl
        tbl_pr = tbl.find(qn('w:tblPr'))
        if tbl_pr is None:
            tbl_pr = sub_element(tbl, 'w:tblPr')

        # Remove existing layout element
        for old in tbl_pr.findall(qn('w:tblLayout')):
            tbl_pr.remove(old)

        if autofit == "fixed":
            sub_element(tbl_pr, 'w:tblLayout', {qn('w:type'): 'fixed'})
        elif autofit == "autofit":
            sub_element(tbl_pr, 'w:tblLayout', {qn('w:type'): 'autofit'})

    def _apply_table_borders(self, table, borders_config) -> None:
        """Apply table-level borders."""
        borders_dict = {}
        # Handle 'all' shorthand
        if borders_config.all is not None:
            all_cfg = {
                'style': borders_config.all.style,
                'width': borders_config.all.width,
                'color': borders_config.all.color,
                'spacing': borders_config.all.spacing,
            }
            borders_dict['all'] = all_cfg

        for side in ('top', 'bottom', 'left', 'right', 'insideH', 'insideV'):
            border_cfg = getattr(borders_config, side, None)
            if border_cfg is not None:
                borders_dict[side] = {
                    'style': border_cfg.style,
                    'width': border_cfg.width,
                    'color': border_cfg.color,
                    'spacing': border_cfg.spacing,
                }

        if borders_dict:
            tbl_borders = border_xml.build_table_borders(borders_dict)
            tbl_pr = table._tbl.find(qn('w:tblPr'))
            if tbl_pr is None:
                tbl_pr = sub_element(table._tbl, 'w:tblPr')
            # Remove existing borders
            for old in tbl_pr.findall(qn('w:tblBorders')):
                tbl_pr.remove(old)
            tbl_pr.append(tbl_borders)

    def _process_cells(self, table, cells: list[CellConfig]) -> None:
        """Process cell configurations: text, merging, shading, etc."""
        # Track merged cells to avoid processing them twice
        merged_cells = set()

        for cell_cfg in cells:
            row_idx = cell_cfg.row
            col_idx = cell_cfg.col

            if row_idx >= len(table.rows) or col_idx >= len(table.columns):
                continue

            cell = table.cell(row_idx, col_idx)

            # Handle merging
            if cell_cfg.merge_right > 0 or cell_cfg.merge_down > 0:
                end_row = row_idx + cell_cfg.merge_down
                end_col = col_idx + cell_cfg.merge_right
                end_row = min(end_row, len(table.rows) - 1)
                end_col = min(end_col, len(table.columns) - 1)
                cell = cell.merge(table.cell(end_row, end_col))
                # Track all cells in the merged range
                for r in range(row_idx, end_row + 1):
                    for c in range(col_idx, end_col + 1):
                        if (r, c) != (row_idx, col_idx):
                            merged_cells.add((r, c))

            # Set text
            if cell_cfg.text is not None:
                # Clear existing text first
                if cell.paragraphs:
                    cell.paragraphs[0].text = cell_cfg.text
                else:
                    cell.text = cell_cfg.text

            # Apply style to first paragraph if specified
            if cell_cfg.style and cell.paragraphs:
                try:
                    cell.paragraphs[0].style = cell_cfg.style
                except KeyError:
                    pass

            # Vertical alignment
            if cell_cfg.vertical_alignment:
                v_align = _VERT_ALIGN_MAP.get(cell_cfg.vertical_alignment.lower())
                if v_align is not None:
                    cell.vertical_alignment = v_align

            # Shading
            if cell_cfg.shading:
                tc_pr = cell._tc.find(qn('w:tcPr'))
                if tc_pr is None:
                    tc_pr = sub_element(cell._tc, 'w:tcPr')
                shd = border_xml.build_shading(cell_cfg.shading)
                tc_pr.append(shd)

            # Text direction
            if cell_cfg.text_direction and cell_cfg.text_direction != "horizontal":
                tc_pr = cell._tc.find(qn('w:tcPr'))
                if tc_pr is None:
                    tc_pr = sub_element(cell._tc, 'w:tcPr')
                direction = _TEXT_DIRECTION_MAP.get(cell_cfg.text_direction, "lrTb")
                set_val(tc_pr, 'w:textDirection', direction)

            # Cell borders
            if cell_cfg.borders:
                cell_borders_dict = {}
                for side in ('top', 'bottom', 'left', 'right'):
                    border_cfg = getattr(cell_cfg.borders, side, None)
                    if border_cfg is not None:
                        cell_borders_dict[side] = {
                            'style': border_cfg.style,
                            'width': border_cfg.width,
                            'color': border_cfg.color,
                            'spacing': border_cfg.spacing,
                        }
                if cell_borders_dict:
                    tc_pr = cell._tc.find(qn('w:tcPr'))
                    if tc_pr is None:
                        tc_pr = sub_element(cell._tc, 'w:tcPr')
                    tc_borders = border_xml.build_cell_borders(cell_borders_dict)
                    tc_pr.append(tc_borders)

    def _set_repeat_header(self, table) -> None:
        """Set the first row to repeat as header on each page."""
        if len(table.rows) > 0:
            row = table.rows[0]
            tr = row._tr
            tr_pr = tr.find(qn('w:trPr'))
            if tr_pr is None:
                tr_pr = sub_element(tr, 'w:trPr')
            set_val(tr_pr, 'w:tblHeader', 'true')
