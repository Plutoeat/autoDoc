"""List builder: creates numbered and bulleted lists with nesting support."""
from __future__ import annotations

from autodoc.core.context import BuildContext
from autodoc.schema.models import ListBlock, ListItemConfig
from autodoc.units.converter import cm_to_emu, pt_to_twips
from autodoc.xml.namespaces import qn
from autodoc.xml.helpers import sub_element, set_val
from autodoc.xml import numbering_xml
from autodoc.builders.base import BaseBuilder


class ListBuilder(BaseBuilder):
    """Creates numbered and bulleted lists with nesting."""

    def build(self, context: BuildContext, config: ListBlock) -> None:
        """Build a list from config.

        Creates the numbering definition in the numbering part and adds
        list item paragraphs to the document.

        Args:
            context: The current build context.
            config: List block configuration with items and list type.
        """
        tracker = context.numbering_tracker

        # Build numbering definition
        num_id = self._ensure_numbering(context, config)

        # Process each item
        for item in config.items:
            self._add_item(context, item, num_id, config.style)

    def _ensure_numbering(self, context: BuildContext, config: ListBlock) -> int:
        """Create or reuse a numbering definition, returning the num_id."""
        tracker = context.numbering_tracker

        # Check if we already have a numbering for this style
        style_key = config.style or f"_default_{config.list_type}"
        existing_num_id = tracker.get_num_id(style_key)
        if existing_num_id is not None:
            return existing_num_id

        # Build level configs from the list block or schema style
        levels = None
        if config.style:
            # Check if we have a style with list_config in the registry
            style_obj = context.style_registry.get(config.style)
            if style_obj and hasattr(style_obj, 'list_config') and style_obj.list_config:
                levels = self._levels_from_config(style_obj.list_config.levels)

        # Create abstract numbering definition
        abstract_num_id = tracker.next_abstract_num_id()
        abstract_num = numbering_xml.build_abstract_num(
            abstract_num_id,
            config.list_type,
            levels=levels,
        )

        # Create num element
        num_id = tracker.next_num_id()
        num = numbering_xml.build_num(num_id, abstract_num_id)

        # Insert into document numbering part
        try:
            numbering_part = context.document.get_or_create_numbering_part()
            numbering_elem = numbering_part._element
            numbering_elem.append(abstract_num)
            numbering_elem.append(num)
        except Exception:
            # If we can't get numbering part, create XML elements anyway
            # They'll be picked up when document saves
            pass

        tracker.register_style(style_key, num_id)
        return num_id

    def _levels_from_config(self, levels) -> list[dict] | None:
        """Convert ListLevelConfig objects to dicts for numbering_xml."""
        if not levels:
            return None
        result = []
        for lvl in levels:
            d = {}
            if lvl.format:
                d['format'] = lvl.format
            if lvl.text:
                d['text'] = lvl.text
            if lvl.bullet:
                d['bullet'] = lvl.bullet
            if lvl.indent:
                # Convert cm to twips (1 cm = 567 twips)
                d['indent'] = int(lvl.indent * 567)
            result.append(d)
        return result

    def _add_item(self, context: BuildContext, item: ListItemConfig,
                  num_id: int, style: str | None = None) -> None:
        """Add a single list item (and nested items) to the document.

        Args:
            context: The current build context.
            item: List item configuration.
            num_id: The numbering definition ID.
            style: Optional paragraph style name.
        """
        doc = context.document

        # Handle restart by creating a new numbering instance
        if item.restart:
            tracker = context.numbering_tracker
            # Create a level override to restart numbering
            new_num_id = tracker.next_num_id()
            # Get the abstract_num_id from the existing num_id
            # We re-use the same abstract numbering but override the start
            try:
                numbering_part = doc.get_or_create_numbering_part()
                numbering_elem = numbering_part._element
                override_num = numbering_xml.build_level_override(
                    new_num_id, item.level, 1
                )
                # Also need the abstractNumId reference
                # Find the original num to get its abstractNumId
                from lxml import etree
                for existing_num in numbering_elem.findall(qn('w:num')):
                    if existing_num.get(qn('w:numId')) == str(num_id):
                        abs_ref = existing_num.find(qn('w:abstractNumId'))
                        if abs_ref is not None:
                            abs_id = abs_ref.get(qn('w:val'))
                            set_val(override_num, 'w:abstractNumId', abs_id)
                        break
                numbering_elem.append(override_num)
                num_id = new_num_id
            except Exception:
                pass

        # Create the main item paragraph
        if item.runs:
            paragraph = doc.add_paragraph("")
            for run_cfg in item.runs:
                run = paragraph.add_run(run_cfg.text)
                if run_cfg.font:
                    from autodoc.builders.paragraph_builder import ParagraphBuilder
                    ParagraphBuilder().apply_run_format(run, run_cfg.font)
        else:
            paragraph = doc.add_paragraph(item.text or "")

        # Apply style
        if style:
            try:
                paragraph.style = style
            except KeyError:
                pass

        # Set list numbering on the paragraph
        ppr = paragraph._element.find(qn('w:pPr'))
        if ppr is None:
            ppr = sub_element(paragraph._element, 'w:pPr')

        num_pr = sub_element(ppr, 'w:numPr')
        set_val(num_pr, 'w:ilvl', str(item.level))
        set_val(num_pr, 'w:numId', str(num_id))

        # Handle continuation paragraphs (same indent, no numPr)
        if item.paragraphs:
            from autodoc.builders.paragraph_builder import ParagraphBuilder
            pb = ParagraphBuilder()
            for para_block in item.paragraphs:
                cont_para = pb.build(context, para_block)
                # Apply matching indent to continuation paragraph
                # (same level indent but no list numbering)
                indent_twips = (item.level + 1) * 720
                cont_ppr = cont_para._element.find(qn('w:pPr'))
                if cont_ppr is None:
                    cont_ppr = sub_element(cont_para._element, 'w:pPr')
                sub_element(cont_ppr, 'w:ind', {
                    qn('w:left'): str(indent_twips),
                })

        # Handle nested items recursively
        if item.items:
            for nested_item in item.items:
                # Nested items automatically get level + 1 if not set
                if nested_item.level <= item.level:
                    nested_item.level = item.level + 1
                self._add_item(context, nested_item, num_id, style)
