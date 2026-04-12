"""Formula builder: inserts LaTeX formulas as OMML into the document."""
from __future__ import annotations

from autodoc.core.context import BuildContext
from autodoc.schema.models import FormulaBlock
from autodoc.xml import math_xml, caption_xml
from autodoc.builders.base import BaseBuilder


class FormulaBuilder(BaseBuilder):
    """Inserts LaTeX formulas (converted to OMML) into the document."""

    def build(self, context: BuildContext, config: FormulaBlock):
        """Build a formula element from config.

        Supports block display (centered, optionally with equation number)
        and inline display.

        Args:
            context: The current build context.
            config: Formula block configuration with LaTeX string and display mode.

        Returns:
            The XML element appended to the document, or None on failure.
        """
        doc = context.document

        if config.display == "block":
            return self._build_block(context, config)
        else:
            return self._build_inline(context, config)

    def _build_block(self, context: BuildContext, config: FormulaBlock):
        """Build a block (display) formula, optionally with equation number."""
        doc = context.document

        if config.caption and config.caption.position == "right":
            # Formula with equation number on the right
            seq_elements = caption_xml.build_equation_number(
                category=config.caption.category if config.caption.category else "equation",
                fmt=config.caption.format or "({number})",
                chapter_prefix=config.caption.chapter_prefix,
                chapter_level=config.caption.chapter_level,
                separator=config.caption.separator,
            )
            formula_para = math_xml.build_formula_with_number(
                config.latex, seq_elements
            )
            doc.body.append(formula_para)
            return formula_para
        else:
            # Block formula without numbering
            formula_elem = math_xml.build_formula_paragraph(
                config.latex, display="block"
            )
            doc.body.append(formula_elem)

            # If there's a caption in a non-right position, add it below
            if config.caption:
                from autodoc.builders.caption_builder import CaptionBuilder
                CaptionBuilder().build(context, config.caption)

            return formula_elem

    def _build_inline(self, context: BuildContext, config: FormulaBlock):
        """Build an inline formula, appending OMML to the last paragraph."""
        doc = context.document

        # Get or create the last paragraph
        body = doc.body
        from autodoc.xml.namespaces import qn
        paragraphs = body.findall(qn('w:p'))

        if paragraphs is not None and len(paragraphs) > 0:
            last_p = paragraphs[-1]
        else:
            # No paragraphs exist, create one
            last_p_obj = doc.add_paragraph()
            last_p = last_p_obj._element

        # Build the OMML element
        omml = math_xml.build_formula_paragraph(config.latex, display="inline")
        last_p.append(omml)

        return omml
