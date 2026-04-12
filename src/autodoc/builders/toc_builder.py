"""TOC builder: inserts a table of contents into the document."""
from __future__ import annotations

from autodoc.core.context import BuildContext
from autodoc.schema.models import TocConfig
from autodoc.xml import field_xml
from autodoc.builders.base import BaseBuilder


class TocBuilder(BaseBuilder):
    """Inserts a table of contents into the document."""

    def build(self, context: BuildContext, config: TocConfig | None = None) -> None:
        """Build and insert a table of contents.

        Creates a title paragraph and then inserts the TOC field code so that
        Word generates the actual table of contents when the document is opened.

        Args:
            context: The current build context.
            config: Optional TOC configuration. Defaults are used if None.
        """
        if config is None:
            config = TocConfig()

        doc = context.document

        # Add TOC title paragraph
        title_text = config.title or "目    录"
        if config.title_style:
            title_para = doc.add_paragraph(title_text, config.title_style)
        else:
            title_para = doc.add_paragraph(title_text)
            # Center the title by default
            from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
            title_para.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

        # Build TOC field code
        depth = config.depth if config.depth else 3
        hyperlinks = config.hyperlinks if config.hyperlinks is not None else True
        toc_field_runs = field_xml.build_toc_field(depth=depth, hyperlinks=hyperlinks)

        # Create a paragraph for the TOC field
        toc_para = doc.add_paragraph()

        # Append all field runs to the paragraph
        for run_elem in toc_field_runs:
            toc_para._element.append(run_elem)
