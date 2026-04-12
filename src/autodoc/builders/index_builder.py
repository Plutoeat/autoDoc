"""Index entry and index field builder."""
from autodoc.builders.base import BaseBuilder
from autodoc.core.context import BuildContext
from autodoc.xml.field_xml import build_field_simple, build_field_complex
from autodoc.xml.namespaces import qn


class IndexBuilder(BaseBuilder):
    def build_entry(self, context, config):
        """Add an index entry (XE field) to the document."""
        doc = context.document.doc
        entry = config.entry
        if config.sub_entry:
            entry = f'{config.entry}:{config.sub_entry}'

        instruction = f' XE "{entry}" '
        field = build_field_simple(instruction)

        # Add visible text + hidden XE field
        p = doc.add_paragraph(config.text)
        p._element.append(field)

    def build_index(self, context, config=None):
        """Insert an INDEX field at the current position."""
        doc = context.document.doc
        p = doc.add_paragraph()

        runs = build_field_complex(' INDEX \\h "A" \\c "2" ')
        for r in runs:
            p._element.append(r)
