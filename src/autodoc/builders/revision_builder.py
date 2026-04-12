"""Revision tracking builder."""
from autodoc.builders.base import BaseBuilder
from autodoc.core.context import BuildContext
from autodoc.xml.revision_xml import build_insertion, build_deletion


class RevisionBuilder(BaseBuilder):
    def build(self, context, config):
        doc = context.document.doc
        p = doc.add_paragraph()

        if config.revision_type == "insert":
            elem = build_insertion(config.text, config.author, config.date)
        elif config.revision_type == "delete":
            elem = build_deletion(config.text, config.author, config.date)
        else:
            return

        p._element.append(elem)
