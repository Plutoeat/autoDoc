"""Content control (SDT) builder."""
from autodoc.builders.base import BaseBuilder
from autodoc.core.context import BuildContext
from autodoc.xml.sdt_xml import build_sdt


class SDTBuilder(BaseBuilder):
    def build(self, context, config):
        doc = context.document.doc
        sdt = build_sdt(
            sdt_type=config.sdt_type,
            tag=config.tag,
            title=config.title,
            text=config.text,
            options=config.options,
            date_format=config.date_format,
        )
        doc.element.body.append(sdt)
