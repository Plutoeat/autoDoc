"""Mail merge field builder."""
from autodoc.builders.base import BaseBuilder
from autodoc.core.context import BuildContext
from autodoc.xml.field_xml import build_field_simple


class MailMergeBuilder(BaseBuilder):
    def build(self, context, config):
        doc = context.document.doc
        instruction = f' MERGEFIELD {config.field_name} \\* MERGEFORMAT '
        field = build_field_simple(instruction)
        p = doc.add_paragraph()
        p._element.append(field)
        if config.display_text:
            # Override placeholder text
            from autodoc.xml.namespaces import qn
            for child in field:
                t = child.find(qn('w:t'))
                if t is not None:
                    t.text = config.display_text
