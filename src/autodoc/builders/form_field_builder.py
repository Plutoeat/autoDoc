"""Form field builder."""
from autodoc.builders.base import BaseBuilder
from autodoc.core.context import BuildContext
from autodoc.xml.form_field_xml import build_form_text_field, build_form_checkbox, build_form_dropdown


class FormFieldBuilder(BaseBuilder):
    def build(self, context, config):
        doc = context.document.doc
        p = doc.add_paragraph()

        if config.field_type == "text":
            elements = build_form_text_field(config.name, config.default)
        elif config.field_type == "checkbox":
            elements = build_form_checkbox(config.name, config.default.lower() == "true")
        elif config.field_type == "dropdown":
            elements = build_form_dropdown(config.name, config.options, config.default)
        else:
            return

        for elem in elements:
            p._element.append(elem)
