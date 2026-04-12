"""Jinja2 template engine using docxtpl."""
from pathlib import Path

from docxtpl import DocxTemplate

from autodoc.template.context_loader import load_context
from autodoc.template.filters import register_filters


class TemplateEngine:
    def render(self, template_path: str, context_path: str, output_path: str) -> None:
        """Render a .docx template with Jinja2 variables from a context file."""
        tpl = DocxTemplate(template_path)
        register_filters(tpl.jinja_env)
        context = load_context(context_path)
        tpl.render(context)
        tpl.save(output_path)

    def render_with_context(self, template_path: str, context: dict, output_path: str) -> None:
        """Render with a pre-loaded context dict."""
        tpl = DocxTemplate(template_path)
        register_filters(tpl.jinja_env)
        tpl.render(context)
        tpl.save(output_path)
