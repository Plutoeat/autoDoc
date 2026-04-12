"""Document generation engine."""
from pathlib import Path
from autodoc.core.document import AutoDocDocument
from autodoc.core.context import BuildContext
from autodoc.core.pipeline import Pipeline, BuildPhase
from autodoc.schema.loader import load_config
from autodoc.schema.models import DocumentConfig


class StylePhase(BuildPhase):
    """Apply style definitions."""

    @property
    def name(self) -> str:
        return "styles"

    def execute(self, context: BuildContext) -> None:
        from autodoc.builders.style_builder import StyleBuilder
        builder = StyleBuilder()
        for style_config in context.config.document.styles:
            builder.build(context, style_config)


class SectionPhase(BuildPhase):
    """Configure initial page setup."""

    @property
    def name(self) -> str:
        return "sections"

    def execute(self, context: BuildContext) -> None:
        from autodoc.builders.section_builder import SectionBuilder
        builder = SectionBuilder()
        builder.build(context, context.config.document.page)


class CoverPhase(BuildPhase):
    """Generate cover page."""

    @property
    def name(self) -> str:
        return "cover"

    def execute(self, context: BuildContext) -> None:
        if context.config.document.cover:
            from autodoc.builders.cover_builder import CoverBuilder
            builder = CoverBuilder()
            builder.build(context, context.config.document.cover)


class HeaderFooterPhase(BuildPhase):
    """Configure headers and footers."""

    @property
    def name(self) -> str:
        return "header_footer"

    def execute(self, context: BuildContext) -> None:
        from autodoc.builders.header_footer_builder import HeaderFooterBuilder
        builder = HeaderFooterBuilder()
        if context.config.document.header:
            builder.build_header(context, context.config.document.header)
        if context.config.document.footer:
            builder.build_footer(context, context.config.document.footer)


class ContentPhase(BuildPhase):
    """Process all content blocks."""

    @property
    def name(self) -> str:
        return "content"

    def execute(self, context: BuildContext) -> None:
        from autodoc.builders.content_dispatcher import ContentDispatcher
        dispatcher = ContentDispatcher()
        for block in context.config.document.content:
            dispatcher.dispatch(context, block)


class DocumentEngine:
    """Main document generation orchestrator."""

    def generate(self, config_path: str | Path, output_path: str | Path) -> None:
        """Mode 1: Generate document from YAML config."""
        config = load_config(config_path)
        self._build_and_save(config, output_path)

    def generate_from_config(self, config: DocumentConfig, output_path: str | Path) -> None:
        """Generate document from a pre-loaded config."""
        self._build_and_save(config, output_path)

    def render(self, template_path: str | Path, context_path: str | Path,
               output_path: str | Path) -> None:
        """Mode 2: Render a .docx template with Jinja2 context."""
        from autodoc.template.engine import TemplateEngine
        engine = TemplateEngine()
        engine.render(str(template_path), str(context_path), str(output_path))

    def _build_and_save(self, config: DocumentConfig, output_path: str | Path) -> None:
        """Execute the build pipeline and save the document."""
        doc = AutoDocDocument()
        context = BuildContext(document=doc, config=config)

        pipeline = self._build_pipeline()
        pipeline.execute(context)

        doc.save(str(output_path))

    def _build_pipeline(self) -> Pipeline:
        """Create the standard build pipeline."""
        pipeline = Pipeline()
        pipeline.add_phase(StylePhase())
        pipeline.add_phase(SectionPhase())
        pipeline.add_phase(CoverPhase())
        pipeline.add_phase(HeaderFooterPhase())
        pipeline.add_phase(ContentPhase())
        return pipeline
