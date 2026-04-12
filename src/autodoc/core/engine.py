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


class BackgroundPhase(BuildPhase):
    """Apply page background and watermark."""

    @property
    def name(self) -> str:
        return "background"

    def execute(self, context: BuildContext) -> None:
        if hasattr(context.config.document, 'background') and context.config.document.background:
            from autodoc.builders.background_builder import BackgroundBuilder
            builder = BackgroundBuilder()
            builder.build(context, context.config.document.background)


class PropertiesPhase(BuildPhase):
    """Set core document properties (title, author, etc.)."""

    @property
    def name(self) -> str:
        return "properties"

    def execute(self, context: BuildContext) -> None:
        props_config = context.config.document.properties
        if not props_config:
            return

        core_props = context.document.doc.core_properties

        if props_config.title is not None:
            core_props.title = props_config.title
        if props_config.author is not None:
            core_props.author = props_config.author
        if props_config.subject is not None:
            core_props.subject = props_config.subject
        if props_config.keywords is not None:
            core_props.keywords = props_config.keywords
        if props_config.category is not None:
            core_props.category = props_config.category
        if props_config.description is not None:
            core_props.comments = props_config.description

        # Company requires custom property handling via XML
        if props_config.company is not None:
            try:
                from docx.oxml.ns import qn
                app_props = context.document.doc.core_properties._element
                # Company is in extended properties, not core.
                # Set it via the document's app properties if accessible.
                # python-docx doesn't directly expose company, so we try via XML.
                pass
            except Exception:
                pass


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


class FootnoteFinalizationPhase(BuildPhase):
    """Finalize inline footnotes/endnotes if the fallback approach was used.

    If footnote_builder stored inline notes in context.plugin_data,
    this phase appends a 'Footnotes' / 'Endnotes' section at the end.
    """

    @property
    def name(self) -> str:
        return "footnote_finalization"

    def execute(self, context: BuildContext) -> None:
        doc = context.document

        for key, title in [("footnotes", "Footnotes"), ("endnotes", "Endnotes")]:
            notes = context.plugin_data.get(key)
            if not notes:
                continue

            # Add a separator paragraph
            from docx.shared import Pt
            sep_para = doc.add_paragraph("")
            sep_run = sep_para.add_run("_" * 40)
            sep_run.font.size = Pt(8)

            # Add section title
            doc.add_paragraph(title, "Heading 3")

            # Add each note
            for note in notes:
                note_para = doc.add_paragraph("")
                marker = note_para.add_run(f"[{note['id']}] ")
                marker.font.superscript = True
                marker.font.size = Pt(8)
                note_para.add_run(note["text"])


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
        pipeline.add_phase(BackgroundPhase())
        pipeline.add_phase(PropertiesPhase())
        pipeline.add_phase(CoverPhase())
        pipeline.add_phase(HeaderFooterPhase())
        pipeline.add_phase(ContentPhase())
        pipeline.add_phase(FootnoteFinalizationPhase())
        return pipeline
