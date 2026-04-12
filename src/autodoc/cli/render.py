"""autodoc render command."""
import click


@click.command()
@click.argument("template_path", type=click.Path(exists=True))
@click.argument("context_path", type=click.Path(exists=True))
@click.option("-o", "--output", "output_path", default=None,
              help="Output file path. Default: <template_name>_rendered.docx")
def render(template_path, context_path, output_path):
    """Render a .docx template with Jinja2 variables from a context file.

    TEMPLATE_PATH is the .docx template with Jinja2 tags.
    CONTEXT_PATH is the YAML or JSON file with context variables.
    """
    from pathlib import Path
    from autodoc.core.engine import DocumentEngine

    if not output_path:
        output_path = Path(template_path).stem + "_rendered.docx"

    engine = DocumentEngine()
    try:
        engine.render(template_path, context_path, output_path)
        click.echo(f"Rendered: {output_path}")
    except Exception as e:
        click.echo(f"Error: {e}", err=True)
        raise SystemExit(1)
