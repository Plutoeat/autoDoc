"""autodoc generate command."""
import click
from pathlib import Path


@click.command()
@click.argument("config_path", type=click.Path(exists=True))
@click.option("-o", "--output", "output_path", default=None,
              help="Output file path. Default: <config_name>.docx")
@click.option("-t", "--template", "template_name", default=None,
              help="Use a built-in template by name (e.g., 论文). Overrides config_path.")
def generate(config_path, output_path, template_name):
    """Generate a Word document from a YAML configuration file.

    CONFIG_PATH is the path to the YAML configuration file.
    """
    from autodoc.core.engine import DocumentEngine

    if template_name:
        # Use built-in template
        from autodoc.plugins.registry import PluginRegistry
        registry = PluginRegistry()
        registry.discover()
        template = registry.get_template(template_name)
        if not template:
            available = [t.name for t in registry.list_templates()]
            click.echo(f"Template '{template_name}' not found. Available: {', '.join(available) or 'none'}", err=True)
            raise SystemExit(1)

        from autodoc.schema.loader import load_config_from_string
        config = load_config_from_string(template.default_config_yaml())
        if not output_path:
            output_path = f"{template_name}.docx"
    else:
        if not output_path:
            output_path = Path(config_path).stem + ".docx"

    engine = DocumentEngine()

    try:
        if template_name:
            engine.generate_from_config(config, output_path)
        else:
            engine.generate(config_path, output_path)
        click.echo(f"Generated: {output_path}")
    except Exception as e:
        click.echo(f"Error: {e}", err=True)
        raise SystemExit(1)
