"""autodoc init command."""
import click
from pathlib import Path


@click.command("init")
@click.argument("name", default="config")
@click.option("--type", "doc_type", default=None,
              help="Template type to base the config on (e.g., 论文)")
@click.option("-o", "--output-dir", default=".",
              help="Directory to create the config file in.")
def init(name, doc_type, output_dir):
    """Create a new YAML configuration file from a template.

    NAME is the name for the config file (without extension).
    """
    output_path = Path(output_dir) / f"{name}.yaml"

    if output_path.exists():
        if not click.confirm(f"{output_path} already exists. Overwrite?"):
            raise SystemExit(0)

    if doc_type:
        # Use built-in template
        from autodoc.plugins.registry import PluginRegistry
        registry = PluginRegistry()
        registry.discover()
        template = registry.get_template(doc_type)
        if template:
            yaml_content = template.default_config_yaml()
        else:
            available = [t.name for t in registry.list_templates()]
            click.echo(f"Template '{doc_type}' not found. Available: {', '.join(available) or 'none'}", err=True)
            click.echo("Creating default config instead.")
            yaml_content = _default_yaml()
    else:
        yaml_content = _default_yaml()

    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(yaml_content.strip() + "\n", encoding="utf-8")
    click.echo(f"Created: {output_path}")


def _default_yaml() -> str:
    return '''
version: "1.0"
document:
  type: "custom"
  page:
    size: "A4"
    orientation: "portrait"
    margins:
      top: 2.54
      bottom: 2.54
      left: 3.18
      right: 3.18
  styles:
    - name: "Normal"
      method: "modify"
      font:
        cn: "宋体"
        en: "Times New Roman"
        size: "小四"
      paragraph:
        alignment: "左对齐"
        first_line_indent: "2chars"
        line_spacing_rule: "单倍行距"
  content:
    - type: "paragraph"
      text: "在此输入内容"
      style: "Normal"
'''
