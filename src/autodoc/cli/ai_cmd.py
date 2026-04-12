"""autodoc ai command — generate document config from natural language."""
import click
from pathlib import Path


@click.command("ai")
@click.argument("description")
@click.option("-o", "--output", "output_path", default=None,
              help="Output YAML file path. Prints to stdout if not specified.")
@click.option("--generate", "generate_path", default=None,
              help="Also generate .docx from the resulting YAML.")
@click.option("--input", "input_path", default=None, type=click.Path(exists=True),
              help="Existing YAML config to modify (for incremental changes).")
@click.option("--base-url", default=None, help="Override API base URL.")
@click.option("--api-key", default=None, help="Override API key.")
@click.option("--model", default=None, help="Override model name.")
def ai(description, output_path, generate_path, input_path, base_url, api_key, model):
    """Generate document configuration from natural language description.

    DESCRIPTION is a natural language description of the document you want.

    Examples:

      autodoc ai "A4论文，黑体三号一级标题居中，宋体小四正文首行缩进"

      autodoc ai "英文简历，Calibri 11pt" -o resume.yaml

      autodoc ai "把页眉改成红色加粗" --input existing.yaml -o updated.yaml

      autodoc ai "采购合同模板" -o contract.yaml --generate contract.docx
    """
    from autodoc.ai.config import AIConfig

    # Load config
    overrides = {}
    if base_url:
        overrides["base_url"] = base_url
    if api_key:
        overrides["api_key"] = api_key
    if model:
        overrides["model"] = model

    config = AIConfig.load(**overrides)
    errors = config.validate()
    if errors:
        for e in errors:
            click.echo(f"Error: {e}", err=True)
        raise SystemExit(1)

    # Load existing YAML if provided
    existing_yaml = None
    if input_path:
        existing_yaml = Path(input_path).read_text(encoding="utf-8")

    # Run AI generation
    from autodoc.ai.client import AIClient

    click.echo(f"🤖 Using model: {config.model}")
    click.echo(f"   Generating from: \"{description[:80]}{'...' if len(description) > 80 else ''}\"")

    try:
        client = AIClient(config)
        result = client.generate(description, existing_yaml)
    except ImportError as e:
        click.echo(f"Error: {e}", err=True)
        raise SystemExit(1)
    except Exception as e:
        click.echo(f"Error: AI generation failed: {e}", err=True)
        raise SystemExit(1)

    # Output YAML
    if output_path:
        Path(output_path).write_text(result.yaml_str, encoding="utf-8")
        click.echo(f"\n📄 Config saved: {output_path}")
    else:
        click.echo("\n--- Generated YAML ---")
        click.echo(result.yaml_str)

    # Print report (always)
    click.echo(f"\n{result.format_report()}")

    # Optionally generate .docx
    if generate_path:
        from autodoc.core.engine import DocumentEngine
        from autodoc.schema.loader import load_config_from_string

        try:
            doc_config = load_config_from_string(result.yaml_str)
            engine = DocumentEngine()
            engine.generate_from_config(doc_config, generate_path)
            click.echo(f"\n📝 Document generated: {generate_path}")
        except Exception as e:
            click.echo(f"\n⚠️  YAML validation/generation failed: {e}", err=True)
            click.echo("   The YAML has been saved. Please review and fix manually.", err=True)
