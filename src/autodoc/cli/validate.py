"""autodoc validate command."""
import click


@click.command()
@click.argument("config_path", type=click.Path(exists=True))
def validate(config_path):
    """Validate a YAML configuration file against the schema.

    CONFIG_PATH is the path to the YAML configuration file.
    """
    from autodoc.schema.loader import load_config
    from autodoc.schema.validators import validate_config

    try:
        config = load_config(config_path)
        click.echo("Schema validation: PASSED")
    except Exception as e:
        click.echo(f"Schema validation: FAILED")
        click.echo(f"Error: {e}", err=True)
        raise SystemExit(1)

    warnings = validate_config(config)
    if warnings:
        click.echo(f"\nWarnings ({len(warnings)}):")
        for w in warnings:
            click.echo(f"  - {w}")
    else:
        click.echo("No warnings.")
