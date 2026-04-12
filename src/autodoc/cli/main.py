"""autodoc CLI entry point."""
import click
from autodoc import __version__


@click.group()
@click.version_option(__version__, prog_name="autodoc")
def cli():
    """autoDoc - YAML-driven Word document generation framework."""
    pass


# Import and register subcommands
from autodoc.cli.generate import generate
from autodoc.cli.render import render
from autodoc.cli.validate import validate
from autodoc.cli.init_cmd import init
from autodoc.cli.ai_cmd import ai
from autodoc.cli.ai_config_cmd import ai_config

cli.add_command(generate)
cli.add_command(render)
cli.add_command(validate)
cli.add_command(init)
cli.add_command(ai)
cli.add_command(ai_config)
