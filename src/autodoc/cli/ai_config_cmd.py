"""autodoc ai-config command — manage AI configuration."""
import click


@click.command("ai-config")
@click.option("--set-base-url", default=None, help="Set API base URL.")
@click.option("--set-api-key", default=None, help="Set API key.")
@click.option("--set-model", default=None, help="Set model name.")
@click.option("--show", is_flag=True, help="Show current configuration.")
def ai_config(set_base_url, set_api_key, set_model, show):
    """Manage AI configuration (API credentials, model settings).

    Configuration is stored in ~/.autodoc/ai.yaml.
    Can also be set via environment variables: AUTODOC_AI_BASE_URL, AUTODOC_AI_API_KEY, AUTODOC_AI_MODEL.
    """
    from autodoc.ai.config import AIConfig, CONFIG_FILE

    config = AIConfig.load()

    if show:
        click.echo(f"Config file: {CONFIG_FILE}")
        click.echo(f"  base_url:    {config.base_url}")
        click.echo(f"  api_key:     {'*' * 8 + config.api_key[-4:] if len(config.api_key) > 4 else '(not set)'}")
        click.echo(f"  model:       {config.model}")
        click.echo(f"  temperature: {config.temperature}")
        click.echo(f"  max_tokens:  {config.max_tokens}")
        click.echo(f"  timeout:     {config.timeout}s")
        return

    changed = False
    if set_base_url:
        config.base_url = set_base_url
        changed = True
    if set_api_key:
        config.api_key = set_api_key
        changed = True
    if set_model:
        config.model = set_model
        changed = True

    if changed:
        config.save()
        click.echo(f"Configuration saved to {CONFIG_FILE}")
    else:
        click.echo("No changes. Use --show to view current config, or --set-* to update.")
