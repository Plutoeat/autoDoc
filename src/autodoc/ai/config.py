"""AI configuration: API credentials and model parameters."""
from __future__ import annotations
import os
from dataclasses import dataclass, field
from pathlib import Path
import yaml


CONFIG_DIR = Path.home() / ".autodoc"
CONFIG_FILE = CONFIG_DIR / "ai.yaml"


@dataclass
class AIConfig:
    base_url: str = "https://api.openai.com/v1"
    api_key: str = ""
    model: str = "gpt-4o"
    temperature: float = 0.15
    max_tokens: int = 4096
    timeout: int = 120

    @classmethod
    def load(cls, **cli_overrides) -> "AIConfig":
        """Load config with priority: cli_overrides > env vars > config file > defaults."""
        # Start with defaults
        config = cls()

        # Layer 1: config file
        if CONFIG_FILE.exists():
            with open(CONFIG_FILE, encoding="utf-8") as f:
                file_data = yaml.safe_load(f) or {}
            for key in ("base_url", "api_key", "model", "temperature", "max_tokens", "timeout"):
                if key in file_data:
                    setattr(config, key, file_data[key])

        # Layer 2: environment variables
        env_map = {
            "AUTODOC_AI_BASE_URL": "base_url",
            "AUTODOC_AI_API_KEY": "api_key",
            "AUTODOC_AI_MODEL": "model",
        }
        for env_key, attr in env_map.items():
            val = os.environ.get(env_key)
            if val:
                setattr(config, attr, val)

        # Layer 3: CLI overrides (highest priority)
        for key, val in cli_overrides.items():
            if val is not None and hasattr(config, key):
                setattr(config, key, val)

        return config

    def save(self):
        """Save current config to ~/.autodoc/ai.yaml."""
        CONFIG_DIR.mkdir(parents=True, exist_ok=True)
        data = {
            "base_url": self.base_url,
            "api_key": self.api_key,
            "model": self.model,
            "temperature": self.temperature,
            "max_tokens": self.max_tokens,
            "timeout": self.timeout,
        }
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            yaml.dump(data, f, allow_unicode=True, default_flow_style=False)

    def validate(self) -> list[str]:
        """Return list of validation errors."""
        errors = []
        if not self.api_key:
            errors.append("api_key is not set. Use `autodoc ai-config --set-api-key YOUR_KEY` or set AUTODOC_AI_API_KEY env var.")
        return errors
