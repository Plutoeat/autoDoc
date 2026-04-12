"""YAML loading and Pydantic parsing for document configurations."""

from __future__ import annotations

from pathlib import Path

import yaml

from autodoc.schema.models import DocumentConfig


def load_config(path: str | Path) -> DocumentConfig:
    """Load and validate a YAML configuration file."""
    path = Path(path)
    with open(path, encoding="utf-8") as f:
        raw = yaml.safe_load(f)
    return DocumentConfig.model_validate(raw)


def load_config_from_string(content: str) -> DocumentConfig:
    """Load and validate configuration from a YAML string."""
    raw = yaml.safe_load(content)
    return DocumentConfig.model_validate(raw)
