"""Shared test fixtures for autodoc tests."""
import pytest
from pathlib import Path


@pytest.fixture
def templates_dir():
    return Path(__file__).parent.parent / "templates"


@pytest.fixture
def engine():
    from autodoc.core.engine import DocumentEngine
    return DocumentEngine()


@pytest.fixture
def minimal_yaml():
    """Return a minimal valid YAML config string."""
    return """
version: "1.0"
document:
  type: "custom"
  page:
    size: "A4"
  content:
    - type: "paragraph"
      text: "Hello world"
"""


@pytest.fixture
def minimal_config(minimal_yaml):
    """Return a parsed minimal DocumentConfig."""
    from autodoc.schema.loader import load_config_from_string
    return load_config_from_string(minimal_yaml)
