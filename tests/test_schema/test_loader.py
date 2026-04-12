"""Tests for autodoc.schema.loader module."""
import pytest
from autodoc.schema.loader import load_config, load_config_from_string
from autodoc.schema.models import DocumentConfig


class TestLoadConfigFromString:
    """Tests for load_config_from_string."""

    def test_valid_yaml(self):
        yaml_str = """
version: "1.0"
document:
  type: "custom"
  content:
    - type: "paragraph"
      text: "Hello"
"""
        config = load_config_from_string(yaml_str)
        assert isinstance(config, DocumentConfig)
        assert config.document.type == "custom"
        assert len(config.document.content) == 1

    def test_minimal_yaml(self):
        yaml_str = """
version: "1.0"
document:
  content: []
"""
        config = load_config_from_string(yaml_str)
        assert config.document.content == []

    def test_invalid_yaml_raises(self):
        yaml_str = """
version: "1.0"
document:
  content:
    - type: "unknown_block_type"
"""
        with pytest.raises(Exception):
            load_config_from_string(yaml_str)

    def test_malformed_yaml_raises(self):
        yaml_str = """
version: "1.0"
document: [[[invalid
"""
        with pytest.raises(Exception):
            load_config_from_string(yaml_str)


class TestLoadConfig:
    """Tests for load_config with file path."""

    def test_load_from_file(self, tmp_path):
        yaml_content = """
version: "1.0"
document:
  type: "test"
  content:
    - type: "paragraph"
      text: "From file"
"""
        config_file = tmp_path / "test_config.yaml"
        config_file.write_text(yaml_content, encoding="utf-8")

        config = load_config(config_file)
        assert isinstance(config, DocumentConfig)
        assert config.document.type == "test"

    def test_load_nonexistent_file_raises(self, tmp_path):
        with pytest.raises(FileNotFoundError):
            load_config(tmp_path / "nonexistent.yaml")

    def test_load_with_styles(self, tmp_path):
        yaml_content = """
version: "1.0"
document:
  styles:
    - name: "MyStyle"
      method: "add"
      font:
        cn: "黑体"
        size: "三号"
  content: []
"""
        config_file = tmp_path / "styles.yaml"
        config_file.write_text(yaml_content, encoding="utf-8")

        config = load_config(config_file)
        assert len(config.document.styles) == 1
        assert config.document.styles[0].name == "MyStyle"
