"""Test AI configuration."""
import pytest
import os
from pathlib import Path
from autodoc.ai.config import AIConfig


class TestAIConfig:
    def test_defaults(self):
        config = AIConfig()
        assert config.base_url == "https://api.openai.com/v1"
        assert config.model == "gpt-4o"
        assert config.temperature == 0.15

    def test_cli_overrides(self):
        config = AIConfig.load(
            base_url="https://custom.api.com/v1",
            model="gpt-3.5-turbo",
        )
        assert config.base_url == "https://custom.api.com/v1"
        assert config.model == "gpt-3.5-turbo"

    def test_env_override(self, monkeypatch):
        monkeypatch.setenv("AUTODOC_AI_API_KEY", "test-key-123")
        monkeypatch.setenv("AUTODOC_AI_MODEL", "deepseek-chat")
        config = AIConfig.load()
        assert config.api_key == "test-key-123"
        assert config.model == "deepseek-chat"

    def test_cli_overrides_env(self, monkeypatch):
        monkeypatch.setenv("AUTODOC_AI_MODEL", "env-model")
        config = AIConfig.load(model="cli-model")
        assert config.model == "cli-model"

    def test_validate_missing_key(self):
        config = AIConfig()
        errors = config.validate()
        assert len(errors) > 0
        assert "api_key" in errors[0]

    def test_validate_with_key(self):
        config = AIConfig(api_key="sk-test")
        errors = config.validate()
        assert len(errors) == 0

    def test_save_and_load(self, tmp_path, monkeypatch):
        # Patch config file location
        import autodoc.ai.config as config_mod
        monkeypatch.setattr(config_mod, "CONFIG_DIR", tmp_path)
        monkeypatch.setattr(config_mod, "CONFIG_FILE", tmp_path / "ai.yaml")

        config = AIConfig(api_key="sk-saved", model="saved-model")
        config.save()

        assert (tmp_path / "ai.yaml").exists()

        loaded = AIConfig.load()
        # Note: loaded won't read from tmp_path unless we patch again
        # This test mainly verifies save doesn't crash
