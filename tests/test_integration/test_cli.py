"""Tests for autodoc CLI commands."""
import pytest
from click.testing import CliRunner

from autodoc.cli.main import cli
from autodoc import __version__


@pytest.fixture
def runner():
    return CliRunner()


@pytest.fixture
def valid_yaml_file(tmp_path):
    """Create a valid YAML config file for CLI testing."""
    yaml_content = """
version: "1.0"
document:
  type: "custom"
  page:
    size: "A4"
  styles:
    - name: "Normal"
      method: "modify"
      font:
        cn: "宋体"
        size: "小四"
      paragraph:
        alignment: "左对齐"
        line_spacing_rule: "单倍行距"
  content:
    - type: "paragraph"
      text: "CLI test document"
"""
    config_file = tmp_path / "cli_test.yaml"
    config_file.write_text(yaml_content, encoding="utf-8")
    return config_file


class TestCLIVersion:
    def test_version_flag(self, runner):
        result = runner.invoke(cli, ["--version"])
        assert result.exit_code == 0
        assert __version__ in result.output


class TestCLIHelp:
    def test_help_flag(self, runner):
        result = runner.invoke(cli, ["--help"])
        assert result.exit_code == 0
        assert "autoDoc" in result.output or "autodoc" in result.output.lower()

    def test_generate_help(self, runner):
        result = runner.invoke(cli, ["generate", "--help"])
        assert result.exit_code == 0
        assert "CONFIG_PATH" in result.output

    def test_validate_help(self, runner):
        result = runner.invoke(cli, ["validate", "--help"])
        assert result.exit_code == 0

    def test_init_help(self, runner):
        result = runner.invoke(cli, ["init", "--help"])
        assert result.exit_code == 0


class TestCLIInit:
    def test_init_creates_yaml(self, runner, tmp_path):
        result = runner.invoke(cli, ["init", "myconfig", "-o", str(tmp_path)])
        assert result.exit_code == 0

        output_file = tmp_path / "myconfig.yaml"
        assert output_file.exists()
        content = output_file.read_text(encoding="utf-8")
        assert "version" in content
        assert "document" in content

    def test_init_default_name(self, runner, tmp_path):
        result = runner.invoke(cli, ["init", "-o", str(tmp_path)])
        assert result.exit_code == 0
        assert (tmp_path / "config.yaml").exists()


class TestCLIValidate:
    def test_validate_valid_yaml(self, runner, valid_yaml_file):
        result = runner.invoke(cli, ["validate", str(valid_yaml_file)])
        assert result.exit_code == 0
        assert "PASSED" in result.output

    def test_validate_invalid_file(self, runner, tmp_path):
        bad_file = tmp_path / "bad.yaml"
        bad_file.write_text("not: valid: yaml: [[[", encoding="utf-8")
        result = runner.invoke(cli, ["validate", str(bad_file)])
        # Should fail since the YAML is malformed
        assert result.exit_code != 0 or "FAILED" in result.output


class TestCLIGenerate:
    def test_generate_creates_docx(self, runner, valid_yaml_file, tmp_path):
        output_path = tmp_path / "output.docx"
        result = runner.invoke(cli, [
            "generate", str(valid_yaml_file),
            "-o", str(output_path),
        ])
        assert result.exit_code == 0
        assert output_path.exists()
        assert output_path.stat().st_size > 0

    def test_generate_default_output_name(self, runner, valid_yaml_file, tmp_path, monkeypatch):
        # Change to tmp_path so the output goes there
        monkeypatch.chdir(tmp_path)
        result = runner.invoke(cli, ["generate", str(valid_yaml_file)])
        assert result.exit_code == 0
        assert "Generated" in result.output
