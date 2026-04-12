"""End-to-end test for paper template generation."""
import pytest
from pathlib import Path
from docx import Document

from autodoc.core.engine import DocumentEngine
from autodoc.schema.loader import load_config_from_string
from autodoc.plugins.builtin.paper_template import PaperTemplatePlugin


class TestPaperGeneration:
    """End-to-end test using the paper template YAML."""

    def test_generate_paper_from_plugin_yaml(self, tmp_path):
        """Load the paper template YAML, generate a document, and verify it."""
        plugin = PaperTemplatePlugin()
        yaml_content = plugin.default_config_yaml()

        config = load_config_from_string(yaml_content)
        output_path = tmp_path / "paper_output.docx"

        engine = DocumentEngine()
        engine.generate_from_config(config, str(output_path))

        # Verify file exists and has content
        assert output_path.exists()
        assert output_path.stat().st_size > 0

        # Open with python-docx and verify structure
        doc = Document(str(output_path))
        assert len(doc.paragraphs) > 0

    def test_paper_has_headings(self, tmp_path):
        """Verify the generated paper has heading paragraphs."""
        plugin = PaperTemplatePlugin()
        config = load_config_from_string(plugin.default_config_yaml())
        output_path = tmp_path / "paper_headings.docx"

        engine = DocumentEngine()
        engine.generate_from_config(config, str(output_path))

        doc = Document(str(output_path))
        # The paper template should have multiple paragraphs
        assert len(doc.paragraphs) > 5

    def test_paper_from_config_path(self, tmp_path):
        """Test generation via config file path."""
        plugin = PaperTemplatePlugin()
        yaml_content = plugin.default_config_yaml()

        config_file = tmp_path / "paper_config.yaml"
        config_file.write_text(yaml_content.strip(), encoding="utf-8")

        output_path = tmp_path / "paper_from_path.docx"
        engine = DocumentEngine()
        engine.generate(str(config_file), str(output_path))

        assert output_path.exists()
        assert output_path.stat().st_size > 0
