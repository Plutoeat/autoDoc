"""Tests for autodoc.plugins.registry module."""
import pytest
from autodoc.plugins.registry import PluginRegistry
from autodoc.plugins.builtin.paper_template import PaperTemplatePlugin
from autodoc.plugins.builtin.report_template import ReportTemplatePlugin


class TestPluginRegistry:
    """Tests for PluginRegistry."""

    def test_discover_finds_templates(self):
        registry = PluginRegistry()
        registry.discover()
        templates = registry.list_templates()
        # Should find at least the paper and report templates
        assert len(templates) >= 2

    def test_list_templates_returns_paper_and_report(self):
        registry = PluginRegistry()
        registry.discover()
        template_names = [t.name for t in registry.list_templates()]
        assert "论文" in template_names
        assert "报告" in template_names

    def test_get_template_paper(self):
        registry = PluginRegistry()
        registry.discover()
        paper = registry.get_template("论文")
        assert paper is not None
        assert isinstance(paper, PaperTemplatePlugin)

    def test_get_template_report(self):
        registry = PluginRegistry()
        registry.discover()
        report = registry.get_template("报告")
        assert report is not None
        assert isinstance(report, ReportTemplatePlugin)

    def test_get_nonexistent_template(self):
        registry = PluginRegistry()
        registry.discover()
        result = registry.get_template("nonexistent_template")
        assert result is None

    def test_register_template_manually(self):
        registry = PluginRegistry()
        plugin = PaperTemplatePlugin()
        registry.register_template(plugin)
        assert registry.get_template("论文") is plugin

    def test_paper_plugin_has_valid_yaml(self):
        plugin = PaperTemplatePlugin()
        yaml = plugin.default_config_yaml()
        assert "version" in yaml
        assert "document" in yaml

    def test_report_plugin_has_valid_yaml(self):
        plugin = ReportTemplatePlugin()
        yaml = plugin.default_config_yaml()
        assert "version" in yaml
        assert "document" in yaml
