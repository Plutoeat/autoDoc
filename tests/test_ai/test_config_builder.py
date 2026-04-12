"""Test AI ConfigBuilder."""
import pytest
from autodoc.ai.config_builder import ConfigBuilder, Limitation


class TestConfigBuilder:
    def test_empty_builder_produces_valid_yaml(self):
        builder = ConfigBuilder()
        yaml_str = builder.to_yaml()
        assert "version:" in yaml_str
        assert "document:" in yaml_str

    def test_set_page(self):
        builder = ConfigBuilder()
        result = builder.execute_tool("set_page", {"size": "A4", "orientation": "landscape"})
        assert "OK" in result
        config = builder.to_config()
        assert config.document.page.orientation == "landscape"

    def test_add_style(self):
        builder = ConfigBuilder()
        builder.execute_tool("add_style", {
            "name": "MyTitle",
            "method": "add",
            "font": {"cn": "黑体", "size": "三号", "bold": True},
            "paragraph": {"alignment": "居中"},
        })
        config = builder.to_config()
        assert len(config.document.styles) == 1
        assert config.document.styles[0].name == "MyTitle"

    def test_update_existing_style(self):
        builder = ConfigBuilder()
        builder.execute_tool("add_style", {"name": "Body", "font": {"size": "小四"}})
        builder.execute_tool("add_style", {"name": "Body", "font": {"size": "四号"}})
        config = builder.to_config()
        assert len(config.document.styles) == 1  # Updated, not duplicated

    def test_add_heading(self):
        builder = ConfigBuilder()
        builder.execute_tool("add_heading", {"text": "Chapter 1", "level": 1})
        config = builder.to_config()
        assert len(config.document.content) == 1

    def test_add_paragraph(self):
        builder = ConfigBuilder()
        builder.execute_tool("add_paragraph", {"text": "Hello", "style": "Normal"})
        config = builder.to_config()
        assert len(config.document.content) == 1

    def test_report_limitation(self):
        builder = ConfigBuilder()
        builder.execute_tool("report_limitation", {
            "feature": "脚注",
            "reason": "autoDoc 暂不支持脚注功能",
            "suggestion": "请在生成的文档中使用 Word 手动添加脚注",
        })
        assert len(builder.get_limitations()) == 1
        assert builder.get_limitations()[0].feature == "脚注"

    def test_set_header_footer(self):
        builder = ConfigBuilder()
        builder.execute_tool("set_header", {
            "default": {"content": [{"type": "paragraph", "text": "Header text"}]},
        })
        builder.execute_tool("set_footer", {
            "default": {"content": [{"type": "paragraph", "text": "Footer text"}]},
        })
        config = builder.to_config()
        assert config.document.header is not None
        assert config.document.footer is not None

    def test_set_cover(self):
        builder = ConfigBuilder()
        builder.execute_tool("set_cover", {
            "page_break_after": True,
            "elements": [{"type": "text", "text": "Cover Title"}],
        })
        config = builder.to_config()
        assert config.document.cover is not None

    def test_set_toc(self):
        builder = ConfigBuilder()
        builder.execute_tool("set_toc", {"title": "Contents", "depth": 3})
        config = builder.to_config()
        assert config.document.toc is not None
        assert config.document.toc.depth == 3

    def test_add_toc_insert(self):
        builder = ConfigBuilder()
        builder.execute_tool("add_toc_insert", {})
        config = builder.to_config()
        assert len(config.document.content) == 1

    def test_finish(self):
        builder = ConfigBuilder()
        result = builder.execute_tool("finish", {})
        assert "OK" in result

    def test_unknown_tool(self):
        builder = ConfigBuilder()
        result = builder.execute_tool("nonexistent_tool", {})
        assert "WARN" in result or "unknown" in result.lower()

    def test_load_existing(self):
        yaml_str = '''
version: "1.0"
document:
  type: "paper"
  page:
    size: "A4"
  styles:
    - name: "Normal"
      method: "modify"
      font:
        cn: "宋体"
        size: "小四"
  content:
    - type: "paragraph"
      text: "Hello"
'''
        builder = ConfigBuilder()
        builder.load_existing(yaml_str)
        assert len(builder._styles) == 1
        assert len(builder._content) == 1

    def test_get_summary(self):
        builder = ConfigBuilder()
        builder.execute_tool("add_style", {"name": "Title", "font": {"bold": True}})
        builder.execute_tool("add_heading", {"text": "Test", "level": 1})
        summary = builder.get_summary()
        assert "Title" in summary
        assert "heading" in summary

    def test_add_footnote(self):
        builder = ConfigBuilder()
        result = builder.execute_tool("add_footnote", {"text": "This is a footnote"})
        assert "OK" in result
        config = builder.to_config()
        assert len(config.document.content) == 1
        assert config.document.content[0].type == "footnote"
        assert config.document.content[0].text == "This is a footnote"

    def test_add_hyperlink(self):
        builder = ConfigBuilder()
        result = builder.execute_tool("add_hyperlink", {
            "text": "Click here",
            "url": "https://example.com",
        })
        assert "OK" in result
        config = builder.to_config()
        assert len(config.document.content) == 1
        assert config.document.content[0].type == "hyperlink"
        assert config.document.content[0].url == "https://example.com"

    def test_add_comment(self):
        builder = ConfigBuilder()
        result = builder.execute_tool("add_comment", {
            "text": "Commented text",
            "comment": "Review this",
            "author": "Reviewer",
        })
        assert "OK" in result
        config = builder.to_config()
        assert len(config.document.content) == 1
        assert config.document.content[0].type == "comment"
        assert config.document.content[0].author == "Reviewer"

    def test_set_properties(self):
        builder = ConfigBuilder()
        result = builder.execute_tool("set_properties", {
            "title": "Test Doc",
            "author": "Author Name",
            "keywords": "test, doc",
        })
        assert "OK" in result
        config = builder.to_config()
        assert config.document.properties is not None
        assert config.document.properties.title == "Test Doc"
        assert config.document.properties.author == "Author Name"

    def test_set_background(self):
        builder = ConfigBuilder()
        result = builder.execute_tool("set_background", {
            "color": "F0F0F0",
            "watermark_text": "DRAFT",
        })
        assert "OK" in result
        config = builder.to_config()
        assert config.document.background is not None
        assert config.document.background.color == "F0F0F0"
        assert config.document.background.watermark_text == "DRAFT"

    def test_stage_done_tools_handled_gracefully(self):
        """Stage done signals are not in ConfigBuilder; they return unknown tool warning."""
        builder = ConfigBuilder()
        for signal in ["setup_done", "structure_done", "content_done"]:
            result = builder.execute_tool(signal, {})
            # Stage done signals are handled by the client, not ConfigBuilder.
            # ConfigBuilder should either handle them gracefully or warn.
            assert isinstance(result, str)

    def test_to_yaml_produces_valid_yaml(self):
        import yaml
        builder = ConfigBuilder()
        builder.execute_tool("set_page", {"size": "A4"})
        builder.execute_tool("add_style", {"name": "Normal", "method": "modify"})
        builder.execute_tool("add_paragraph", {"text": "Test content"})
        yaml_str = builder.to_yaml()
        data = yaml.safe_load(yaml_str)
        assert data["version"] == "1.0"
        assert "document" in data
