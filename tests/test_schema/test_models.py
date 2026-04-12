"""Tests for autodoc.schema.models Pydantic models."""
import pytest
from pydantic import ValidationError
from autodoc.schema.models import (
    DocumentConfig,
    DocumentSpec,
    FontConfig,
    PageConfig,
    StyleConfig,
    ParagraphBlock,
    HeadingBlock,
    ImageBlock,
    TableBlock,
    FormulaBlock,
    ListBlock,
    BreakBlock,
    SectionBlock,
    TocInsertBlock,
    CaptionConfig,
    MarginsConfig,
)


class TestDocumentConfig:
    """Tests for DocumentConfig root model."""

    def test_valid_minimal_config(self):
        data = {
            "version": "1.0",
            "document": {
                "type": "custom",
                "content": [
                    {"type": "paragraph", "text": "Hello"}
                ],
            }
        }
        config = DocumentConfig.model_validate(data)
        assert config.version == "1.0"
        assert config.document.type == "custom"
        assert len(config.document.content) == 1

    def test_default_version(self):
        data = {"document": {"content": []}}
        config = DocumentConfig.model_validate(data)
        assert config.version == "1.0"

    def test_extra_fields_forbidden(self):
        data = {
            "version": "1.0",
            "document": {"content": []},
            "unknown_field": "value",
        }
        with pytest.raises(ValidationError):
            DocumentConfig.model_validate(data)


class TestFontConfig:
    """Tests for FontConfig defaults."""

    def test_defaults(self):
        fc = FontConfig()
        assert fc.cn == "宋体"
        assert fc.en is None
        assert fc.size == "小四"
        assert fc.bold is False
        assert fc.italic is False
        assert fc.underline is False
        assert fc.color == "000000"

    def test_custom_values(self):
        fc = FontConfig(cn="黑体", size="三号", bold=True)
        assert fc.cn == "黑体"
        assert fc.size == "三号"
        assert fc.bold is True


class TestPageConfig:
    """Tests for PageConfig."""

    def test_defaults(self):
        pc = PageConfig()
        assert pc.size == "A4"
        assert pc.orientation == "portrait"
        assert pc.margins.top == 2.54
        assert pc.margins.bottom == 2.54

    def test_custom_size(self):
        pc = PageConfig(size="A3")
        assert pc.size == "A3"


class TestContentBlockDiscriminator:
    """Tests for ContentBlock discriminated union."""

    def test_paragraph_block(self):
        data = {"type": "paragraph", "text": "Hello"}
        block = ParagraphBlock.model_validate(data)
        assert block.type == "paragraph"
        assert block.text == "Hello"

    def test_heading_block(self):
        data = {"type": "heading", "text": "Title", "level": 1}
        block = HeadingBlock.model_validate(data)
        assert block.type == "heading"
        assert block.level == 1

    def test_table_block(self):
        data = {"type": "table", "rows": 3, "cols": 4}
        block = TableBlock.model_validate(data)
        assert block.rows == 3
        assert block.cols == 4

    def test_image_block(self):
        data = {"type": "image", "path": "test.png"}
        block = ImageBlock.model_validate(data)
        assert block.path == "test.png"
        assert block.placement == "inline"

    def test_formula_block(self):
        data = {"type": "formula", "latex": "E=mc^2"}
        block = FormulaBlock.model_validate(data)
        assert block.latex == "E=mc^2"

    def test_list_block(self):
        data = {"type": "list", "list_type": "bullet", "items": []}
        block = ListBlock.model_validate(data)
        assert block.list_type == "bullet"

    def test_break_block(self):
        data = {"type": "break", "break_type": "page"}
        block = BreakBlock.model_validate(data)
        assert block.break_type == "page"

    def test_section_block(self):
        data = {"type": "section"}
        block = SectionBlock.model_validate(data)
        assert block.break_type == "new_page"

    def test_toc_insert_block(self):
        data = {"type": "toc_insert"}
        block = TocInsertBlock.model_validate(data)
        assert block.type == "toc_insert"

    def test_invalid_type_raises(self):
        """An unknown content block type should raise ValidationError."""
        data = {
            "version": "1.0",
            "document": {
                "content": [
                    {"type": "nonexistent_type", "text": "Hello"}
                ],
            }
        }
        with pytest.raises(ValidationError):
            DocumentConfig.model_validate(data)


class TestStyleConfig:
    """Tests for StyleConfig."""

    def test_method_add(self):
        sc = StyleConfig(name="MyStyle", method="add")
        assert sc.method == "add"

    def test_method_modify(self):
        sc = StyleConfig(name="Normal", method="modify")
        assert sc.method == "modify"

    def test_default_method(self):
        sc = StyleConfig(name="MyStyle")
        assert sc.method == "add"

    def test_default_base_style(self):
        sc = StyleConfig(name="MyStyle")
        assert sc.base_style == "Normal"


class TestCaptionConfig:
    """Tests for CaptionConfig defaults."""

    def test_defaults(self):
        cc = CaptionConfig()
        assert cc.text == ""
        assert cc.category == "figure"
        assert cc.position == "below"
        assert cc.chapter_prefix is False
        assert cc.chapter_level == 1
        assert cc.separator == "-"

    def test_custom_values(self):
        cc = CaptionConfig(text="Figure 1", category="table", position="above")
        assert cc.text == "Figure 1"
        assert cc.category == "table"
        assert cc.position == "above"
