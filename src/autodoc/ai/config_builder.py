"""ConfigBuilder: receives tool calls, incrementally builds DocumentConfig."""
from __future__ import annotations
from dataclasses import dataclass, field
from typing import Any
import yaml

from autodoc.schema.models import (
    DocumentConfig, DocumentSpec, PageConfig, StyleConfig, FontConfig,
    ParagraphFormatConfig, HeaderFooterConfig, CoverConfig, TocConfig,
    ParagraphBlock, HeadingBlock, TableBlock, ImageBlock, FormulaBlock,
    ListBlock, BreakBlock, SectionBlock, TocInsertBlock, MarginsConfig,
    FootnoteBlock, EndnoteBlock, HyperlinkBlock, TextBoxBlock, CommentBlock,
    DocumentProperties, PageBackgroundConfig,
    MailMergeFieldBlock, FormFieldBlock, IndexEntryBlock, IndexInsertBlock,
    ShapeBlock, ContentControlBlock, RevisionBlock, BibliographyInsertBlock,
)

# Map tool names to content block model classes
BLOCK_TYPE_MAP = {
    "add_paragraph": ParagraphBlock,
    "add_heading": HeadingBlock,
    "add_table": TableBlock,
    "add_image": ImageBlock,
    "add_formula": FormulaBlock,
    "add_list": ListBlock,
    "add_break": BreakBlock,
    "add_section": SectionBlock,
    "add_footnote": FootnoteBlock,
    "add_endnote": EndnoteBlock,
    "add_hyperlink": HyperlinkBlock,
    "add_textbox": TextBoxBlock,
    "add_comment": CommentBlock,
    "add_mail_merge": MailMergeFieldBlock,
    "add_form_field": FormFieldBlock,
    "add_index_entry": IndexEntryBlock,
    "add_shape": ShapeBlock,
    "add_content_control": ContentControlBlock,
    "add_revision": RevisionBlock,
    "add_bibliography": BibliographyInsertBlock,
}


@dataclass
class Limitation:
    """A reported limitation — something the AI couldn't do."""
    feature: str
    reason: str
    suggestion: str


@dataclass
class ConfigBuilder:
    """Receives tool calls and incrementally builds a DocumentConfig."""
    _page: PageConfig = field(default_factory=PageConfig)
    _styles: list[StyleConfig] = field(default_factory=list)
    _content: list[Any] = field(default_factory=list)
    _header: HeaderFooterConfig | None = None
    _footer: HeaderFooterConfig | None = None
    _cover: CoverConfig | None = None
    _toc: TocConfig | None = None
    _background: PageBackgroundConfig | None = None
    _properties: DocumentProperties | None = None
    _limitations: list[Limitation] = field(default_factory=list)
    _doc_type: str = "custom"

    def execute_tool(self, name: str, arguments: dict) -> str:
        """Execute a tool call. Returns a status message for the LLM."""
        try:
            if name == "set_page":
                self._page = PageConfig.model_validate(arguments)
                return "OK: page configured"
            elif name == "add_style":
                style = StyleConfig.model_validate(arguments)
                # Check if updating existing style
                for i, s in enumerate(self._styles):
                    if s.name == style.name:
                        self._styles[i] = style
                        return f"OK: style '{style.name}' updated"
                self._styles.append(style)
                return f"OK: style '{style.name}' added"
            elif name == "set_header":
                self._header = HeaderFooterConfig.model_validate(arguments)
                return "OK: header configured"
            elif name == "set_footer":
                self._footer = HeaderFooterConfig.model_validate(arguments)
                return "OK: footer configured"
            elif name == "set_cover":
                self._cover = CoverConfig.model_validate(arguments)
                return "OK: cover configured"
            elif name == "set_toc":
                self._toc = TocConfig.model_validate(arguments)
                return "OK: TOC configured"
            elif name == "set_properties":
                self._properties = DocumentProperties.model_validate(arguments)
                return "OK: document properties configured"
            elif name == "set_background":
                self._background = PageBackgroundConfig.model_validate(arguments)
                return "OK: background configured"
            elif name == "add_toc_insert":
                self._content.append(TocInsertBlock())
                return "OK: TOC insert point added"
            elif name == "add_index_insert":
                self._content.append(IndexInsertBlock())
                return "OK: index insert point added"
            elif name in BLOCK_TYPE_MAP:
                block_cls = BLOCK_TYPE_MAP[name]
                block = block_cls.model_validate(arguments)
                self._content.append(block)
                return f"OK: {name.replace('add_', '')} added"
            elif name == "report_limitation":
                self._limitations.append(Limitation(
                    feature=arguments.get("feature", ""),
                    reason=arguments.get("reason", ""),
                    suggestion=arguments.get("suggestion", ""),
                ))
                return "OK: limitation recorded"
            elif name == "finish":
                return "OK: finished"
            else:
                return f"WARN: unknown tool '{name}', ignored"
        except Exception as e:
            return f"ERROR: {e}"

    def to_config(self) -> DocumentConfig:
        """Build the final DocumentConfig."""
        # Serialize content blocks to dicts for the model
        content_dicts = []
        for block in self._content:
            if hasattr(block, "model_dump"):
                content_dicts.append(block.model_dump(exclude_none=True))
            else:
                content_dicts.append(block)

        spec = DocumentSpec(
            type=self._doc_type,
            page=self._page,
            styles=self._styles,
            content=self._content,
            header=self._header,
            footer=self._footer,
            cover=self._cover,
            toc=self._toc,
            background=self._background,
            properties=self._properties,
        )
        return DocumentConfig(version="1.0", document=spec)

    def to_yaml(self) -> str:
        """Serialize the config to YAML string."""
        config = self.to_config()
        data = config.model_dump(exclude_none=True, mode="json")
        return yaml.dump(data, allow_unicode=True, default_flow_style=False, sort_keys=False)

    def get_limitations(self) -> list[Limitation]:
        """Return all reported limitations."""
        return list(self._limitations)

    def load_existing(self, yaml_str: str):
        """Load an existing YAML config for incremental modification."""
        from autodoc.schema.loader import load_config_from_string
        config = load_config_from_string(yaml_str)
        doc = config.document
        self._page = doc.page
        self._styles = list(doc.styles)
        self._content = list(doc.content)
        self._header = doc.header
        self._footer = doc.footer
        self._cover = doc.cover
        self._toc = doc.toc
        self._background = doc.background
        self._properties = doc.properties
        self._doc_type = doc.type

    def get_summary(self) -> str:
        """Return a human-readable summary of what was built."""
        parts = []
        parts.append(f"页面: {self._page.size} {self._page.orientation}")
        if self._styles:
            parts.append(f"样式: {len(self._styles)} 个 ({', '.join(s.name for s in self._styles)})")
        if self._content:
            type_counts = {}
            for block in self._content:
                t = getattr(block, 'type', 'unknown')
                type_counts[t] = type_counts.get(t, 0) + 1
            parts.append(f"内容: {', '.join(f'{v}个{k}' for k, v in type_counts.items())}")
        if self._cover:
            parts.append("封面: 已配置")
        if self._header:
            parts.append("页眉: 已配置")
        if self._footer:
            parts.append("页脚: 已配置")
        if self._toc:
            parts.append("目录: 已配置")
        if self._background:
            parts.append("背景: 已配置")
        if self._properties:
            parts.append("文档属性: 已配置")
        return " | ".join(parts)
