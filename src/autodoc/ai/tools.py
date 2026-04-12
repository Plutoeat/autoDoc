"""Tool definitions for OpenAI function calling, auto-derived from Pydantic models.

Tools are split into stages to stay within model context limits while
preserving FULL schema for every tool.
"""
from __future__ import annotations
import copy
from typing import Any
from autodoc.schema.models import (
    PageConfig, StyleConfig, HeaderFooterConfig, CoverConfig, TocConfig,
    ParagraphBlock, HeadingBlock, TableBlock, ImageBlock, FormulaBlock,
    ListBlock, BreakBlock, SectionBlock,
    FootnoteBlock, EndnoteBlock, HyperlinkBlock, TextBoxBlock, CommentBlock,
    DocumentProperties, PageBackgroundConfig,
    MailMergeFieldBlock, FormFieldBlock, IndexEntryBlock, ShapeBlock,
    ContentControlBlock, RevisionBlock, BibliographyInsertBlock,
)


# ── Stage definitions ────────────────────────────────────────────────

def get_stage_definitions() -> dict[str, list[dict]]:
    """Return tool definitions grouped by stage.

    Each stage is a focused subset of tools sent in a separate API call,
    keeping the total token count within model context limits while
    preserving the full JSON Schema for every tool.
    """
    return {
        "setup": _build_setup_tools(),
        "structure": _build_structure_tools(),
        "content": _build_content_tools(),
        "control": _build_control_tools(),
    }


def get_tool_definitions() -> list[dict]:
    """Return ALL tools as a flat list (for small-context fallback or testing)."""
    tools = []
    for stage_tools in get_stage_definitions().values():
        tools.extend(stage_tools)
    return tools


# ── Stage 1: Page, styles, document-level settings ───────────────────

def _build_setup_tools() -> list[dict]:
    return [
        _make_tool("set_page", "设置页面配置（纸张大小、方向、页边距、分栏、页面边框、行号、页码格式等）", PageConfig),
        _make_tool("add_style", "添加或修改样式定义（名称、字体、段落格式）。可多次调用添加多个样式。", StyleConfig),
        _make_tool("set_properties", "设置文档属性（标题、作者、关键词等）", DocumentProperties),
        _make_tool("set_background", "设置页面背景（颜色、水印文字）", PageBackgroundConfig),
        _make_tool("set_toc", "设置目录（标题、深度、超链接、图表目录）", TocConfig),
        _stage_done_tool("setup_done", "页面和样式设置完成，进入下一阶段"),
    ]


# ── Stage 2: Cover, header, footer ──────────────────────────────────

def _build_structure_tools() -> list[dict]:
    return [
        _make_tool("set_header", "设置页眉（内容、边框线、首页不同、奇偶页不同）", HeaderFooterConfig),
        _make_tool("set_footer", "设置页脚（内容、页码、边框线）", HeaderFooterConfig),
        _make_tool("set_cover", "设置封面页（元素：文字/图片/间距/分隔线/字段表格）", CoverConfig),
        _stage_done_tool("structure_done", "结构设置完成，进入内容生成阶段"),
    ]


# ── Stage 3: Content blocks ─────────────────────────────────────────

def _build_content_tools() -> list[dict]:
    return [
        _make_tool("add_paragraph", "添加段落（文本、样式、行内格式runs）", ParagraphBlock),
        _make_tool("add_heading", "添加标题（文本、级别1-9、样式）", HeadingBlock),
        _make_tool("add_table", "添加表格（行列、边框、合并、底纹、题注）", TableBlock),
        _make_tool("add_image", "添加图片（路径、尺寸、浮动、环绕、题注）", ImageBlock),
        _make_tool("add_formula", "添加LaTeX公式（行内/独立、编号）", FormulaBlock),
        _make_tool("add_list", "添加列表（编号/符号、多级、续行段落）", ListBlock),
        _make_tool("add_break", "添加换行/换页/分栏符", BreakBlock),
        _make_tool("add_section", "添加分节符（新页/连续/奇偶页）", SectionBlock),
        _make_tool("add_footnote", "添加脚注", FootnoteBlock),
        _make_tool("add_endnote", "添加尾注", EndnoteBlock),
        _make_tool("add_hyperlink", "添加超链接（外部URL或内部书签）", HyperlinkBlock),
        _make_tool("add_textbox", "添加浮动文本框", TextBoxBlock),
        _make_tool("add_comment", "添加批注", CommentBlock),
        _make_tool("add_mail_merge", "添加邮件合并域", MailMergeFieldBlock),
        _make_tool("add_form_field", "添加表单域（文本/复选/下拉）", FormFieldBlock),
        _make_tool("add_index_entry", "添加索引标记", IndexEntryBlock),
        _make_tool("add_shape", "添加基本形状（矩形/椭圆/箭头等）", ShapeBlock),
        _make_tool("add_content_control", "添加内容控件（SDT）", ContentControlBlock),
        _make_tool("add_revision", "添加修订标记（插入/删除）", RevisionBlock),
        _make_tool("add_bibliography", "添加参考文献列表", BibliographyInsertBlock),
        {
            "type": "function",
            "function": {
                "name": "add_toc_insert",
                "description": "在当前位置插入目录",
                "parameters": {"type": "object", "properties": {}, "required": []},
            }
        },
        {
            "type": "function",
            "function": {
                "name": "add_index_insert",
                "description": "在当前位置插入索引",
                "parameters": {"type": "object", "properties": {}, "required": []},
            }
        },
        _stage_done_tool("content_done", "内容生成完成，进入最终阶段"),
    ]


# ── Stage 4: Finish + limitation reporting ───────────────────────────

def _build_control_tools() -> list[dict]:
    return [
        {
            "type": "function",
            "function": {
                "name": "report_limitation",
                "description": "报告无法实现的用户需求。当用户要求的功能超出 autoDoc 当前能力时，必须调用此工具如实告知。",
                "parameters": {
                    "type": "object",
                    "properties": {
                        "feature": {"type": "string", "description": "用户要求的功能名称"},
                        "reason": {"type": "string", "description": "无法实现的原因"},
                        "suggestion": {"type": "string", "description": "建议用户如何手动处理"},
                    },
                    "required": ["feature", "reason", "suggestion"],
                },
            }
        },
        {
            "type": "function",
            "function": {
                "name": "finish",
                "description": "完成文档配置生成，输出最终结果",
                "parameters": {"type": "object", "properties": {}, "required": []},
            }
        },
    ]


# ── Helpers ──────────────────────────────────────────────────────────

def _stage_done_tool(name: str, description: str) -> dict:
    """A signal tool that indicates the current stage is complete."""
    return {
        "type": "function",
        "function": {
            "name": name,
            "description": description,
            "parameters": {"type": "object", "properties": {}, "required": []},
        }
    }


def _make_tool(name: str, description: str, model_cls) -> dict:
    """Create an OpenAI tool definition from a Pydantic model."""
    raw_schema = model_cls.model_json_schema()
    schema = flatten_json_schema(raw_schema)
    schema.pop("title", None)
    schema.pop("description", None)
    return {
        "type": "function",
        "function": {
            "name": name,
            "description": description,
            "parameters": schema,
        }
    }


def flatten_json_schema(schema: dict) -> dict:
    """Resolve all $ref pointers in a JSON Schema, producing a self-contained schema.

    Handles self-referencing schemas by stopping at cycle detection.
    """
    defs = schema.pop("$defs", {})
    if not defs:
        return schema

    def resolve(obj: Any, resolving: set | None = None) -> Any:
        if resolving is None:
            resolving = set()
        if isinstance(obj, dict):
            if "$ref" in obj:
                ref_path = obj["$ref"]
                ref_name = ref_path.split("/")[-1]
                if ref_name in resolving:
                    return {"type": "object", "description": f"(recursive: {ref_name})"}
                if ref_name in defs:
                    resolved = copy.deepcopy(defs[ref_name])
                    resolved.pop("title", None)
                    return resolve(resolved, resolving | {ref_name})
                return obj
            return {k: resolve(v, resolving) for k, v in obj.items()}
        elif isinstance(obj, list):
            return [resolve(item, resolving) for item in obj]
        return obj

    return resolve(schema)
