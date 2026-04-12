"""OpenAI-compatible AI client with multi-stage function calling pipeline.

Splits tools into 4 stages (setup → structure → content → control) so
each API call stays within model context limits while every tool retains
its full JSON Schema.
"""
from __future__ import annotations
import json
from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from autodoc.ai.config import AIConfig

from autodoc.ai.tools import get_stage_definitions
from autodoc.ai.config_builder import ConfigBuilder
from autodoc.ai.prompts import build_system_prompt


# Stage transition signals
_STAGE_DONE_TOOLS = {"setup_done", "structure_done", "content_done"}

# Stage order
_STAGE_ORDER = ["setup", "structure", "content", "control"]

# Stage-specific system prompt suffixes
_STAGE_INSTRUCTIONS = {
    "setup": (
        "\n\n## 当前阶段：页面与样式设置\n"
        "请依次完成：\n"
        "1. set_page 设置页面\n"
        "2. add_style 定义所有需要的样式（可多次调用）\n"
        "3. set_properties 设置文档属性（可选）\n"
        "4. set_background 设置背景/水印（可选）\n"
        "5. set_toc 设置目录（可选）\n"
        "完成后调用 setup_done 进入下一阶段。"
    ),
    "structure": (
        "\n\n## 当前阶段：文档结构设置\n"
        "请根据需要完成：\n"
        "1. set_header 设置页眉（可选）\n"
        "2. set_footer 设置页脚（可选）\n"
        "3. set_cover 设置封面（可选）\n"
        "完成后调用 structure_done 进入内容生成阶段。\n"
        "如果不需要封面/页眉/页脚，直接调用 structure_done。"
    ),
    "content": (
        "\n\n## 当前阶段：内容生成\n"
        "按文档结构顺序添加内容块：\n"
        "add_heading（标题）、add_paragraph（段落）、add_table（表格）、"
        "add_list（列表）、add_image（图片）、add_formula（公式）、"
        "add_footnote（脚注）、add_hyperlink（超链接）、add_textbox（文本框）、"
        "add_comment（批注）、add_break（换行换页）、add_section（分节）、"
        "add_toc_insert（目录位置）。\n"
        "完成后调用 content_done。"
    ),
    "control": (
        "\n\n## 当前阶段：最终检查\n"
        "检查用户的所有需求是否已实现。\n"
        "- 对于无法实现的需求，调用 report_limitation 如实报告。\n"
        "- 确认无遗漏后，调用 finish 完成。"
    ),
}


class AIClient:
    """Wraps an OpenAI-compatible API with multi-stage function calling."""

    def __init__(self, config: "AIConfig"):
        try:
            from openai import OpenAI
        except ImportError:
            raise ImportError(
                "openai package is required for AI features. "
                "Install it with: uv add openai  or  uv sync --extra ai"
            )
        self._client = OpenAI(
            base_url=config.base_url,
            api_key=config.api_key,
            timeout=config.timeout,
        )
        self._model = config.model
        self._temperature = config.temperature
        self._max_tokens = config.max_tokens

    def generate(self, description: str, existing_yaml: str | None = None) -> GenerationResult:
        """Generate or modify a document config via multi-stage function calling.

        Each stage sends only its relevant tools, keeping context within limits.
        All tool schemas remain complete — no fields are removed.
        """
        base_system = build_system_prompt()
        stage_defs = get_stage_definitions()
        builder = ConfigBuilder()

        if existing_yaml:
            builder.load_existing(existing_yaml)

        user_msg = description
        if existing_yaml:
            user_msg = f"当前已有配置如下：\n```yaml\n{existing_yaml}\n```\n\n请根据以下要求修改：\n{description}"

        for stage_name in _STAGE_ORDER:
            tools = stage_defs[stage_name]
            system = base_system + _STAGE_INSTRUCTIONS[stage_name]

            messages = [
                {"role": "system", "content": system},
                {"role": "user", "content": user_msg},
            ]

            # If builder already has state, summarize for context
            summary = builder.get_summary()
            if summary and stage_name != "setup":
                messages.append({
                    "role": "assistant",
                    "content": f"前面阶段已完成的配置：{summary}",
                })

            # Function calling loop within this stage (max 15 iterations)
            stage_finished = False
            for _ in range(15):
                response = self._client.chat.completions.create(
                    model=self._model,
                    messages=messages,
                    tools=tools,
                    tool_choice="auto",
                    temperature=self._temperature,
                    max_tokens=self._max_tokens,
                )
                msg = response.choices[0].message

                if not msg.tool_calls:
                    break

                messages.append(msg)
                for tc in msg.tool_calls:
                    try:
                        args = json.loads(tc.function.arguments) if tc.function.arguments else {}
                    except json.JSONDecodeError:
                        args = {}

                    tool_name = tc.function.name

                    if tool_name in _STAGE_DONE_TOOLS:
                        messages.append({
                            "role": "tool",
                            "tool_call_id": tc.id,
                            "content": "OK: stage complete",
                        })
                        stage_finished = True
                    elif tool_name == "finish":
                        messages.append({
                            "role": "tool",
                            "tool_call_id": tc.id,
                            "content": "OK: finished",
                        })
                        return GenerationResult(
                            yaml_str=builder.to_yaml(),
                            limitations=builder.get_limitations(),
                            summary=builder.get_summary(),
                        )
                    else:
                        result = builder.execute_tool(tool_name, args)
                        messages.append({
                            "role": "tool",
                            "tool_call_id": tc.id,
                            "content": result,
                        })

                if stage_finished:
                    break

        return GenerationResult(
            yaml_str=builder.to_yaml(),
            limitations=builder.get_limitations(),
            summary=builder.get_summary(),
        )


class GenerationResult:
    """Result of an AI generation run."""

    def __init__(self, yaml_str: str, limitations: list, summary: str):
        self.yaml_str = yaml_str
        self.limitations = limitations
        self.summary = summary

    def has_limitations(self) -> bool:
        return len(self.limitations) > 0

    def format_report(self) -> str:
        """Format a human-readable report."""
        lines = []
        lines.append("✅ 已完成配置：")
        lines.append(f"   {self.summary}")

        if self.limitations:
            lines.append("")
            lines.append(f"⚠️  未能实现的需求（{len(self.limitations)} 项）：")
            for i, lim in enumerate(self.limitations, 1):
                lines.append(f"   {i}. {lim.feature}")
                lines.append(f"      原因：{lim.reason}")
                lines.append(f"      建议：{lim.suggestion}")

        return "\n".join(lines)
