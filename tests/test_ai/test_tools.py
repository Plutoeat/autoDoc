"""Test AI tool definitions."""
import pytest
from autodoc.ai.tools import get_tool_definitions, get_stage_definitions, flatten_json_schema


class TestGetStageDefinitions:
    def test_returns_4_stages(self):
        stages = get_stage_definitions()
        assert isinstance(stages, dict)
        assert len(stages) == 4
        assert set(stages.keys()) == {"setup", "structure", "content", "control"}

    def test_each_stage_is_list(self):
        stages = get_stage_definitions()
        for name, tools in stages.items():
            assert isinstance(tools, list), f"Stage '{name}' should be a list"
            assert len(tools) > 0, f"Stage '{name}' should not be empty"

    def test_all_tools_have_required_fields(self):
        stages = get_stage_definitions()
        for stage_name, tools in stages.items():
            for tool in tools:
                assert tool["type"] == "function", f"Tool in {stage_name} missing type"
                assert "name" in tool["function"], f"Tool in {stage_name} missing name"
                assert "description" in tool["function"], f"Tool in {stage_name} missing description"
                assert "parameters" in tool["function"], f"Tool in {stage_name} missing parameters"

    def test_stage_done_signals_present(self):
        stages = get_stage_definitions()
        setup_names = {t["function"]["name"] for t in stages["setup"]}
        structure_names = {t["function"]["name"] for t in stages["structure"]}
        content_names = {t["function"]["name"] for t in stages["content"]}
        assert "setup_done" in setup_names
        assert "structure_done" in structure_names
        assert "content_done" in content_names

    def test_all_expected_tools_across_stages(self):
        stages = get_stage_definitions()
        all_names = set()
        for tools in stages.values():
            for t in tools:
                all_names.add(t["function"]["name"])
        expected = {
            "set_page", "set_header", "set_footer", "set_cover", "set_toc",
            "add_style", "add_paragraph", "add_heading", "add_table",
            "add_image", "add_formula", "add_list", "add_break", "add_section",
            "add_toc_insert", "report_limitation", "finish",
            # New tools
            "add_footnote", "add_endnote", "add_hyperlink", "add_textbox",
            "add_comment", "set_properties", "set_background",
            # Stage transition signals
            "setup_done", "structure_done", "content_done",
        }
        assert expected.issubset(all_names), f"Missing tools: {expected - all_names}"


class TestGetToolDefinitions:
    def test_returns_list(self):
        tools = get_tool_definitions()
        assert isinstance(tools, list)
        assert len(tools) > 0

    def test_all_tools_have_required_fields(self):
        tools = get_tool_definitions()
        for tool in tools:
            assert tool["type"] == "function"
            assert "name" in tool["function"]
            assert "description" in tool["function"]
            assert "parameters" in tool["function"]

    def test_contains_expected_tools(self):
        tools = get_tool_definitions()
        names = {t["function"]["name"] for t in tools}
        expected = {
            "set_page", "set_header", "set_footer", "set_cover", "set_toc",
            "add_style", "add_paragraph", "add_heading", "add_table",
            "add_image", "add_formula", "add_list", "add_break", "add_section",
            "add_toc_insert", "report_limitation", "finish",
            "add_footnote", "add_endnote", "add_hyperlink", "add_textbox",
            "add_comment", "set_properties", "set_background",
        }
        assert expected.issubset(names)

    def test_report_limitation_has_required_params(self):
        tools = get_tool_definitions()
        lim_tool = next(t for t in tools if t["function"]["name"] == "report_limitation")
        params = lim_tool["function"]["parameters"]
        assert "feature" in params["properties"]
        assert "reason" in params["properties"]
        assert "suggestion" in params["properties"]
        assert set(params["required"]) == {"feature", "reason", "suggestion"}

    def test_schemas_have_no_refs(self):
        """Verify all $ref pointers are resolved (OpenAI requirement)."""
        tools = get_tool_definitions()
        import json
        for tool in tools:
            schema_str = json.dumps(tool["function"]["parameters"])
            assert "$ref" not in schema_str, f"Tool {tool['function']['name']} has unresolved $ref"

    def test_flat_list_matches_staged_count(self):
        """Flat list should contain the same number of tools as all stages combined."""
        flat = get_tool_definitions()
        stages = get_stage_definitions()
        staged_count = sum(len(tools) for tools in stages.values())
        assert len(flat) == staged_count


class TestFlattenJsonSchema:
    def test_no_defs(self):
        schema = {"type": "object", "properties": {"x": {"type": "string"}}}
        assert flatten_json_schema(schema) == schema

    def test_resolves_ref(self):
        schema = {
            "$defs": {"Foo": {"type": "object", "title": "Foo", "properties": {"a": {"type": "integer"}}}},
            "type": "object",
            "properties": {"foo": {"$ref": "#/$defs/Foo"}},
        }
        result = flatten_json_schema(schema)
        assert "$ref" not in str(result)
        assert result["properties"]["foo"]["properties"]["a"]["type"] == "integer"

    def test_nested_refs(self):
        schema = {
            "$defs": {
                "Inner": {"type": "object", "title": "Inner", "properties": {"val": {"type": "string"}}},
                "Outer": {"type": "object", "title": "Outer", "properties": {"inner": {"$ref": "#/$defs/Inner"}}},
            },
            "type": "object",
            "properties": {"outer": {"$ref": "#/$defs/Outer"}},
        }
        result = flatten_json_schema(schema)
        assert "$ref" not in str(result)
