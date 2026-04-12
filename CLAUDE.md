# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

autoDoc is a YAML-driven Word document generation framework. It supports two modes:
- **Mode 1**: YAML config → .docx (generate template documents or full documents)
- **Mode 2**: .docx template (Jinja2 tags) + context data → rendered .docx

Tech stack: python-docx + lxml (OOXML XML manipulation) + docxtpl (Jinja2) + latex2mathml + click CLI.

## Commands

```bash
# Install dependencies
uv sync

# CLI usage
uv run autodoc generate config.yaml -o output.docx    # Mode 1: YAML → docx
uv run autodoc render template.docx context.yaml -o out.docx  # Mode 2: template → docx
uv run autodoc validate config.yaml                    # Validate YAML schema
uv run autodoc init myconfig --type 论文               # Scaffold config from template
uv run autodoc --help                                  # Show all commands

# Run tests
uv run pytest
uv run pytest tests/test_units/                        # Run specific test directory

# python -m support
uv run python -m autodoc --help
```

## Architecture

```
CLI (click)  →  DocumentEngine  →  Pipeline  →  Builders  →  .docx
                     ↑                              ↓
               Schema (Pydantic)              XML layer (lxml)
                     ↑
                YAML config
```

### Package structure (`src/autodoc/`)

- **`cli/`** — Click commands: generate, render, validate, init
- **`schema/`** — Pydantic v2 models for YAML validation (`models.py`), loader (`loader.py`), validators, defaults
- **`units/`** — Unit conversions: Chinese font sizes (小四→12pt), alignment, spacing, underline, color, cm/pt/emu
- **`core/`** — `DocumentEngine` (orchestrator), `BuildContext` (shared state), `AutoDocDocument` (python-docx wrapper), `Pipeline`
- **`builders/`** — 19 stateless builders + `ContentDispatcher` that routes content blocks by type. Includes footnote_builder, hyperlink_builder, textbox_builder, comment_builder, background_builder
- **`xml/`** — Direct OOXML manipulation via lxml for features beyond python-docx: floating images (DrawingML), OMML formulas, borders, numbering, field codes, captions, watermarks, footnotes (footnote_xml), bookmarks (bookmark_xml), hyperlinks (hyperlink_xml), textboxes (textbox_xml), comments (comment_xml), page backgrounds (background_xml)
- **`template/`** — Jinja2 engine (docxtpl wrapper), filters, context loading, template inheritance
- **`plugins/`** — Plugin system: ABC base classes, entry_points discovery, built-in templates (论文, report), watermark post-processor
- **`resources/`** — MML2OMML.xsl (XSLT for formula conversion)

### Key design patterns

- **Builders are stateless**: they receive `BuildContext` + Pydantic config model, call python-docx API or xml/ layer
- **XML layer is independent**: pure lxml element construction, testable without python-docx
- **Discriminated unions**: Content blocks use Pydantic discriminated union on `type` field
- **Chinese + English**: All unit converters accept both Chinese (居中, 小四) and English (center, 12) names
- **East Asian fonts**: Handled via direct XML manipulation `qn('w:eastAsia')` on rPr elements

### Build pipeline order

styles → page setup → background → properties → cover → header/footer → content blocks (with captions, footnotes, hyperlinks, textboxes, comments) → footnote finalization → TOC

### AI multi-stage pipeline

The AI feature uses a 4-stage pipeline (setup → structure → content → control) with stage transition signals (setup_done, structure_done, content_done). Full Pydantic JSON Schemas are preserved for each tool (no simplification). See `src/autodoc/ai/tools.py`.

## Plugin system

- Built-in templates register via `[project.entry-points."autodoc.templates"]` in pyproject.toml
- Third-party plugins use the same entry_points mechanism
- `PluginRegistry.discover()` loads all registered plugins
