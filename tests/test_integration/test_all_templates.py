"""End-to-end tests for built-in template plugins and example YAML configs."""
import pytest
from pathlib import Path
from docx import Document

from autodoc.core.engine import DocumentEngine
from autodoc.schema.loader import load_config, load_config_from_string
from autodoc.plugins.builtin.paper_template import PaperTemplatePlugin
from autodoc.plugins.builtin.report_template import ReportTemplatePlugin


# ── Built-in template plugins ────────────────────────────────────────

TEMPLATE_PLUGINS = [
    PaperTemplatePlugin(),
    ReportTemplatePlugin(),
]


@pytest.mark.parametrize(
    "plugin",
    TEMPLATE_PLUGINS,
    ids=[p.name for p in TEMPLATE_PLUGINS],
)
def test_plugin_generation(plugin, tmp_path):
    """Generate a document from each built-in template plugin and verify."""
    config = load_config_from_string(plugin.default_config_yaml())
    output_path = tmp_path / f"{plugin.name}_output.docx"

    engine = DocumentEngine()
    engine.generate_from_config(config, str(output_path))

    assert output_path.exists()
    assert output_path.stat().st_size > 0
    doc = Document(str(output_path))
    assert len(doc.paragraphs) > 0


@pytest.mark.parametrize(
    "plugin",
    TEMPLATE_PLUGINS,
    ids=[p.name for p in TEMPLATE_PLUGINS],
)
def test_plugin_yaml_is_valid(plugin):
    """Each plugin produces parseable YAML with content."""
    config = load_config_from_string(plugin.default_config_yaml())
    assert config.document is not None
    assert len(config.document.content) > 0
    assert len(config.document.styles) > 0


# ── Example YAML config files ────────────────────────────────────────

TEMPLATES_DIR = Path(__file__).parent.parent.parent / "templates"

TEMPLATE_CONFIGS = [
    "paper_config.yaml",
    "email_config.yaml",
    "official_config.yaml",
    "invitation_config.yaml",
    "notice_config.yaml",
    "contract_config.yaml",
    "legal_config.yaml",
    "proposal_config.yaml",
    "resume_config.yaml",
]


@pytest.mark.parametrize("config_name", TEMPLATE_CONFIGS)
def test_template_schema_valid(config_name):
    """Each template YAML parses against the Pydantic schema."""
    config_path = TEMPLATES_DIR / config_name
    if not config_path.exists():
        pytest.skip(f"Not found: {config_path}")
    config = load_config(str(config_path))
    assert config.document is not None
    assert len(config.document.content) > 0


@pytest.mark.parametrize("config_name", TEMPLATE_CONFIGS)
def test_template_generation(config_name, tmp_path):
    """Each template YAML generates a valid .docx file."""
    config_path = TEMPLATES_DIR / config_name
    if not config_path.exists():
        pytest.skip(f"Not found: {config_path}")

    output_path = tmp_path / "output.docx"
    engine = DocumentEngine()
    engine.generate(str(config_path), str(output_path))

    assert output_path.exists(), f"No output for {config_name}"
    assert output_path.stat().st_size > 0, f"Empty output for {config_name}"

    doc = Document(str(output_path))
    assert len(doc.paragraphs) > 0, f"No paragraphs for {config_name}"


@pytest.mark.parametrize("config_name", TEMPLATE_CONFIGS)
def test_template_has_styles(config_name):
    """Each template defines at least one style."""
    config_path = TEMPLATES_DIR / config_name
    if not config_path.exists():
        pytest.skip(f"Not found: {config_path}")
    config = load_config(str(config_path))
    assert len(config.document.styles) > 0
