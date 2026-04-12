"""Plugin registry with entry_points discovery."""
import importlib.metadata

from autodoc.plugins.base import PostProcessorPlugin, TemplatePlugin


class PluginRegistry:
    def __init__(self):
        self._templates: dict[str, TemplatePlugin] = {}
        self._postprocessors: dict[str, PostProcessorPlugin] = {}

    def discover(self):
        """Discover plugins from entry_points."""
        # Templates
        for ep in importlib.metadata.entry_points(group="autodoc.templates"):
            try:
                plugin_cls = ep.load()
                plugin = plugin_cls()
                self.register_template(plugin)
            except Exception:
                pass

        # Post-processors
        for ep in importlib.metadata.entry_points(group="autodoc.postprocessors"):
            try:
                plugin_cls = ep.load()
                plugin = plugin_cls()
                self.register_postprocessor(plugin)
            except Exception:
                pass

    def register_template(self, plugin: TemplatePlugin):
        self._templates[plugin.name] = plugin

    def register_postprocessor(self, plugin: PostProcessorPlugin):
        self._postprocessors[plugin.name] = plugin

    def get_template(self, name: str) -> TemplatePlugin | None:
        return self._templates.get(name)

    def list_templates(self) -> list[TemplatePlugin]:
        return list(self._templates.values())

    def get_postprocessors(self) -> list[PostProcessorPlugin]:
        return list(self._postprocessors.values())
