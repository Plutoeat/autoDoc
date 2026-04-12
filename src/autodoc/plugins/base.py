"""Plugin base classes."""
from abc import ABC, abstractmethod
from typing import Any


class TemplatePlugin(ABC):
    """Defines a document template (e.g., paper, report)."""

    @property
    @abstractmethod
    def name(self) -> str: ...

    @property
    @abstractmethod
    def description(self) -> str: ...

    @abstractmethod
    def default_config_yaml(self) -> str:
        """Return the default YAML configuration for this template."""
        ...


class PostProcessorPlugin(ABC):
    """Runs after document generation."""

    @property
    @abstractmethod
    def name(self) -> str: ...

    @abstractmethod
    def process(self, file_path: str, **kwargs) -> str:
        """Process the generated file. Returns the output file path."""
        ...
