"""Build context: shared mutable state during document generation."""
from __future__ import annotations
from dataclasses import dataclass, field
from typing import Any, TYPE_CHECKING

if TYPE_CHECKING:
    from autodoc.core.document import AutoDocDocument
    from autodoc.schema.models import DocumentConfig


@dataclass
class NumberingTracker:
    """Tracks list numbering state."""
    _next_abstract_num_id: int = 0
    _next_num_id: int = 1
    _style_to_num_id: dict[str, int] = field(default_factory=dict)

    def next_abstract_num_id(self) -> int:
        id_ = self._next_abstract_num_id
        self._next_abstract_num_id += 1
        return id_

    def next_num_id(self) -> int:
        id_ = self._next_num_id
        self._next_num_id += 1
        return id_

    def register_style(self, style_name: str, num_id: int):
        self._style_to_num_id[style_name] = num_id

    def get_num_id(self, style_name: str) -> int | None:
        return self._style_to_num_id.get(style_name)


@dataclass
class BuildContext:
    """Shared mutable state passed through the build pipeline."""
    document: AutoDocDocument
    config: DocumentConfig
    numbering_tracker: NumberingTracker = field(default_factory=NumberingTracker)
    style_registry: dict[str, Any] = field(default_factory=dict)
    image_cache: dict[str, str] = field(default_factory=dict)
    plugin_data: dict[str, Any] = field(default_factory=dict)
    _current_section_index: int = 0

    @property
    def current_section(self):
        return self.document.sections[self._current_section_index]

    def advance_section(self):
        self._current_section_index += 1
