"""Ordered execution of build phases."""
from __future__ import annotations
from abc import ABC, abstractmethod
from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from autodoc.core.context import BuildContext


class BuildPhase(ABC):
    """A single phase in the document build pipeline."""

    @property
    @abstractmethod
    def name(self) -> str: ...

    @abstractmethod
    def execute(self, context: BuildContext) -> None: ...


class Pipeline:
    """Ordered sequence of build phases."""

    def __init__(self):
        self._phases: list[BuildPhase] = []

    def add_phase(self, phase: BuildPhase):
        self._phases.append(phase)
        return self

    def execute(self, context: BuildContext):
        for phase in self._phases:
            phase.execute(context)
