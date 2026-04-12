"""Lifecycle hook dispatcher."""
from autodoc.core.context import BuildContext


class HookDispatcher:
    def __init__(self):
        self._hooks: dict[str, list[callable]] = {}

    def register(self, event: str, callback: callable):
        self._hooks.setdefault(event, []).append(callback)

    def dispatch(self, event: str, context: BuildContext):
        for callback in self._hooks.get(event, []):
            callback(context)
