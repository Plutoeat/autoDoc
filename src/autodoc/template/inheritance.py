"""Template inheritance: base + child YAML resolution."""
from copy import deepcopy
from pathlib import Path

import yaml


def resolve_inheritance(child_path: str | Path) -> dict:
    """Resolve template inheritance by merging base and child configs.

    The child YAML can have a top-level 'extends' key pointing to a base template.
    """
    child_path = Path(child_path)
    with open(child_path, encoding="utf-8") as f:
        child = yaml.safe_load(f)

    if "extends" not in child:
        return child

    base_path = child_path.parent / child["extends"]
    base = resolve_inheritance(base_path)  # Recursive for multi-level inheritance

    merged = deep_merge(base, child)
    merged.pop("extends", None)
    return merged


def deep_merge(base: dict, override: dict) -> dict:
    result = deepcopy(base)
    for key, value in override.items():
        if key in result and isinstance(result[key], dict) and isinstance(value, dict):
            result[key] = deep_merge(result[key], value)
        else:
            result[key] = deepcopy(value)
    return result
