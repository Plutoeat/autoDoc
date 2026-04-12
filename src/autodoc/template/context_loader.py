"""Load context data from YAML or JSON files."""
import json
from pathlib import Path

import yaml


def load_context(path: str | Path) -> dict:
    path = Path(path)
    suffix = path.suffix.lower()
    with open(path, encoding="utf-8") as f:
        if suffix in (".yaml", ".yml"):
            return yaml.safe_load(f) or {}
        elif suffix == ".json":
            return json.load(f)
        else:
            raise ValueError(f"Unsupported context file format: {suffix}")


def merge_contexts(*contexts: dict) -> dict:
    result = {}
    for ctx in contexts:
        result.update(ctx)
    return result
