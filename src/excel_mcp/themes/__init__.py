"""Themes: colours and font, one JSON file per theme in this folder (new theme = new file)."""
from __future__ import annotations

import json
from importlib import resources


def available() -> list[str]:
    return sorted(f.name[:-5] for f in resources.files(__name__).iterdir() if f.name.endswith(".json"))


def load(name: str) -> dict:
    return json.loads(resources.files(__name__).joinpath(f"{name}.json").read_text(encoding="utf-8"))
