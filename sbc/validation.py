"""Validate a decoded screen spec before opening the PowerPoint template."""

import json
from dataclasses import dataclass
from functools import lru_cache
from importlib import resources
from pathlib import Path
from typing import Any

from jsonschema import Draft202012Validator


@dataclass(frozen=True)
class Diagnostic:
    level: str
    code: str
    path: str
    message: str

    def __str__(self) -> str:
        return f"{self.level.upper()} [{self.code}] {self.path}: {self.message}"


@lru_cache(maxsize=1)
def _schema_validator() -> Draft202012Validator:
    try:
        directory = resources.files("sbc._schemas")
    except ModuleNotFoundError:
        # In a source checkout setuptools has not mapped docs/ to sbc._schemas.
        directory = Path(__file__).resolve().parents[1] / "docs"
    schema = json.loads(directory.joinpath("spec.schema.json").read_text(encoding="utf-8"))
    return Draft202012Validator(schema)


def _check_components(components: list[dict], path: str) -> list[Diagnostic]:
    issues = []
    first_index = {}
    rectangles = []
    for index, component in enumerate(components):
        item_path = f"{path}[{index}]"
        component_id = component["id"]
        if component_id in first_index:
            original = f"{path}[{first_index[component_id]}].id"
            issues.append(Diagnostic(
                "error", "duplicate-component-id", f"{item_path}.id",
                f"{component_id!r} already appears at {original}.",
            ))
        else:
            first_index[component_id] = index

        grid = component["grid"]
        left, top = grid["col"], grid["row"]
        right = left + grid["span"] - 1
        bottom = top + grid.get("rowSpan", 1) - 1
        if right > 12:
            issues.append(Diagnostic(
                "error", "grid-overflow", f"{item_path}.grid",
                f"Component extends to column {right}. The grid ends at 12.",
            ))

        for other_id, x1, y1, x2, y2 in rectangles:
            if left <= x2 and right >= x1 and top <= y2 and bottom >= y1:
                issues.append(Diagnostic(
                    "warning", "grid-overlap", f"{item_path}.grid",
                    f"{component_id!r} overlaps {other_id!r}.",
                ))
        rectangles.append((component_id, left, top, right, bottom))
    return issues


def validate_spec(spec: Any) -> list[Diagnostic]:
    """Return structural diagnostics, then check IDs, edges and geometry on valid data."""
    issues = [
        Diagnostic("error", f"schema.{error.validator}", error.json_path, error.message)
        for error in _schema_validator().iter_errors(spec)
    ]
    if issues:
        return issues

    screens = spec["screens"]
    first_screen = {}
    references = []
    for index, screen in enumerate(screens):
        path = f"$.screens[{index}]"
        screen_id = screen["id"]
        if screen_id in first_screen:
            original = f"$.screens[{first_screen[screen_id]}].id"
            issues.append(Diagnostic(
                "error", "duplicate-screen-id", f"{path}.id",
                f"{screen_id!r} already appears at {original}.",
            ))
        else:
            first_screen[screen_id] = index
        issues.extend(_check_components(screen["components"], f"{path}.components"))
        for event_index, event in enumerate(screen["events"]):
            if "target" in event:
                references.append((event["target"], f"{path}.events[{event_index}].target"))

    for index, flow in enumerate(spec["flows"]):
        for key in ("from", "to"):
            references.append((flow[key], f"$.flows[{index}].{key}"))
    for screen_id, path in references:
        if screen_id not in first_screen:
            issues.append(Diagnostic("error", "unknown-screen", path, f"No screen has ID {screen_id!r}."))
    return issues
