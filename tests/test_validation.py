from copy import deepcopy

import pytest

from sbc.validation import validate_spec


@pytest.fixture
def spec():
    return {
        "project": {"name": "검증용"},
        "screens": [{
            "id": "FO-01", "name": "검색", "type": "FO", "description": "상품 검색",
            "layout": "", "fields": [], "events": [], "notes": [],
            "components": [{
                "id": "search", "type": "input", "label": "검색어",
                "grid": {"col": 1, "row": 1, "span": 6, "rowSpan": 2},
            }],
        }],
        "flows": [],
    }


@pytest.mark.parametrize("invalid", [None, [], {"project": "Example"}])
def test_invalid_root(invalid):
    issues = validate_spec(invalid)
    assert issues
    assert all(issue.level == "error" for issue in issues)


def test_schema_reports_missing_and_misspelled_keys(spec):
    screen = spec["screens"][0]
    screen["event"] = screen.pop("events")
    screen["type"] = "SHOP"
    issues = validate_spec(spec)
    assert {(issue.code, issue.path) for issue in issues} == {
        ("schema.required", "$.screens[0]"),
        ("schema.additionalProperties", "$.screens[0]"),
        ("schema.enum", "$.screens[0].type"),
    }
    assert "events" in next(i.message for i in issues if i.code == "schema.required")


def test_duplicate_ids_and_dangling_references(spec):
    screen = spec["screens"][0]
    spec["screens"].append(dict(screen, components=[]))
    screen["components"].append(deepcopy(screen["components"][0]))
    screen["events"] = [{"trigger": "click", "action": "open", "target": "missing"}]
    spec["flows"] = [{"from": "gone", "to": "missing", "trigger": "next"}]
    errors = [(issue.code, issue.path) for issue in validate_spec(spec) if issue.level == "error"]
    assert sorted(errors) == sorted([
        ("duplicate-screen-id", "$.screens[1].id"),
        ("duplicate-component-id", "$.screens[0].components[1].id"),
        ("unknown-screen", "$.screens[0].events[0].target"),
        ("unknown-screen", "$.flows[0].from"),
        ("unknown-screen", "$.flows[0].to"),
    ])


def test_grid_bounds_and_multiline_overlap(spec):
    components = spec["screens"][0]["components"]
    second = dict(components[0], id="confirm", grid={"col": 6, "row": 2, "span": 8})
    components.append(second)
    issues = validate_spec(spec)
    assert {(issue.level, issue.code) for issue in issues} == {
        ("error", "grid-overflow"), ("warning", "grid-overlap"),
    }
    second["grid"].update(col=7, span=6)
    assert validate_spec(spec) == []


def test_forward_reference_and_screen_local_component_ids(spec):
    screen = spec["screens"][0]
    spec["screens"].append(dict(screen, id="BO-01", type="BO"))
    screen["events"] = [{"trigger": "click", "action": "open", "target": "BO-01"}]
    spec["flows"] = [{"from": "FO-01", "to": "BO-01", "trigger": "submit"}]
    assert validate_spec(spec) == []
