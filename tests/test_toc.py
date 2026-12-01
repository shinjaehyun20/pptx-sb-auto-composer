import json
import subprocess
import sys
from pathlib import Path

import pytest
from pptx import Presentation

from sbc.toc import validate_toc


@pytest.fixture(scope="module")
def paginated_deck(tmp_path_factory):
    directory = tmp_path_factory.mktemp("contents")
    template = Presentation()
    example = template.slides.add_slide(template.slide_layouts[0])
    example.shapes.title.text = "템플릿 사용 예시"
    master_path = directory / "example-master.pptx"
    template.save(master_path)

    screens = [
        {"id": f"FO-{index:02}", "name": f"상품 {index}", "type": "FO",
         "layout": "", "description": "상품 상세", "components": [],
         "fields": [], "events": [], "notes": []}
        for index in range(1, 19)
    ]
    spec = {"project": {"name": "화면 목록"}, "screens": screens, "flows": []}
    spec_path = directory / "spec.json"
    spec_path.write_text(json.dumps(spec, ensure_ascii=False), encoding="utf-8")
    output = directory / "screens.pptx"
    compiled = subprocess.run(
        [sys.executable, "-m", "sbc", "build", str(spec_path),
         "--template", str(master_path), "-o", str(output)],
        cwd=Path(__file__).resolve().parents[1], capture_output=True, text=True,
    )
    assert compiled.returncode == 0, compiled.stderr
    return output, screens


def test_paginated_contents_match_saved_slide_order(paginated_deck):
    output, screens = paginated_deck
    deck = Presentation(output)
    slides = list(deck.slides)
    assert slides[0].shapes.title.text == "화면 목록"
    assert all(slide.shapes.title.text != "템플릿 사용 예시" for slide in slides)
    toc_count = len(slides) - len(screens) - 1
    assert toc_count >= 2
    entries = []
    for toc_slide in slides[1:1 + toc_count]:
        rows = [shape for shape in toc_slide.shapes if shape.name.startswith("toc:")]
        assert rows
        entries.extend(rows)

    assert len(entries) == len(screens)
    for number, (entry, screen) in enumerate(zip(entries, screens), start=toc_count + 2):
        assert entry.text.split("\t") == [screen["id"], screen["name"], str(number)]
        target = entry.click_action.target_slide
        assert target == slides[number - 1]
        assert target.shapes.title.text == f"{screen['id']} · {screen['name']}"
    assert validate_toc(deck, screens, toc_count) == []


@pytest.mark.parametrize(("damage", "code"), [
    ("missing-link", "toc-link"),
    ("wrong-target", "toc-link"),
    ("missing-row", "toc-link"),
    ("wrong-number", "toc-number"),
])
def test_damaged_toc_reports_affected_screen(paginated_deck, damage, code):
    output, screens = paginated_deck
    deck = Presentation(output)
    toc_count = len(deck.slides) - len(screens) - 1
    screen_id = screens[-1]["id"]
    entry = next(s for s in deck.slides[toc_count].shapes if s.name == f"toc:{screen_id}")
    if damage == "missing-link":
        entry.click_action.target_slide = None
    elif damage == "wrong-target":
        entry.click_action.target_slide = deck.slides[0]
    elif damage == "missing-row":
        entry.element.getparent().remove(entry.element)
    else:
        entry.text_frame.paragraphs[0].runs[-1].text = "\t1"

    diagnostics = validate_toc(deck, screens, toc_count)
    assert [(issue.level, issue.code, issue.path) for issue in diagnostics] == [
        ("error", code, f"목차[{screen_id}]"),
    ]
