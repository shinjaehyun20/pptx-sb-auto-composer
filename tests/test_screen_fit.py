import pytest
from pptx import Presentation
from pptx.util import Inches

from sbc.screen import render_screen


def screen_with_rows(count):
    return {
        "id": "FO-TEST", "type": "FO", "description": "편집 화면",
        "components": [
            {"id": f"button-{row}", "label": "편집", "type": "button",
             "grid": {"col": 1, "span": 12, "row": row}}
            for row in range(1, count + 1)
        ],
        "fields": [], "events": [{"trigger": str(i), "action": "편집"} for i in range(8)],
        "notes": ["관리자 권한 필요"],
    }


def test_dense_screen_moves_inventory_below_diagram():
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    bounds = tuple(map(Inches, (0.5, 1, 12.2, 6)))
    render_screen(slide, screen_with_rows(8), bounds, [], {}, False)
    shapes = {shape.name: shape for shape in slide.shapes}
    inventory = shapes["components"]
    diagram = shapes["wireframe"]
    assert diagram.left == inventory.left
    assert diagram.top + diagram.height <= inventory.top
    assert len(inventory.table.rows) == 9
    assert inventory.top + inventory.height <= bounds[1] + bounds[3]


def test_screen_exceeding_single_slide_reports_its_id():
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    with pytest.raises(ValueError, match="FO-TEST.*template content area"):
        render_screen(slide, screen_with_rows(100), tuple(map(Inches, (.5, 1, 9, 6))), [], {}, False)
