import pytest
from pptx import Presentation
from pptx.enum.dml import MSO_THEME_COLOR as Theme
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.util import Inches

from sbc.wireframe import draw_flows, draw_wireframe, flow_rows


def test_editable_controls_respect_grid_after_roundtrip(tmp_path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts.get_by_name("Blank"))
    kinds = ["button", "input", "list", "table", "popup", "tabs"]
    components = [
        {"id": kind, "type": kind, "label": f"{kind} 제목", "grid": {
            "col": 1 + index % 3 * 4, "row": 1 + index // 3 * 2, "span": 4, "rowSpan": 2,
        }} for index, kind in enumerate(kinds)
    ]
    components[-1]["grid"].update(span=2, rowSpan=1)
    draw_wireframe(slide, {"id": "FO-1", "components": components},
                   (Inches(1), Inches(1), Inches(6), Inches(4)))
    path = tmp_path / "grid.pptx"
    prs.save(path)
    shapes = {s.name: s for s in Presentation(path).slides[0].shapes}

    assert len([name for name in shapes if name.startswith("grid:")]) == 11
    assert all(shapes[f"wf:{kind}"].text == f"{kind} 제목" for kind in kinds)
    assert all(shapes[f"wf:{kind}"].shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE for kind in kinds)
    assert shapes["wf:button"].auto_shape_type == MSO_SHAPE.ROUNDED_RECTANGLE
    first_step = shapes["wf:input"].left - shapes["wf:button"].left
    second_step = shapes["wf:list"].left - shapes["wf:input"].left
    assert abs(first_step - second_step) <= 1  # positions round down to whole EMUs
    assert shapes["wf:tabs"].width < shapes["wf:list"].width
    assert shapes["wf:tabs"].height < shapes["wf:list"].height
    assert shapes["wf:table"].left == shapes["wf:button"].left
    assert shapes["wf:table"].top > shapes["wf:button"].top + shapes["wf:button"].height
    assert shapes["wf:tabs"].left + shapes["wf:tabs"].width < Inches(7)
    assert shapes["wf:tabs"].top + shapes["wf:tabs"].height < Inches(5)
    assert {"detail:input:baseline", "detail:list:item-0", "detail:table:column-1",
            "detail:popup:title-bar", "detail:tabs:active-tab"} <= shapes.keys()


def test_navigation_arrows_wrap_and_jump_after_roundtrip(tmp_path):
    prs = Presentation()
    layout = prs.slide_layouts.get_by_name("Blank")
    source = prs.slides.add_slide(layout)
    targets = {f"S{i}": prs.slides.add_slide(layout) for i in range(3)}
    flows = [{"from": "FO", "to": target, "trigger": f"이동 {i}"}
             for i, target in enumerate(targets)]
    bounds = (0, 0, Inches(3.5), Inches(1))
    assert flow_rows(flows, bounds[2]) == 2
    draw_flows(source, flows, targets, bounds)
    path = tmp_path / "flows.pptx"
    prs.save(path)
    slides = Presentation(path).slides
    arrows = list(slides[0].shapes)
    assert len(arrows) == 3
    assert arrows[0].top == arrows[1].top < arrows[2].top
    assert arrows[0].left == arrows[2].left < arrows[1].left
    for i, arrow in enumerate(arrows):
        assert arrow.auto_shape_type == MSO_SHAPE.RIGHT_ARROW
        assert arrow.name == f"flow:FO:S{i}"
        assert arrow.text == f"이동 {i} → S{i}"
        assert arrow.text_frame.paragraphs[0].font.color.theme_color == Theme.DARK_1
        assert arrow.click_action.target_slide.slide_id == slides[i + 1].slide_id


def test_empty_screen():
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts.get_by_name("Blank"))
    bounds = (0, 0, Inches(4), Inches(4))
    draw_wireframe(slide, {"id": "EMPTY", "components": []}, bounds)
    assert flow_rows([], bounds[2]) == 0
    draw_flows(slide, [], {}, bounds)
    assert [shape.text for shape in slide.shapes] == ["등록된 컴포넌트 없음"]

def test_integral_float_grid_matches_integer_grid(tmp_path):
    prs = Presentation()
    bounds = (0, 0, Inches(6), Inches(4))
    integer_grid = {"col": 3, "row": 5, "span": 4, "rowSpan": 2}
    for grid in (integer_grid, {key: float(value) for key, value in integer_grid.items()}):
        slide = prs.slides.add_slide(prs.slide_layouts.get_by_name("Blank"))
        component = {"id": "search", "type": "input", "label": "검색어", "grid": grid}
        draw_wireframe(slide, {"id": "FO-1", "components": [component]}, bounds)

    path = tmp_path / "integral.pptx"
    prs.save(path)
    positions = []
    for slide in Presentation(path).slides:
        shape = next(s for s in slide.shapes if s.name == "wf:search")
        positions.append((shape.left, shape.top, shape.width, shape.height))
    assert positions[0] == positions[1]


def test_sparse_rows_report_the_unreadable_component():
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts.get_by_name("Blank"))
    component = {"id": "search", "type": "input", "label": "검색어",
                 "grid": {"col": 1, "row": 100000, "span": 12}}
    with pytest.raises(ValueError, match="FO-1 / search.*6pt.*rowSpan"):
        draw_wireframe(slide, {"id": "FO-1", "components": [component]},
                       (0, 0, Inches(6), Inches(4)))
