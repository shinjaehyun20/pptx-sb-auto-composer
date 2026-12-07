"""Draw editable screen schematics and navigation controls in EMU coordinates."""

from pptx.enum.dml import MSO_THEME_COLOR as Theme
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.util import Pt


def _box(slide, name, kind, bounds, fill, stroke, *, tint=0, line_tint=0):
    shape = slide.shapes.add_shape(kind, *bounds)
    shape.name = name
    shape.fill.solid()
    shape.fill.fore_color.theme_color = fill
    shape.fill.fore_color.brightness = tint
    shape.line.color.theme_color = stroke
    shape.line.color.brightness = line_tint
    shape.line.width = Pt(0.8)
    shape.shadow.inherit = False
    return shape


def _line(slide, name, start, end, tint, weight=0.7):
    line = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, *start, *end)
    line.name = name
    line.line.color.theme_color = Theme.ACCENT_1
    line.line.color.brightness = tint
    line.line.width = Pt(weight)
    line.shadow.inherit = False


def _label(shape, text, *, color=Theme.TEXT_1, align=PP_ALIGN.LEFT,
           anchor=MSO_ANCHOR.MIDDLE, bottom=0, bold=False, size=12):
    """Keep the editable label in the part of the control free of detail lines."""
    frame = shape.text_frame
    frame.text = text
    frame.word_wrap = True
    frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    frame.vertical_anchor = anchor
    frame.margin_left = frame.margin_right = min(Pt(5), shape.width // 16)
    frame.margin_top = min(Pt(2), shape.height // 14)
    frame.margin_bottom = max(frame.margin_top, bottom)
    for paragraph in frame.paragraphs:
        paragraph.alignment = align
        paragraph.font.bold = bold
        paragraph.font.size = Pt(size)
        paragraph.font.color.theme_color = color


def _component(slide, component, bounds):
    x, y, width, height = bounds
    component_id, kind = component["id"], component["type"]
    button = kind == "button"
    shape = _box(
        slide, f"wf:{component_id}",
        MSO_SHAPE.ROUNDED_RECTANGLE if button else MSO_SHAPE.RECTANGLE, bounds,
        Theme.ACCENT_1 if button else Theme.BACKGROUND_1, Theme.ACCENT_1,
        tint=-0.3 if button else 0, line_tint=-0.3 if button else 0.48,
    )

    def mark(name, x1, y1, x2, y2, *, tint=0.45, weight=0.8):
        start = x + int(width * x1), y + int(height * y1)
        end = x + int(width * x2), y + int(height * y2)
        _line(slide, f"detail:{component_id}:{name}", start, end, tint, weight)

    label = component["label"]
    if button:
        shape.adjustments[0] = 0.18
        _label(shape, label, align=PP_ALIGN.CENTER, color=Theme.LIGHT_1, bold=True)
    elif kind == "input":
        _label(shape, label, bottom=height // 5)
        mark("baseline", 0.06, 0.8, 0.94, 0.8)
    elif kind == "list":
        _label(shape, label, bottom=height * 46 // 100, bold=True)
        for index, mark_y in enumerate((0.62, 0.80)):
            mark(f"bullet-{index}", 0.07, mark_y, 0.10, mark_y, tint=0.12, weight=1.3)
            mark(f"item-{index}", 0.15, mark_y, 0.85 - 0.16 * index, mark_y)
    elif kind == "table":
        _label(shape, label, bottom=height // 2, bold=True)
        for index, mark_y in enumerate((0.54, 0.71, 0.88)):
            mark(f"row-{index}", 0.06, mark_y, 0.94, mark_y)
        for index, mark_x in enumerate((0.06, 0.35, 0.65, 0.94)):
            mark(f"column-{index}", mark_x, 0.54, mark_x, 0.88)
    elif kind == "popup":
        _label(shape, label, align=PP_ALIGN.CENTER, bold=True)
        shape.text_frame.margin_top = height // 5
        mark("title-bar", 0, 0.23, 1, 0.23)
        # The close icon stays square across different control aspect ratios.
        radius = min(width // 25, height // 16, Pt(3))
        cx, cy = x + width - 2 * radius, y + height // 9
        _line(slide, f"detail:{component_id}:close-a", (cx-radius, cy-radius),
              (cx+radius, cy+radius), 0.15)
        _line(slide, f"detail:{component_id}:close-b", (cx-radius, cy+radius),
              (cx+radius, cy-radius), 0.15)
    elif kind == "tabs":
        _label(shape, label, align=PP_ALIGN.CENTER, bold=True)
        shape.text_frame.margin_top = height // 3
        mark("tab-bar", 0, 0.29, 1, 0.29)
        mark("active-tab", 0.02, 0.29, 0.32, 0.29, tint=0, weight=2.3)
        mark("divider-1", 0.33, 0.02, 0.33, 0.29)
        mark("divider-2", 0.67, 0.02, 0.67, 0.29)


def draw_wireframe(slide, screen, bounds):
    """Map one-based component coordinates onto a visible twelve-column canvas."""
    x, y, width, height = bounds
    components = screen["components"]
    if width <= 0 or height <= 0:
        raise ValueError("와이어프레임을 배치할 영역이 없습니다.")
    canvas = _box(slide, "wireframe", MSO_SHAPE.RECTANGLE, bounds, Theme.BACKGROUND_1,
                  Theme.ACCENT_1, line_tint=0.66)
    if not components:
        _label(canvas, "등록된 컴포넌트 없음", align=PP_ALIGN.CENTER)
        return

    # At least four rows keep single-row controls from stretching down the page.
    # JSON Schema integers also include 1.0; all coordinates written to OOXML are integers.
    rows = max(4, max(int(c["grid"]["row"]) + int(c["grid"].get("rowSpan", 1)) - 1
                      for c in components))
    padding = min(Pt(5), width // 45, height // 32)
    x, y = x + padding, y + padding
    width, height = width - 2 * padding, height - 2 * padding
    for column in range(1, 12):
        guide_x = x + width * column // 12
        _line(slide, f"grid:{column}", (guide_x, y), (guide_x, y + height), 0.86, 0.4)

    for component in components:
        grid = component["grid"]
        col, row = int(grid["col"]) - 1, int(grid["row"]) - 1
        left, top = x + width * col // 12, y + height * row // rows
        right = x + width * (col + int(grid["span"])) // 12
        bottom = y + height * (row + int(grid.get("rowSpan", 1))) // rows
        inset = min(Pt(2), (right - left) // 10, (bottom - top) // 10)
        control_height = bottom - top - 2 * inset
        if control_height < Pt(6):
            raise ValueError(
                f"{screen['id']} / {component['id']}: 도형 높이가 6pt 미만입니다. "
                "빈 그리드 행을 줄이거나 rowSpan 또는 템플릿 본문 높이를 늘려 주세요."
            )
        rect = left + inset, top + inset, right - left - 2 * inset, control_height
        _component(slide, component, rect)


_FLOW_GAP = Pt(4)


def _flow_columns(count, width):
    return min(count, max(1, (width + _FLOW_GAP) // (Pt(110) + _FLOW_GAP)))


def flow_rows(flows, width):
    """Number of rows the caller should reserve (26 points per row)."""
    if not flows:
        return 0
    columns = _flow_columns(len(flows), width)
    return (len(flows) + columns - 1) // columns


def draw_flows(slide, flows, targets, bounds):
    """Place clickable arrows in spec order; each jumps to its exact screen slide."""
    if not flows:
        return
    x, y, width, height = bounds
    columns = _flow_columns(len(flows), width)
    rows = flow_rows(flows, width)
    gap = min(_FLOW_GAP, height // (rows * 5), width // (columns * 5))
    cell_width = (width - gap * (columns - 1)) // columns
    cell_height = min(Pt(26), (height - gap * (rows - 1)) // rows)
    if cell_width <= 0 or cell_height <= 0:
        raise ValueError("이동 화살표를 배치할 영역이 부족합니다.")
    for index, flow in enumerate(flows):
        row, col = divmod(index, columns)
        rect = (x + col * (cell_width + gap), y + row * (cell_height + gap),
                cell_width, cell_height)
        arrow = _box(slide, f"flow:{flow['from']}:{flow['to']}", MSO_SHAPE.RIGHT_ARROW,
                     rect, Theme.ACCENT_1, Theme.ACCENT_1, tint=0.84, line_tint=0.34)
        arrow.adjustments[0] = 0.82
        arrow.adjustments[1] = 0.32
        _label(arrow, f"{flow['trigger']} → {flow['to']}", size=10,
               align=PP_ALIGN.CENTER, color=Theme.DARK_1)
        arrow.click_action.target_slide = targets[flow["to"]]
