"""Compose a single editable screen specification on its template's content area."""

from dataclasses import dataclass
from math import ceil
from unicodedata import combining, east_asian_width

from pptx.enum.dml import MSO_THEME_COLOR
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE
from pptx.util import Emu, Pt

from .wireframe import draw_flows, draw_wireframe, flow_rows


@dataclass
class Section:
    name: str
    caption: str
    proportions: tuple
    rows: list


def _screen_tables(screen):
    components = Section("components", "컴포넌트", (.23, .15, .25, .37), [
        ("ID", "종류", "라벨", "설명"),
        *((c["id"], c["type"], c["label"], c.get("description", "")) for c in screen["components"]),
    ])
    sections = [
        components,
        Section("fields", "필드 및 검증 규칙", (.23, .17, .11, .49), [
            ("필드", "타입", "필수", "검증 규칙"),
            *((f["name"], f["type"], "예" if f["required"] else "아니요", f["validation"])
              for f in screen["fields"]),
        ]),
        Section("events", "이벤트", (.27, .48, .25), [
            ("트리거", "동작", "이동 대상"),
            *((e["trigger"], e["action"], e.get("target", "")) for e in screen["events"]),
        ]),
    ]
    if screen["notes"]:
        sections.append(Section("notes", "참고 사항", (1,), [(n,) for n in screen["notes"]]))
    return sections


def _em_width(word):
    # Reserve a full em for Hangul/CJK; approximate Latin advances without local fonts.
    return sum(1.05 if east_asian_width(c) in "WF" else .66 for c in word if not combining(c))


def _line_count(text, width, size):
    capacity = max(1, (width - 8) / size)
    lines = 0
    for paragraph in text.split("\n"):
        count, used = 1, 0.0
        for word in paragraph.split():
            length = _em_width(word)
            if used and used + .35 + length > capacity:
                count += 1
                used = 0
            used += (.35 if used else 0) + length
            if used > capacity:
                wraps = ceil(used / capacity) - 1
                count += wraps
                used -= wraps * capacity
        lines += count
    return lines


def _row_heights(section, width, size):
    widths = [width * part for part in section.proportions]
    return [
        6 + size * 1.34 * max(_line_count(value, w, size) for value, w in zip(row, widths))
        for row in section.rows
    ]


def _height(section, width, size):
    return size + 7 + sum(_row_heights(section, width, size))


def _caption(slide, name, text, x, y, width, size):
    shape = slide.shapes.add_textbox(Pt(x), Pt(y), Pt(width), Pt(size + 6))
    shape.name = f"heading:{name}"
    frame = shape.text_frame
    frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0
    p = frame.paragraphs[0]
    p.text = text
    p.font.bold = True
    p.font.size = Pt(size + 1)
    p.font.color.theme_color = MSO_THEME_COLOR.ACCENT_1


def _table(slide, section, x, y, width, size):
    heights = _row_heights(section, width, size)
    shape = slide.shapes.add_table(
        len(heights), len(section.proportions), Pt(x), Pt(y), Pt(width), Pt(sum(heights))
    )
    shape.name = section.name
    table = shape.table
    table.first_row = False
    table.horz_banding = False
    for col, fraction in zip(table.columns, section.proportions):
        col.width = Pt(width * fraction)

    for i, (row, height) in enumerate(zip(section.rows, heights)):
        table.rows[i].height = Pt(height)
        for j, text in enumerate(row):
            cell = table.cell(i, j)
            key_cell = section.name == "screen-info" and j % 2 == 0
            header = section.name not in {"screen-info", "notes"} and i == 0
            cell.fill.solid()
            color = cell.fill.fore_color
            color.theme_color = MSO_THEME_COLOR.ACCENT_1
            color.brightness = -.20 if header or key_cell else (.92 if i % 2 == 0 else .97)
            cell.margin_left = cell.margin_right = Pt(3)
            cell.margin_top = cell.margin_bottom = Pt(2)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            frame = cell.text_frame
            frame.word_wrap = True
            frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
            frame.text = text
            for p in frame.paragraphs:
                p.space_before = p.space_after = Pt(0)
                p.line_spacing = Pt(size * 1.24)
                p.font.size = Pt(size)
                p.font.bold = header or key_cell
                p.font.color.theme_color = (
                    MSO_THEME_COLOR.LIGHT_1 if header or key_cell else MSO_THEME_COLOR.DARK_1
                )
    return sum(heights)


def _draw_section(slide, section, x, y, width, size):
    caption = section.caption
    if section.name != "notes" and len(section.rows) == 1:
        caption += " (없음)"
    _caption(slide, section.name, caption, x, y, width, size)
    offset = size + 7
    return offset + _table(slide, section, x, y + offset, width, size)


def _bounds(x, y, width, height):
    return tuple(Pt(v) for v in (x, y, width, height))


def render_screen(slide, screen, bounds, flows, targets, with_flow):
    """Render at 11–9 pt; fail explicitly if the specification exceeds one slide."""
    x, y, width, height = (Emu(v).pt for v in bounds)
    info = Section("screen-info", "", (.08, .13, .06, .06, .07, .60), [
        ("화면 ID", screen["id"], "구분", screen["type"], "설명", screen["description"]),
    ])
    sections = _screen_tables(screen)
    gap = 8
    left = (width - 12) * .48
    right = width - left - 12
    outgoing = flows if with_flow else []
    flow_height = 26 * flow_rows(outgoing, Pt(left)) if outgoing else 0

    # Prefer the full-height diagram. Move the component inventory below it if
    # that gives the data more room, before reducing the typography.
    for size in (11, 10, 9):
        body_top = y + sum(_row_heights(info, width, size)) + gap
        body_height = y + height - body_top
        caption_height = size + 7
        for split in (0, 1):
            stacked = sections[split:]
            stack_height = sum(_height(s, right, size) for s in stacked) + gap * (len(stacked) - 1)
            diagram_height = body_height - caption_height
            if split:
                diagram_height -= gap + _height(sections[0], left, size)
            if outgoing:
                diagram_height -= gap + caption_height + flow_height
            if stack_height <= body_height and diagram_height >= 90 and min(left, right) >= 120:
                break
        else:
            continue
        break
    else:
        raise ValueError(
            f"{screen['id']}: too much content for the screen layout "
            f"({width:.0f} × {height:.0f} pt). Enlarge the template content area "
            "or shorten/split the screen specification."
        )

    _table(slide, info, x, y, width, size)
    _caption(slide, "wireframe", "와이어프레임", x, body_top, left, size)
    cursor = body_top + caption_height
    draw_wireframe(slide, screen, _bounds(x, cursor, left, diagram_height))
    cursor += diagram_height + gap
    if outgoing:
        _caption(slide, "flows", "화면 이동", x, cursor, left, size)
        draw_flows(slide, outgoing, targets, _bounds(x, cursor + caption_height, left, flow_height))
        cursor += caption_height + flow_height + gap
    if split:
        _draw_section(slide, sections[0], x, cursor, left, size)
    cursor = body_top
    for section in stacked:
        cursor += _draw_section(slide, section, x + left + 12, cursor, right, size) + gap
