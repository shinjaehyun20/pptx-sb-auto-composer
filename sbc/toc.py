"""Editable, paginated contents with native PowerPoint slide-jump actions."""

from math import floor
from unicodedata import east_asian_width

from pptx.enum.action import PP_ACTION
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Pt

from .validation import Diagnostic


def page_capacity(bounds):
    _, _, width, height = bounds
    if width < Pt(270) or height < Pt(68):
        raise ValueError("목차 본문 영역이 너무 작습니다. 템플릿의 콘텐츠 자리 표시자를 넓혀 주세요.")
    return max(1, floor((height - Pt(30)) / Pt(35)))


def _text_width(text):
    return sum(1 if east_asian_width(c) in "WF" else 0.61 for c in text)


def _row(slide, bounds, name, values, header=False):
    x, y, width, height = bounds
    box = slide.shapes.add_textbox(x, y, width, height)
    box.name = name
    box.fill.solid()
    box.fill.fore_color.theme_color = MSO_THEME_COLOR.ACCENT_1 if header else MSO_THEME_COLOR.BACKGROUND_1
    box.fill.fore_color.brightness = -0.20 if header else -0.045
    frame = box.text_frame
    frame.margin_left = frame.margin_right = Pt(10)
    frame.margin_top = frame.margin_bottom = 0
    frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    frame.auto_size = MSO_AUTO_SIZE.NONE
    frame.word_wrap = False
    para = frame.paragraphs[0]
    usable = width - frame.margin_left - frame.margin_right
    # DrawingML tab stops keep all three values together in one clickable shape.
    tabs = OxmlElement("a:tabLst")
    for position, alignment in ((int(usable * 0.26), "l"), (usable, "r")):
        tab = OxmlElement("a:tab")
        tab.set("pos", str(position))
        tab.set("algn", alignment)
        tabs.append(tab)
    para._p.get_or_add_pPr().append(tabs)
    for index, (value, share) in enumerate(zip(values, (0.24, 0.57, 0.14))):
        if any(c in value for c in "\n\r\t"):
            raise ValueError(f"{name} 제목 또는 ID에는 줄바꿈과 탭을 사용할 수 없습니다.")
        point_size = min(12 if header else 16, usable / Pt(1) * share / max(1, _text_width(value)))
        if point_size < 9:
            raise ValueError(f"{name}의 목차 문구가 너무 깁니다. 화면 ID·이름을 줄이거나 목차 영역을 넓혀 주세요.")
        run = para.add_run()
        run.text = ("\t" if index else "") + value
        run.font.size = Pt(point_size)
        run.font.bold = header or index == 0
        run.font.color.theme_color = (
            MSO_THEME_COLOR.LIGHT_1 if header else
            MSO_THEME_COLOR.ACCENT_1 if index == 0 else MSO_THEME_COLOR.TEXT_1
        )
    return box


def render_toc(slide, entries, first_number, targets, bounds):
    x, y, width, height = bounds
    header_height = Pt(26)
    gap = Pt(3)
    _row(slide, (x, y, width, header_height), "toc-header", ("화면 ID", "화면명", "슬라이드"), True)
    step = min(Pt(48), (height - header_height - gap) // len(entries))
    for offset, screen in enumerate(entries):
        screen_id = screen["id"]
        top = y + header_height + gap + step * offset
        row = _row(slide, (x, top, width, step - gap), f"toc:{screen_id}",
                   (screen_id, screen["name"], str(first_number + offset)))
        row.click_action.target_slide = targets[screen_id]


def validate_toc(prs, screens, toc_count):
    """Check the saved, physical slide sequence against the visible numbers and actions."""
    diagnostics = []
    expected = {s["id"]: i for i, s in enumerate(screens, start=toc_count + 2)}
    seen = set()
    if len(prs.slides) != 1 + toc_count + len(expected):
        diagnostics.append(Diagnostic("error", "slide-count", "$.screens", "생성된 슬라이드 수 불일치"))
    for slide in list(prs.slides)[1:1 + toc_count]:
        for shape in slide.shapes:
            if not shape.name.startswith("toc:"):
                continue
            screen_id = shape.name[4:]
            number = expected.get(screen_id)
            path = f"목차[{screen_id}]"
            if number is None or screen_id in seen:
                diagnostics.append(Diagnostic("error", "toc-entry", path, "알 수 없거나 중복된 항목"))
                continue
            seen.add(screen_id)
            try:
                link = shape.click_action
                correct = (number <= len(prs.slides) and link.action == PP_ACTION.NAMED_SLIDE
                           and link.target_slide == prs.slides[number - 1])
            except (KeyError, ValueError, AttributeError, IndexError):
                correct = False
            if not correct:
                diagnostics.append(Diagnostic("error", "toc-link", path, f"{number}번 슬라이드 내부 링크 누락 또는 불일치"))
            if not shape.has_text_frame or shape.text.rsplit("\t", 1)[-1] != str(number):
                diagnostics.append(Diagnostic("error", "toc-number", path, f"표시 번호가 {number}와 다릅니다"))
    for screen_id in sorted(expected.keys() - seen):
        diagnostics.append(Diagnostic("error", "toc-link", f"목차[{screen_id}]", "목차 항목 또는 링크 누락"))
    return diagnostics
