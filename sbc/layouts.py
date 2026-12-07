"""Map specification roles to native PowerPoint layouts and placeholder geometry."""

import re

from pptx.enum.dml import MSO_THEME_COLOR
from pptx.enum.shapes import PP_PLACEHOLDER as PH
from pptx.util import Pt


_TITLE = {PH.TITLE, PH.CENTER_TITLE, PH.VERTICAL_TITLE}
_CONTENT = {PH.OBJECT, PH.BODY, PH.TABLE, PH.VERTICAL_BODY, PH.VERTICAL_OBJECT}
_ROLE_NAMES = {
    "cover": ("SBC Cover",),
    "toc": ("SBC TOC",),
    "FO": ("SBC FO", "SBC Screen"),
    "BO": ("SBC BO", "SBC Screen"),
}


def _key(name):
    return re.sub(r"[\s_\-]+", "", name.casefold())


def _placeholders(container, types):
    return [p for p in container.placeholders if p.placeholder_format.type in types]


def choose_layout(prs, role, requested=""):
    """Prefer an explicit name, a role name, then the best native placeholder set."""
    if role not in _ROLE_NAMES:
        raise ValueError(f"Unknown layout role {role!r}")
    layouts = [layout for master in prs.slide_masters for layout in master.slide_layouts]
    if not layouts:
        raise ValueError("The template has no slide layouts")
    for name in (requested, *_ROLE_NAMES[role]):
        if name and (key := _key(name)):
            for layout in layouts:
                if _key(layout.name) == key:
                    return layout

    def suitability(layout):
        title = bool(_placeholders(layout, _TITLE))
        if role == "cover":
            subtitle = bool(_placeholders(layout, {PH.SUBTITLE}))
            return (title and subtitle, title, subtitle)
        content = _placeholders(layout, _CONTENT)
        area = max(((p.width or 0) * (p.height or 0) for p in content), default=0)
        return (title and area > 0, area > 0, title, area)

    return max(layouts, key=suitability)


def _fallback_text(slide, name, rect, text, size):
    shape = slide.shapes.add_textbox(*rect)
    shape.name = name
    shape.text = text
    shape.text_frame.word_wrap = True
    for paragraph in shape.text_frame.paragraphs:
        paragraph.font.size = Pt(size)
        paragraph.font.color.theme_color = MSO_THEME_COLOR.TEXT_1
    return shape


def set_title(slide, text, prs):
    """Populate a native title, retaining its layout's typography and alignment."""
    titles = _placeholders(slide, _TITLE)
    if titles:
        titles[0].text = text
        return titles[0]
    width, height = prs.slide_width, prs.slide_height
    rect = (width // 25, height // 30, width * 23 // 25, height // 10)
    return _fallback_text(slide, "SBC Title", rect, text, 26)


def _bounds(shape):
    return shape.left, shape.top, shape.width, shape.height


def _avoid_title(rect, title_rect, gap):
    """Largest remaining rectangle above/below/beside a potentially off-centre title."""
    x, y, width, height = rect
    tx, ty, tw, th = title_rect
    right, bottom = x + width, y + height
    if tx + tw + gap <= x or tx - gap >= right or ty + th + gap <= y or ty - gap >= bottom:
        return rect
    remaining = [
        (x, y, width, ty - gap - y),
        (x, ty + th + gap, width, bottom - ty - th - gap),
        (x, y, tx - gap - x, height),
        (tx + tw + gap, y, right - tx - tw - gap, height),
    ]
    return max(
        (r for r in remaining if r[2] > 0 and r[3] > 0),
        key=lambda r: r[2] * r[3], default=None,
    )


def content_bounds(slide, prs):
    """Find the largest usable content placeholder, or a title-safe inset rectangle."""
    width, height = prs.slide_width, prs.slide_height
    title = next(iter(_placeholders(slide, _TITLE)), None)
    if title is None:
        title = next((s for s in slide.shapes if s.name == "SBC Title"), None)
    title_rect = _bounds(title) if title is not None else None
    placeholders = _placeholders(slide, _CONTENT)
    candidates = []
    for shape in placeholders:
        rect = _bounds(shape)
        if None in rect:
            continue
        x, y, w, h = rect
        x0, y0 = max(0, x), max(0, y)
        rect = (x0, y0, min(width, x + w) - x0, min(height, y + h) - y0)
        if rect[2] > 0 and rect[3] > 0:
            if title_rect and None not in title_rect:
                rect = _avoid_title(rect, title_rect, height // 100)
            if rect:
                candidates.append(rect)
    if candidates:
        return max(candidates, key=lambda r: r[2] * r[3])
    rect = (width // 25, height // 25, width * 23 // 25, height * 23 // 25)
    if title_rect and None not in title_rect:
        rect = _avoid_title(rect, title_rect, height // 40)
    if rect is None:
        raise ValueError("The title fills this slide; provide a layout with room for content")
    return rect


def set_cover_subtitle(slide, text, prs):
    subtitles = _placeholders(slide, {PH.SUBTITLE})
    if subtitles:
        subtitles[0].text = text
        return subtitles[0]
    x, y, width, height = content_bounds(slide, prs)
    return _fallback_text(slide, "SBC Subtitle", (x, y, width, height), text, 18)


def clear_empty_placeholders(slide):
    """Remove unused slide placeholders to clear edit-mode prompts underneath drawings."""
    for shape in list(slide.placeholders):
        if shape.placeholder_format.type in _CONTENT | _TITLE | {PH.SUBTITLE}:
            if shape.has_text_frame and not shape.text:
                shape.element.getparent().remove(shape.element)
