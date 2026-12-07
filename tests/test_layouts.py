from types import SimpleNamespace

from pptx import Presentation
from pptx.util import Inches

from samples.make_master import make_master
from sbc.layouts import (
    choose_layout,
    clear_empty_placeholders,
    content_bounds,
    set_cover_subtitle,
    set_title,
)


def test_named_layout_priority_across_masters():
    first, second = Presentation(), Presentation()
    generic, front, explicit = (
        first.slide_layouts[1], second.slide_layouts[1], second.slide_layouts[2]
    )
    generic.name = "SBC Screen"
    front.name = "SBC-FO"
    explicit.name = "주문 상세"
    masters = SimpleNamespace(slide_masters=[first.slide_master, second.slide_master])

    assert choose_layout(masters, "FO", " 주문_상세 ") is explicit
    assert choose_layout(masters, "FO", "missing") is front
    assert choose_layout(masters, "BO", "") is generic


def test_localized_template_falls_back_by_placeholder_role():
    prs = Presentation()
    for i, layout in enumerate(prs.slide_layouts):
        layout.name = f"디자인 {i}"
    assert choose_layout(prs, "cover") is prs.slide_layouts[0]
    for role in ("toc", "FO", "BO"):
        assert choose_layout(prs, role, "missing") is prs.slide_layouts[1]


def test_sample_template_native_geometry_and_placeholders(tmp_path):
    path = tmp_path / "master.pptx"
    make_master(path)
    prs = Presentation(path)
    assert not prs.slides
    assert prs.slide_width * 9 == prs.slide_height * 16
    cover = prs.slides.add_slide(choose_layout(prs, "cover"))
    assert set_title(cover, "프로젝트", prs).is_placeholder
    assert set_cover_subtitle(cover, "화면설계서", prs).is_placeholder
    for role in ("toc", "FO", "BO"):
        slide = prs.slides.add_slide(choose_layout(prs, role))
        assert set_title(slide, "제목", prs).is_placeholder
        assert content_bounds(slide, prs) == tuple(map(Inches, (0.58, 1.12, 12.17, 6.02)))
        clear_empty_placeholders(slide)
        assert len(slide.placeholders) == 1
        assert slide.shapes.title.text == "제목"


def test_custom_blank_layout_text_boxes_and_canvas_do_not_overlap():
    prs = Presentation()
    layout = choose_layout(prs, "BO", "Blank")
    slide = prs.slides.add_slide(layout)
    title = set_title(slide, "데이터", prs)
    x, y, w, h = content_bounds(slide, prs)
    subtitle = set_cover_subtitle(slide, "설명", prs)
    assert not title.is_placeholder and title.name == "SBC Title"
    assert subtitle.name == "SBC Subtitle"
    assert subtitle.top >= title.top + title.height
    assert 0 <= x < x + w <= prs.slide_width
    assert title.top + title.height <= y < y + h <= prs.slide_height
