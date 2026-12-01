"""Build a complete deck in memory, check its serialized links, then publish it."""

import json
from collections import defaultdict
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import BadZipFile

from lxml.etree import XMLSyntaxError
from pptx import Presentation
from pptx.exc import PackageNotFoundError
from pptx.oxml.ns import qn
from pptx.parts.slide import SlidePart

from .layouts import (choose_layout, clear_empty_placeholders, content_bounds,
                      set_cover_subtitle, set_title)
from .screen import render_screen
from .toc import page_capacity, render_toc, validate_toc
from .validation import validate_spec


class BuildError(ValueError):
    """A diagnostic intended for the spec or template author."""


def _check(diagnostics):
    if any(issue.level == "error" for issue in diagnostics):
        raise BuildError("\n".join(map(str, diagnostics)))


def _open_master(template_path):
    try:
        prs = Presentation(template_path)
        if not len(prs.slide_masters):
            raise ValueError("프레젠테이션에 슬라이드 마스터가 없습니다.")
        # python-pptx has no public slide removal API. Keep masters, layouts,
        # themes and dimensions, discarding any example slides and their lists.
        for item in prs.element.xpath("./p:custShowLst | .//*[local-name()='sectionLst']"):
            item.getparent().remove(item)
        example_parts = {slide.part for slide in prs.slides}
        # Several shapes or text runs can share one relationship to an example.
        # Remove their click/hover actions before releasing that relationship.
        for master in prs.slide_masters:
            for owner in (master, *master.slide_layouts):
                example_rels = {
                    rid for rid, rel in owner.part.rels.items()
                    if not rel.is_external and rel.target_part in example_parts
                }
                if not example_rels:
                    continue
                removed = set()
                for link in owner.element.xpath(".//a:hlinkClick | .//a:hlinkHover | .//a:hlinkMouseOver"):
                    rid = link.get(qn("r:id"))
                    if rid in example_rels:
                        link.getparent().remove(link)
                        removed.add(rid)
                for rid in removed.difference(owner.element.xpath(".//@r:*")):
                    owner.part.drop_rel(rid)
        slide_ids = prs.slides._sldIdLst
        removed = set()
        for slide_id in list(slide_ids):
            slide_ids.remove(slide_id)
            removed.add(slide_id.rId)
        for rid in removed.difference(prs.element.xpath(".//@r:*")):
            prs.part.drop_rel(rid)
        if any(isinstance(part, SlidePart) for part in prs.part.package.iter_parts()):
            raise ValueError("지원되지 않는 템플릿 참조가 예시 슬라이드를 가리킵니다.")
        return prs
    except (BadZipFile, PackageNotFoundError, XMLSyntaxError, KeyError, ValueError) as exc:
        raise BuildError(f"템플릿을 읽을 수 없습니다 ({template_path}): {exc}") from exc


def _compose(prs, spec, with_flow):
    project = spec["project"]
    screens = spec["screens"]
    prs.core_properties.title = project["name"]
    cover = prs.slides.add_slide(choose_layout(prs, "cover"))
    set_title(cover, project["name"], prs)
    subtitle = "\n".join(filter(None, ("화면설계서", project.get("version"), project.get("description"))))
    set_cover_subtitle(cover, subtitle, prs)
    clear_empty_placeholders(cover)

    toc_layout = choose_layout(prs, "toc")
    first_toc = prs.slides.add_slide(toc_layout)
    set_title(first_toc, "목차", prs)
    capacity = page_capacity(content_bounds(first_toc, prs))
    pages = [screens[i:i + capacity] for i in range(0, len(screens), capacity)]
    toc_slides = [first_toc]
    for i in range(1, len(pages)):
        slide = prs.slides.add_slide(toc_layout)
        set_title(slide, f"목차 ({i + 1}/{len(pages)})", prs)
        toc_slides.append(slide)

    targets = {}
    for screen in screens:
        layout = choose_layout(prs, screen["type"], screen["layout"])
        slide = prs.slides.add_slide(layout)
        set_title(slide, f"{screen['id']} · {screen['name']}", prs)
        targets[screen["id"]] = slide

    first_number = len(toc_slides) + 2
    for slide, page in zip(toc_slides, pages):
        render_toc(slide, page, first_number, targets, content_bounds(slide, prs))
        clear_empty_placeholders(slide)
        first_number += len(page)

    outgoing = defaultdict(list)
    for flow in spec["flows"]:
        outgoing[flow["from"]].append(flow)
    for screen in screens:
        slide = targets[screen["id"]]
        render_screen(slide, screen, content_bounds(slide, prs), outgoing[screen["id"]], targets, with_flow)
        clear_empty_placeholders(slide)
    return len(pages)


def build(spec_path, template_path, output_path, with_flow=False):
    """Compile local files. Return warnings, raising ValueError on invalid input."""
    spec_path, template_path, output_path = map(Path, (spec_path, template_path, output_path))
    if any(output_path.resolve() == path.resolve() or
           (output_path.exists() and path.exists() and output_path.samefile(path))
           for path in (spec_path, template_path)):
        raise BuildError("출력 경로가 입력 스펙 또는 마스터 템플릿과 같습니다.")
    try:
        spec = json.loads(spec_path.read_text(encoding="utf-8-sig"))
    except (UnicodeDecodeError, json.JSONDecodeError) as exc:
        raise BuildError(f"{spec_path}: {exc}") from exc
    diagnostics = validate_spec(spec)
    _check(diagnostics)
    prs = _open_master(template_path)
    toc_count = _compose(prs, spec, with_flow)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(prefix=".sbc-", dir=output_path.parent) as tmp:
        rendered = Path(tmp) / "rendered.pptx"
        prs.save(rendered)
        _check(validate_toc(Presentation(rendered), spec["screens"], toc_count))
        rendered.replace(output_path)
    return diagnostics
