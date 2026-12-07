from pathlib import Path
from zipfile import ZipFile

import pytest
from pptx import Presentation
from pptx.enum.action import PP_ACTION

from sbc.compiler import BuildError, build


SAMPLE = Path(__file__).resolve().parents[1] / "samples" / "spec.sample.json"


def test_master_and_layout_links_to_examples_are_removed(tmp_path):
    template = Presentation()
    example = template.slides.add_slide(template.slide_layouts[0])
    for owner in (template.slide_master, template.slide_layouts[1]):
        first, second, external = list(owner.placeholders)[:3]
        first.click_action.target_slide = second.click_action.target_slide = example
        external.click_action.hyperlink.address = "https://example.org/design-guide"
    master = tmp_path / "master.pptx"
    template.save(master)

    output = tmp_path / "compiled.pptx"
    build(SAMPLE, master, output)

    with ZipFile(output) as package:
        assert len(package.namelist()) == len(set(package.namelist()))
    compiled = Presentation(output)
    for owner in (compiled.slide_master, compiled.slide_layouts[1]):
        first, second, external = list(owner.placeholders)[:3]
        assert first.click_action.action == second.click_action.action == PP_ACTION.NONE
        assert external.click_action.hyperlink.address == "https://example.org/design-guide"


def test_unsupported_template_reference_to_old_slide_is_reported(tmp_path):
    template = Presentation()
    example = template.slides.add_slide(template.slide_layouts[0])
    template.slide_master.part.relate_to(example.part, "urn:example:custom-slide-reference")
    master = tmp_path / "master.pptx"
    template.save(master)
    output = tmp_path / "compiled.pptx"

    with pytest.raises(BuildError, match="지원되지 않는 템플릿 참조"):
        build(SAMPLE, master, output)
    assert not output.exists()
