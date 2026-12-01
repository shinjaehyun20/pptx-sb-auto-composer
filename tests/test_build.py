import json
import re
import subprocess
import sys
from collections import Counter
from pathlib import Path

import pytest
from pptx import Presentation
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE

from samples.make_master import make_master


ROOT = Path(__file__).resolve().parents[1]
SAMPLE_PATH = ROOT / "samples" / "spec.sample.json"


def run_build(spec, template, output, *options):
    return subprocess.run(
        [sys.executable, "-m", "sbc", "build", str(spec), "--template", str(template),
         "-o", str(output), *options],
        cwd=ROOT, capture_output=True, text=True, check=False,
    )


@pytest.fixture(scope="module")
def sample():
    return json.loads(SAMPLE_PATH.read_text(encoding="utf-8"))


@pytest.fixture(scope="module")
def master(tmp_path_factory):
    path = tmp_path_factory.mktemp("master") / "master.pptx"
    make_master(path)
    return path


@pytest.fixture(scope="module")
def deck(master, tmp_path_factory):
    path = tmp_path_factory.mktemp("rendered") / "out" / "screen-design.pptx"
    result = run_build(SAMPLE_PATH, master, path, "--with-flow")
    assert result.returncode == 0, result.stderr
    return Presentation(path)


def test_screen_titles_and_tables(deck, sample):
    assert len(deck.slides) == 2 + len(sample["screens"])
    assert deck.slides[0].shapes.title.text == sample["project"]["name"]
    assert deck.slides[1].shapes.title.text == "목차"

    for index, screen in enumerate(sample["screens"], start=2):
        slide = deck.slides[index]
        assert slide.shapes.title.text == f"{screen['id']} · {screen['name']}"
        table, = [shape.table for shape in slide.shapes
                  if shape.has_table and shape.name == "components"]
        assert len(table.rows) == 1 + len(screen["components"])
        for row, component in enumerate(screen["components"], start=1):
            cells = [cell.text for cell in table.rows[row].cells]
            assert any(component["id"] in value for value in cells)
            assert any(component["label"] in value for value in cells)

        table_text = "\n".join(
            cell.text for shape in slide.shapes if shape.has_table for cell in shape.table.iter_cells()
        )
        assert screen["id"] in table_text
        assert screen["description"] in table_text
        for field in screen["fields"]:
            assert field["validation"] in table_text
        for event in screen["events"]:
            assert event["trigger"] in table_text
            assert event["action"] in table_text


def test_all_toc_entries_open_the_displayed_screen(deck, sample):
    toc = deck.slides[1]
    entries = {shape.name: shape for shape in toc.shapes if shape.name.startswith("toc:")}
    assert entries.keys() == {f"toc:{screen['id']}" for screen in sample["screens"]}
    for number, screen in enumerate(sample["screens"], start=3):
        entry = entries[f"toc:{screen['id']}"]
        assert screen["id"] in entry.text
        assert screen["name"] in entry.text
        assert re.search(rf"(?<!\d)0*{number}(?!\d)", entry.text.replace(screen["id"], ""))
        assert entry.click_action.target_slide == deck.slides[number - 1]


def test_flow_arrows_link_to_the_declared_targets(deck, sample):
    id_to_slide = {screen["id"]: deck.slides[index]
                   for index, screen in enumerate(sample["screens"], start=2)}
    for source, slide in id_to_slide.items():
        outgoing = [flow for flow in sample["flows"] if flow["from"] == source]
        arrows = [shape for shape in slide.shapes if shape.name.startswith("flow:")]
        assert Counter(shape.name for shape in arrows) == Counter(
            f"flow:{source}:{flow['to']}" for flow in outgoing
        )
        for flow in outgoing:
            arrow = next(shape for shape in arrows if flow["trigger"] in shape.text
                         and shape.name == f"flow:{source}:{flow['to']}")
            assert arrow.auto_shape_type == MSO_AUTO_SHAPE_TYPE.RIGHT_ARROW
            assert flow["to"] in arrow.text
            assert arrow.click_action.target_slide == id_to_slide[flow["to"]]


def test_default_build_omits_flow_arrows(master, tmp_path):
    output = tmp_path / "plain.pptx"
    result = run_build(SAMPLE_PATH, master, output)
    assert result.returncode == 0, result.stderr
    deck = Presentation(output)
    assert not any(shape.name.startswith("flow:") for slide in deck.slides for shape in slide.shapes)


def test_invalid_input_preserves_existing_output(master, sample, tmp_path):
    invalid = {**sample, "flows": [{"from": "FO-01", "to": "missing", "trigger": "선택"}]}
    spec = tmp_path / "broken.json"
    spec.write_text(json.dumps(invalid, ensure_ascii=False), encoding="utf-8")
    output = tmp_path / "existing.pptx"
    original = master.read_bytes()
    output.write_bytes(original)

    result = run_build(spec, master, output)

    assert result.returncode != 0
    assert "missing" in result.stderr
    assert output.read_bytes() == original


def test_failed_roundtrip_audit_keeps_existing_output(master, tmp_path, monkeypatch):
    from sbc import compiler

    render = compiler.render_toc

    def render_without_first_link(slide, *args):
        render(slide, *args)
        entry = next(s for s in slide.shapes if s.name.startswith("toc:"))
        entry.click_action.target_slide = None

    monkeypatch.setattr(compiler, "render_toc", render_without_first_link)
    output = tmp_path / "existing.pptx"
    output.write_bytes(master.read_bytes())
    with pytest.raises(compiler.BuildError, match="toc-link"):
        compiler.build(SAMPLE_PATH, master, output)
    assert output.read_bytes() == master.read_bytes()
    assert list(tmp_path.iterdir()) == [output]
