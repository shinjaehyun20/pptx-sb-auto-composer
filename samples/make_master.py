"""Create an editable widescreen slide master using python-pptx's bundled theme."""

import argparse
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER as PH
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls
from pptx.util import Inches


def _position(shape, x, y, width, height):
    shape.left, shape.top, shape.width, shape.height = map(Inches, (x, y, width, height))


def _typography(placeholder, size, color, *, bold=False):
    # python-pptx has no setter for a layout placeholder's inherited paragraph style.
    tx_body = placeholder.element.txBody
    old_style = tx_body.xpath("a:lstStyle")[0]
    style = parse_xml(
        f'<a:lstStyle {nsdecls("a")}><a:lvl1pPr algn="l" marL="0" indent="0">'
        f'<a:buNone/><a:defRPr sz="{size * 100}" b="{int(bold)}">'
        f'<a:solidFill><a:schemeClr val="{color}"/></a:solidFill>'
        '</a:defRPr></a:lvl1pPr></a:lstStyle>'
    )
    tx_body.replace(old_style, style)


def make_master(path):
    prs = Presentation()
    prs.slide_width = Inches(40 / 3)
    prs.slide_height = Inches(7.5)
    # Reuse native layouts so the template retains the master, theme and placeholder links.
    layouts = list(prs.slide_layouts)
    selected = {0: "SBC Cover", 1: "SBC TOC", 3: "SBC FO", 4: "SBC BO"}
    for i, layout in enumerate(layouts):
        if i not in selected:
            prs.slide_layouts.remove(layout)
            continue
        layout.name = selected[i]
        title = next(p for p in layout.placeholders if p.placeholder_format.type in {PH.TITLE, PH.CENTER_TITLE})
        body_type = PH.SUBTITLE if i == 0 else PH.OBJECT
        body = next(p for p in layout.placeholders if p.placeholder_format.type == body_type)
        for ph in list(layout.placeholders):
            if ph.shape_id not in (title.shape_id, body.shape_id):
                ph.element.getparent().remove(ph.element)
        if i == 0:
            _position(title, 0.85, 2.05, 11.63, 1.2)
            _position(body, 0.85, 3.45, 11.63, 1.7)
            _typography(title, 40, "tx1", bold=True)
            _typography(body, 20, "accent1")
        else:
            _position(title, 0.58, 0.25, 12.17, 0.7)
            _position(body, 0.58, 1.12, 12.17, 6.02)
            _typography(title, 28, "tx1", bold=True)
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(path)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("path", nargs="?", default="master.pptx", help="destination PPTX")
    make_master(parser.parse_args().path)
