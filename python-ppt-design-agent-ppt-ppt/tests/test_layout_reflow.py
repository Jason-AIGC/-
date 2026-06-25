from __future__ import annotations

import json
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

from ppt_agent.restyler import restyle_deck
from ppt_agent.utils import write_json


def test_long_body_reflow_stays_inside_slide_right_boundary(tmp_path: Path) -> None:
    input_path = _long_body_deck(tmp_path)
    style_path = _layout_style_json(tmp_path)
    output_path = tmp_path / "restyled.pptx"
    report_path = tmp_path / "report.json"

    restyle_deck(str(input_path), str(style_path), str(output_path), str(report_path))

    presentation = Presentation(str(output_path))
    slide = presentation.slides[0]
    body = _shape_with_text(slide, "Long body")
    assert int(body.left) + int(body.width) <= int(presentation.slide_width) - Inches(0.5)


def test_body_text_box_enables_word_wrap(tmp_path: Path) -> None:
    input_path = _long_body_deck(tmp_path)
    style_path = _layout_style_json(tmp_path)
    output_path = tmp_path / "restyled.pptx"
    report_path = tmp_path / "report.json"

    restyle_deck(str(input_path), str(style_path), str(output_path), str(report_path))

    presentation = Presentation(str(output_path))
    body = _shape_with_text(presentation.slides[0], "Long body")
    assert body.text_frame.word_wrap is True


def test_title_stays_in_title_area(tmp_path: Path) -> None:
    input_path = _long_body_deck(tmp_path)
    style_path = _layout_style_json(tmp_path)
    output_path = tmp_path / "restyled.pptx"
    report_path = tmp_path / "report.json"

    restyle_deck(str(input_path), str(style_path), str(output_path), str(report_path))

    presentation = Presentation(str(output_path))
    title = _shape_with_text(presentation.slides[0], "Quarterly Update")
    assert int(title.left) == int(Inches(0.4))
    assert int(title.top) == int(Inches(0.25))
    assert int(title.width) == int(Inches(8.4))
    assert int(title.height) == int(Inches(0.7))


def test_restyle_report_contains_reflow_actions(tmp_path: Path) -> None:
    input_path = _long_body_deck(tmp_path)
    style_path = _layout_style_json(tmp_path)
    output_path = tmp_path / "restyled.pptx"
    report_path = tmp_path / "report.json"

    restyle_deck(str(input_path), str(style_path), str(output_path), str(report_path))

    report = json.loads(report_path.read_text(encoding="utf-8"))
    assert report["slides"][0]["reflow"]["actions"]
    assert any(
        action["action"] == "moved_to_content_area"
        for action in report["slides"][0]["reflow"]["actions"]
    )


def test_unresolved_reflow_overlap_goes_to_warnings(tmp_path: Path) -> None:
    input_path = _long_body_deck(tmp_path, blocking_shape=True)
    style_path = _layout_style_json(tmp_path)
    output_path = tmp_path / "restyled.pptx"
    report_path = tmp_path / "report.json"

    restyle_deck(str(input_path), str(style_path), str(output_path), str(report_path))

    report = json.loads(report_path.read_text(encoding="utf-8"))
    assert "reflow_overlap_unresolved" in report["slides"][0]["warnings"]


def _long_body_deck(tmp_path: Path, blocking_shape: bool = False) -> Path:
    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])

    title = slide.shapes.add_textbox(Inches(0.2), Inches(0.1), Inches(9), Inches(0.5))
    title.text = "Quarterly Update"
    title_run = title.text_frame.paragraphs[0].runs[0]
    title_run.font.size = Pt(34)

    body = slide.shapes.add_textbox(Inches(6.2), Inches(1.6), Inches(5), Inches(0.8))
    body.text = "Long body " + ("text " * 140)
    body_run = body.text_frame.paragraphs[0].runs[0]
    body_run.font.size = Pt(14)

    shape_left = Inches(0.7 if blocking_shape else 6.6)
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        shape_left,
        Inches(1.4),
        Inches(2.0),
        Inches(1.2),
    )
    shape.fill.solid()

    path = tmp_path / "long_body.pptx"
    presentation.save(path)
    return path


def _layout_style_json(tmp_path: Path) -> Path:
    style = {
        "layout": {
            "slide_width": 10,
            "slide_height": 7.5,
            "margin_right": 0.5,
            "title_x": 0.4,
            "title_y": 0.25,
            "title_width": 8.4,
            "title_height": 0.7,
            "content_x": 0.6,
            "content_y": 1.25,
            "content_width": 4.8,
            "content_height": 5.6,
        },
        "font_spec": {
            "font_families": ["Aptos", "Aptos Display"],
            "most_used_family": "Aptos Display",
        },
        "font_size_spec": {
            "sizes": [14.0, 32.0],
            "max_size": 32.0,
        },
        "color_palette": {
            "text_colors": ["#1F4E79", "#444444"],
            "most_used": ["#1F4E79", "#444444"],
        },
    }
    path = tmp_path / "style.json"
    write_json(path, style)
    return path


def _shape_with_text(slide, text_prefix: str):
    for shape in slide.shapes:
        if getattr(shape, "has_text_frame", False) and shape.text.startswith(text_prefix):
            return shape
    raise AssertionError(f"Shape starting with {text_prefix!r} not found")
