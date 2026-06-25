from __future__ import annotations

import json
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches, Pt
from typer.testing import CliRunner

from ppt_agent.cli import app
from ppt_agent.overflow_checker import check_deck_overflow, check_slide_overflow
from ppt_agent.restyler import restyle_deck
from ppt_agent.template_analyzer import analyze_template
from ppt_agent.utils import write_json


def test_check_slide_overflow_detects_off_canvas(tmp_path: Path) -> None:
    path = _deck_with_text_boxes(tmp_path, count=1, off_canvas=True)
    presentation = Presentation(str(path))
    slide = presentation.slides[0]

    warnings = check_slide_overflow(
        slide,
        int(presentation.slide_width),
        int(presentation.slide_height),
    )

    assert "off_canvas" in warnings


def test_check_slide_overflow_detects_too_many_text_boxes(tmp_path: Path) -> None:
    path = _deck_with_text_boxes(tmp_path, count=13)
    presentation = Presentation(str(path))
    slide = presentation.slides[0]

    warnings = check_slide_overflow(
        slide,
        int(presentation.slide_width),
        int(presentation.slide_height),
    )

    assert "too_many_text_boxes" in warnings


def test_check_slide_overflow_detects_too_much_text(tmp_path: Path) -> None:
    path = _deck_with_text_boxes(tmp_path, count=1, text="x" * 601)
    presentation = Presentation(str(path))
    slide = presentation.slides[0]

    warnings = check_slide_overflow(
        slide,
        int(presentation.slide_width),
        int(presentation.slide_height),
    )

    assert "too_much_text" in warnings


def test_restyle_report_contains_overflow_warnings(
    sample_template_path: Path,
    tmp_path: Path,
) -> None:
    input_path = _deck_with_text_boxes(tmp_path, count=1, off_canvas=True)
    style_path = _style_json(sample_template_path, tmp_path)
    output_path = tmp_path / "restyled.pptx"
    report_path = tmp_path / "restyle_report.json"

    restyle_deck(
        str(input_path),
        str(style_path),
        str(output_path),
        str(report_path),
        safe_reflow=False,
    )

    report = json.loads(report_path.read_text(encoding="utf-8"))
    assert "warnings" in report["slides"][0]
    assert "off_canvas" in report["slides"][0]["warnings"]


def test_check_overflow_cli_writes_json(tmp_path: Path) -> None:
    input_path = _deck_with_text_boxes(tmp_path, count=1, off_canvas=True)
    output_path = tmp_path / "overflow_report.json"
    runner = CliRunner()

    result = runner.invoke(
        app,
        ["check-overflow", str(input_path), "--output", str(output_path)],
    )

    assert result.exit_code == 0
    assert output_path.exists()
    report = json.loads(output_path.read_text(encoding="utf-8"))
    assert report["slide_count"] == 1
    assert "off_canvas" in report["slides"][0]["warnings"]


def _deck_with_text_boxes(
    tmp_path: Path,
    count: int,
    text: str = "Box",
    off_canvas: bool = False,
) -> Path:
    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])

    for index in range(count):
        left = Inches(-0.2) if off_canvas and index == 0 else Inches(0.2 + (index % 4) * 1.5)
        top = Inches(0.2 + (index // 4) * 0.6)
        box = slide.shapes.add_textbox(left, top, Inches(1.2), Inches(0.4))
        box.text = text
        run = box.text_frame.paragraphs[0].runs[0]
        run.font.size = Pt(14)

    path = tmp_path / "overflow_case.pptx"
    presentation.save(path)
    return path


def _style_json(sample_template_path: Path, tmp_path: Path) -> Path:
    style = analyze_template(sample_template_path)
    style_path = tmp_path / "template_style.json"
    write_json(style_path, style.to_dict())
    return style_path
