from __future__ import annotations

import json
from pathlib import Path

from pptx import Presentation
from typer.testing import CliRunner

from ppt_agent.cli import app
from ppt_agent.template_analyzer import analyze_template
from ppt_agent.restyler import restyle_deck
from ppt_agent.utils import write_json


def test_restyle_generates_pptx_and_report(
    sample_deck_path: Path,
    sample_template_path: Path,
    tmp_path: Path,
) -> None:
    style_path = _style_json(sample_template_path, tmp_path)
    output_path = tmp_path / "restyled.pptx"
    report_path = tmp_path / "restyle_report.json"

    report = restyle_deck(
        input_pptx_path=str(sample_deck_path),
        style_json_path=str(style_path),
        output_pptx_path=str(output_path),
        report_json_path=str(report_path),
    )

    assert output_path.exists()
    assert report_path.exists()
    assert report["input"] == str(sample_deck_path)


def test_restyle_keeps_slide_count(
    sample_deck_path: Path,
    sample_template_path: Path,
    tmp_path: Path,
) -> None:
    style_path = _style_json(sample_template_path, tmp_path)
    output_path = tmp_path / "restyled.pptx"
    report_path = tmp_path / "restyle_report.json"

    restyle_deck(str(sample_deck_path), str(style_path), str(output_path), str(report_path))

    original = Presentation(str(sample_deck_path))
    restyled = Presentation(str(output_path))
    assert len(restyled.slides) == len(original.slides)


def test_restyle_does_not_drop_text(
    sample_deck_path: Path,
    sample_template_path: Path,
    tmp_path: Path,
) -> None:
    style_path = _style_json(sample_template_path, tmp_path)
    output_path = tmp_path / "restyled.pptx"
    report_path = tmp_path / "restyle_report.json"

    restyle_deck(str(sample_deck_path), str(style_path), str(output_path), str(report_path))

    assert _all_text(output_path) == _all_text(sample_deck_path)


def test_restyle_cli_runs(
    sample_deck_path: Path,
    sample_template_path: Path,
    tmp_path: Path,
) -> None:
    style_path = _style_json(sample_template_path, tmp_path)
    output_path = tmp_path / "restyled.pptx"
    report_path = tmp_path / "restyle_report.json"
    runner = CliRunner()

    result = runner.invoke(
        app,
        [
            "restyle",
            str(sample_deck_path),
            "--style",
            str(style_path),
            "--output",
            str(output_path),
            "--report",
            str(report_path),
        ],
    )

    assert result.exit_code == 0
    assert output_path.exists()
    assert report_path.exists()
    report = json.loads(report_path.read_text(encoding="utf-8"))
    assert report["slides"][0]["slide_index"] == 1


def _style_json(sample_template_path: Path, tmp_path: Path) -> Path:
    style = analyze_template(sample_template_path)
    style_path = tmp_path / "template_style.json"
    write_json(style_path, style.to_dict())
    return style_path


def _all_text(path: Path) -> list[str]:
    presentation = Presentation(str(path))
    texts: list[str] = []
    for slide in presentation.slides:
        for shape in slide.shapes:
            if getattr(shape, "has_text_frame", False):
                texts.append(shape.text)
            if getattr(shape, "has_table", False):
                for row in shape.table.rows:
                    for cell in row.cells:
                        texts.append(cell.text)
    return texts
