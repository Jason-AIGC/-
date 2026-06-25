from __future__ import annotations

import json
from pathlib import Path

from pptx import Presentation
from typer.testing import CliRunner

from ppt_agent.cli import app
from ppt_agent.evaluator import evaluate_batch


def test_evaluate_batch_generates_reports(
    sample_template_path: Path,
    sample_deck_path: Path,
    tmp_path: Path,
) -> None:
    input_dir = tmp_path / "batch_inputs"
    output_dir = tmp_path / "batch_eval"
    input_dir.mkdir()
    _copy_pptx(sample_deck_path, input_dir / "deck_one.pptx")
    _make_second_deck(input_dir / "deck_two.pptx")

    report = evaluate_batch(
        template_pptx_path=str(sample_template_path),
        input_dir=str(input_dir),
        output_dir=str(output_dir),
    )

    assert report["total_files"] == 2
    assert len(report["succeeded_files"]) == 2
    assert report["failed_files"] == []
    assert report["total_slides"] == 2
    assert (output_dir / "batch_report.json").exists()
    assert all((Path(item["output_dir"]) / "restyled.pptx").exists() for item in report["files"])
    assert all((Path(item["output_dir"]) / "final_report.json").exists() for item in report["files"])
    assert "warning_summary" in report


def test_batch_report_json_contains_required_fields(
    sample_template_path: Path,
    sample_deck_path: Path,
    tmp_path: Path,
) -> None:
    input_dir = tmp_path / "batch_inputs"
    output_dir = tmp_path / "batch_eval"
    input_dir.mkdir()
    _copy_pptx(sample_deck_path, input_dir / "deck_one.pptx")

    evaluate_batch(str(sample_template_path), str(input_dir), str(output_dir))

    report = json.loads((output_dir / "batch_report.json").read_text(encoding="utf-8"))
    assert set(
        [
            "total_files",
            "succeeded_files",
            "failed_files",
            "total_slides",
            "total_warnings",
            "warning_summary",
            "files",
        ]
    ).issubset(report.keys())


def test_batch_evaluate_cli_writes_batch_report(
    sample_template_path: Path,
    sample_deck_path: Path,
    tmp_path: Path,
) -> None:
    input_dir = tmp_path / "batch_inputs"
    output_dir = tmp_path / "batch_eval"
    input_dir.mkdir()
    _copy_pptx(sample_deck_path, input_dir / "deck_one.pptx")
    runner = CliRunner()

    result = runner.invoke(
        app,
        [
            "batch-evaluate",
            "--template",
            str(sample_template_path),
            "--input-dir",
            str(input_dir),
            "--output-dir",
            str(output_dir),
        ],
    )

    assert result.exit_code == 0
    assert (output_dir / "batch_report.json").exists()


def test_batch_evaluate_generate_plan_writes_each_layout_plan(
    sample_template_path: Path,
    sample_deck_path: Path,
    tmp_path: Path,
) -> None:
    input_dir = tmp_path / "batch_inputs"
    output_dir = tmp_path / "batch_eval"
    input_dir.mkdir()
    _copy_pptx(sample_deck_path, input_dir / "deck_one.pptx")

    report = evaluate_batch(
        template_pptx_path=str(sample_template_path),
        input_dir=str(input_dir),
        output_dir=str(output_dir),
        generate_plan=True,
    )

    first_file = report["files"][0]
    assert (Path(first_file["output_dir"]) / "layout_plan.json").exists()
    assert first_file["layout_plan_json"] == str(Path(first_file["output_dir"]) / "layout_plan.json")
    assert "recommended_action_summary" in report


def _copy_pptx(source: Path, target: Path) -> None:
    target.write_bytes(source.read_bytes())


def _make_second_deck(path: Path) -> None:
    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])
    title = slide.shapes.add_textbox(100000, 100000, 3000000, 500000)
    title.text = "Second Deck"
    body = slide.shapes.add_textbox(100000, 900000, 3000000, 500000)
    body.text = "A short body"
    presentation.save(path)
