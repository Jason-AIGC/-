from __future__ import annotations

import json
from pathlib import Path

from ppt_agent.pipeline import run_pipeline


def test_run_pipeline_generates_all_outputs(
    sample_template_path: Path,
    sample_deck_path: Path,
    tmp_path: Path,
) -> None:
    output_pptx = tmp_path / "restyled.pptx"
    workdir = tmp_path / "pipeline"

    final_report = run_pipeline(
        template_pptx_path=str(sample_template_path),
        input_pptx_path=str(sample_deck_path),
        output_pptx_path=str(output_pptx),
        workdir=str(workdir),
    )

    assert output_pptx.exists()
    assert (workdir / "template_style.json").exists()
    assert (workdir / "deck_analysis.json").exists()
    assert (workdir / "restyle_report.json").exists()
    assert (workdir / "overflow_report.json").exists()
    assert (workdir / "final_report.json").exists()
    assert final_report["status"] == "success"
    assert "warning_summary" in final_report


def test_final_report_json_contains_status_and_warning_summary(
    sample_template_path: Path,
    sample_deck_path: Path,
    tmp_path: Path,
) -> None:
    output_pptx = tmp_path / "restyled.pptx"
    workdir = tmp_path / "pipeline"

    run_pipeline(
        template_pptx_path=str(sample_template_path),
        input_pptx_path=str(sample_deck_path),
        output_pptx_path=str(output_pptx),
        workdir=str(workdir),
    )

    final_report = json.loads(
        (workdir / "final_report.json").read_text(encoding="utf-8")
    )
    assert final_report["status"] == "success"
    assert isinstance(final_report["warning_summary"], dict)
    assert final_report["slide_count"] == 1


def test_run_pipeline_generate_plan_writes_layout_plan(
    sample_template_path: Path,
    sample_deck_path: Path,
    tmp_path: Path,
) -> None:
    output_pptx = tmp_path / "restyled.pptx"
    workdir = tmp_path / "pipeline"

    final_report = run_pipeline(
        template_pptx_path=str(sample_template_path),
        input_pptx_path=str(sample_deck_path),
        output_pptx_path=str(output_pptx),
        workdir=str(workdir),
        generate_plan=True,
    )

    assert (workdir / "layout_plan.json").exists()
    assert final_report["layout_plan_json"] == str(workdir / "layout_plan.json")
