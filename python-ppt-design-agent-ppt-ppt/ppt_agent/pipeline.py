"""Run the complete PPT Design Agent workflow."""

from __future__ import annotations

from collections import Counter
from pathlib import Path
from typing import Any

from ppt_agent.deck_analyzer import analyze_deck
from ppt_agent.layout_planner import generate_layout_plan
from ppt_agent.overflow_checker import check_deck_overflow
from ppt_agent.restyler import restyle_deck
from ppt_agent.template_analyzer import analyze_template
from ppt_agent.utils import write_json


def run_pipeline(
    template_pptx_path: str,
    input_pptx_path: str,
    output_pptx_path: str,
    workdir: str,
    safe_reflow: bool = True,
    generate_plan: bool = False,
) -> dict[str, Any]:
    """Run template analysis, deck analysis, restyling, and overflow checks."""

    template_path = Path(template_pptx_path)
    input_path = Path(input_pptx_path)
    output_path = Path(output_pptx_path)
    workdir_path = Path(workdir)
    workdir_path.mkdir(parents=True, exist_ok=True)

    template_style_json = workdir_path / "template_style.json"
    deck_analysis_json = workdir_path / "deck_analysis.json"
    restyle_report_json = workdir_path / "restyle_report.json"
    overflow_report_json = workdir_path / "overflow_report.json"
    layout_plan_json = workdir_path / "layout_plan.json"
    final_report_json = workdir_path / "final_report.json"

    template_style = analyze_template(template_path)
    write_json(template_style_json, template_style.to_dict())

    deck_analysis = analyze_deck(str(input_path))
    write_json(deck_analysis_json, deck_analysis)

    restyle_report = restyle_deck(
        input_pptx_path=str(input_path),
        style_json_path=str(template_style_json),
        output_pptx_path=str(output_path),
        report_json_path=str(restyle_report_json),
        safe_reflow=safe_reflow,
    )

    overflow_report = check_deck_overflow(str(output_path))
    write_json(overflow_report_json, overflow_report)

    if generate_plan:
        generate_layout_plan(
            deck_analysis_json_path=str(deck_analysis_json),
            restyle_report_json_path=str(restyle_report_json),
            overflow_report_json_path=str(overflow_report_json),
            output_json_path=str(layout_plan_json),
        )

    warning_summary = _warning_summary(restyle_report, overflow_report)
    final_report = {
        "template_file": str(template_path),
        "input_file": str(input_path),
        "output_file": str(output_path),
        "template_style_json": str(template_style_json),
        "deck_analysis_json": str(deck_analysis_json),
        "restyle_report_json": str(restyle_report_json),
        "overflow_report_json": str(overflow_report_json),
        "slide_count": overflow_report.get("slide_count", deck_analysis.get("slide_count", 0)),
        "total_warnings": sum(warning_summary.values()),
        "warning_summary": dict(sorted(warning_summary.items())),
        "status": "success",
        "safe_reflow": safe_reflow,
        "generate_plan": generate_plan,
    }
    if generate_plan:
        final_report["layout_plan_json"] = str(layout_plan_json)
    write_json(final_report_json, final_report)
    return final_report


def _warning_summary(
    restyle_report: dict[str, Any],
    overflow_report: dict[str, Any],
) -> Counter[str]:
    warnings: Counter[str] = Counter()
    for report in [restyle_report, overflow_report]:
        for slide in report.get("slides", []):
            warnings.update(slide.get("warnings", []))
    return warnings
