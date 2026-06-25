from __future__ import annotations

import json
from pathlib import Path

from typer.testing import CliRunner

from ppt_agent.cli import app
from ppt_agent.layout_planner import generate_layout_plan
from ppt_agent.utils import write_json


def test_generate_layout_plan_writes_json(tmp_path: Path) -> None:
    deck, restyle, overflow = _reports(tmp_path, ["off_canvas"])
    output = tmp_path / "layout_plan.json"

    plan = generate_layout_plan(str(deck), str(restyle), str(overflow), str(output))

    assert output.exists()
    assert plan["slides"][0]["recommended_action"] == "fit_to_safe_area"


def test_too_much_text_suggests_split_slide(tmp_path: Path) -> None:
    plan = _plan_for_warning(tmp_path, "too_much_text")

    slide = plan["slides"][0]
    assert slide["recommended_action"] == "split_slide"
    assert slide["recommended_layout"] == "multi_slide_content"
    assert slide["requires_user_approval"] is True
    assert slide["priority"] == "high"


def test_too_many_text_boxes_suggests_group_into_cards(tmp_path: Path) -> None:
    plan = _plan_for_warning(tmp_path, "too_many_text_boxes")

    assert plan["slides"][0]["recommended_action"] == "group_into_cards"
    assert plan["slides"][0]["recommended_layout"] == "card_grid"


def test_overlap_risk_suggests_reflow_layout(tmp_path: Path) -> None:
    plan = _plan_for_warning(tmp_path, "overlap_risk")

    assert plan["slides"][0]["recommended_action"] == "reflow_layout"
    assert plan["slides"][0]["priority"] == "high"


def test_no_warning_suggests_keep_layout(tmp_path: Path) -> None:
    plan = _plan_for_warning(tmp_path, None)

    slide = plan["slides"][0]
    assert slide["recommended_action"] == "keep_layout"
    assert slide["recommended_layout"] == "current_layout"
    assert slide["priority"] == "none"


def test_plan_layout_cli_writes_json(tmp_path: Path) -> None:
    deck, restyle, overflow = _reports(tmp_path, ["font_size_too_small"])
    output = tmp_path / "layout_plan.json"
    runner = CliRunner()

    result = runner.invoke(
        app,
        [
            "plan-layout",
            "--deck-analysis",
            str(deck),
            "--restyle-report",
            str(restyle),
            "--overflow-report",
            str(overflow),
            "--output",
            str(output),
        ],
    )

    assert result.exit_code == 0
    assert output.exists()
    plan = json.loads(output.read_text(encoding="utf-8"))
    assert plan["slides"][0]["recommended_action"] == "increase_readability"


def _plan_for_warning(tmp_path: Path, warning: str | None) -> dict:
    warnings = [warning] if warning else []
    deck, restyle, overflow = _reports(tmp_path, warnings)
    output = tmp_path / f"layout_plan_{warning or 'none'}.json"
    return generate_layout_plan(str(deck), str(restyle), str(overflow), str(output))


def _reports(tmp_path: Path, warnings: list[str]) -> tuple[Path, Path, Path]:
    deck = tmp_path / "deck_analysis.json"
    restyle = tmp_path / "restyle_report.json"
    overflow = tmp_path / "overflow_report.json"
    write_json(deck, {"slides": [{"slide_index": 1, "issues": []}]})
    write_json(restyle, {"slides": [{"slide_index": 1, "warnings": []}]})
    write_json(overflow, {"slides": [{"slide_index": 1, "warnings": warnings}]})
    return deck, restyle, overflow
