from __future__ import annotations

import json
from pathlib import Path

from typer.testing import CliRunner

from ppt_agent.cli import app
from ppt_agent.deck_analyzer import analyze_deck


def test_analyze_deck_returns_slides(sample_deck_path: Path) -> None:
    analysis = analyze_deck(str(sample_deck_path))

    assert "slides" in analysis
    assert len(analysis["slides"]) == 1


def test_analyze_deck_slide_has_slide_index(sample_deck_path: Path) -> None:
    analysis = analyze_deck(str(sample_deck_path))

    assert analysis["slides"][0]["slide_index"] == 1


def test_analyze_deck_identifies_text_box(sample_deck_path: Path) -> None:
    analysis = analyze_deck(str(sample_deck_path))
    element_types = {
        element["type"]
        for element in analysis["slides"][0]["elements"]
    }

    assert "text_box" in element_types
    assert "title" in element_types
    assert "footer" in element_types


def test_analyze_deck_cli_writes_json(
    sample_deck_path: Path,
    tmp_path: Path,
) -> None:
    output = tmp_path / "deck_analysis.json"
    runner = CliRunner()

    result = runner.invoke(
        app,
        ["analyze-deck", str(sample_deck_path), "--output", str(output)],
    )

    assert result.exit_code == 0
    assert output.exists()

    data = json.loads(output.read_text(encoding="utf-8"))
    assert data["slide_count"] == 1
    assert data["slides"][0]["slide_index"] == 1
