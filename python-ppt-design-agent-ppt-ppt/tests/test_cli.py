from __future__ import annotations

import json
from pathlib import Path

from typer.testing import CliRunner

from ppt_agent.cli import app


def test_analyze_template_cli_writes_json(
    sample_template_path: Path,
    tmp_path: Path,
) -> None:
    output = tmp_path / "template_style.json"
    runner = CliRunner()

    result = runner.invoke(
        app,
        ["analyze-template", str(sample_template_path), "--output", str(output)],
    )

    assert result.exit_code == 0
    assert output.exists()

    data = json.loads(output.read_text(encoding="utf-8"))
    assert data["layout_spec"]["slide_count"] == 1
    assert "#ED7D31" in data["color_palette"]["shape_colors"]
    assert "Aptos" in data["font_spec"]["font_families"]
