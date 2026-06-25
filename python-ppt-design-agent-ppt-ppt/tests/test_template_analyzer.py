from __future__ import annotations

from pathlib import Path

from ppt_agent.template_analyzer import analyze_template


def test_analyze_template_extracts_style(sample_template_path: Path) -> None:
    style = analyze_template(sample_template_path)

    assert style.layout_spec.slide_count == 1
    assert style.layout_spec.slide_width_emu > 0
    assert style.layout_spec.slide_height_emu > 0
    assert style.layout_spec.layouts == [{"name": "Title Only", "slide_count": 1}]
    assert "TITLE (1)" in style.layout_spec.placeholder_types

    assert "#1F4E79" in style.color_palette.colors
    assert "#ED7D31" in style.color_palette.shape_colors
    assert "#444444" in style.color_palette.text_colors

    assert style.font_spec.most_used_family in {"Aptos", "Aptos Display"}
    assert "Aptos" in style.font_spec.font_families
    assert "Aptos Display" in style.font_spec.font_families
    assert style.font_spec.bold_used is True

    assert style.font_size_spec.sizes == [18.0, 32.0]
    assert style.font_size_spec.min_size == 18.0
    assert style.font_size_spec.max_size == 32.0


def test_analyze_template_raises_for_missing_file(tmp_path: Path) -> None:
    missing = tmp_path / "missing.pptx"

    try:
        analyze_template(missing)
    except FileNotFoundError as exc:
        assert "Template PPT not found" in str(exc)
    else:
        raise AssertionError("Expected FileNotError for missing template")
