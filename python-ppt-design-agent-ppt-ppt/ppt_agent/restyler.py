"""Apply extracted template style rules to a PPT deck."""

from __future__ import annotations

import json
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Pt

from ppt_agent.deck_analyzer import _element_type, _font_info, _shape_text
from ppt_agent.layout_reflow import apply_safe_reflow
from ppt_agent.overflow_checker import check_slide_overflow
from ppt_agent.utils import ensure_parent_dir, write_json


EMU_PER_INCH = 914400


@dataclass(frozen=True)
class RestyleStyle:
    title_font: str | None
    body_font: str | None
    title_color: str | None
    body_color: str | None
    slide_title_size: float
    section_title_size: float
    body_size: float
    caption_size: float
    table_body_size: float
    title_x: int | None
    title_y: int | None
    title_width: int | None
    title_height: int | None
    used_default_title_layout: bool


def restyle_deck(
    input_pptx_path: str,
    style_json_path: str,
    output_pptx_path: str,
    report_json_path: str,
    safe_reflow: bool = True,
) -> dict[str, Any]:
    """Restyle a PPTX deck using a template style JSON file."""

    input_path = Path(input_pptx_path)
    style_path = Path(style_json_path)
    output_path = Path(output_pptx_path)
    report_path = Path(report_json_path)

    if not input_path.exists():
        raise FileNotFoundError(f"Input PPT not found: {input_path}")
    if not style_path.exists():
        raise FileNotFoundError(f"Style JSON not found: {style_path}")

    style_data = json.loads(style_path.read_text(encoding="utf-8"))
    presentation = Presentation(str(input_path))
    restyle_style = _resolve_style(style_data, presentation)
    report = _initial_report(input_path, output_path, style_path)

    for slide_index, slide in enumerate(presentation.slides, start=1):
        slide_report = {
            "slide_index": slide_index,
            "elements": [],
            "warnings": [],
        }

        title_count = 0
        for element_index, shape in enumerate(slide.shapes, start=1):
            element_report = _restyle_shape(
                shape=shape,
                element_index=element_index,
                slide_height=int(presentation.slide_height),
                style=restyle_style,
            )
            if element_report["type"] == "title":
                title_count += 1
                if restyle_style.used_default_title_layout:
                    slide_report["warnings"].append("title_layout_defaults_used")
            slide_report["elements"].append(element_report)

        if title_count == 0:
            slide_report["warnings"].append("title_not_found")
        if safe_reflow:
            reflow_report = apply_safe_reflow(slide, style_data)
            slide_report["reflow"] = reflow_report
            slide_report["warnings"] = _merge_warnings(
                slide_report["warnings"],
                reflow_report["warnings"],
            )
        else:
            slide_report["reflow"] = {
                "actions": [],
                "warnings": [],
                "enabled": False,
            }
        slide_report["warnings"] = _merge_warnings(
            slide_report["warnings"],
            check_slide_overflow(
                slide,
                int(presentation.slide_width),
                int(presentation.slide_height),
            ),
        )
        report["slides"].append(slide_report)

    ensure_parent_dir(output_path)
    presentation.save(output_path)
    write_json(report_path, report)
    return report


def _restyle_shape(
    shape: Any,
    element_index: int,
    slide_height: int,
    style: RestyleStyle,
) -> dict[str, Any]:
    text = _shape_text(shape)
    element_type = _element_type(shape, text, _font_info(shape), slide_height)
    element_report: dict[str, Any] = {
        "element_id": f"element_{element_index}",
        "type": element_type,
        "actions": [],
    }

    if element_type == "image":
        element_report["actions"].append("image_unchanged")
        return element_report

    if element_type == "table":
        _apply_table_style(shape, style)
        element_report["actions"].append("applied_table_style")
        return element_report

    if not text:
        element_report["actions"].append("shape_unchanged")
        return element_report

    if element_type == "title":
        _apply_text_style(
            shape,
            font_name=style.title_font,
            font_size=style.slide_title_size,
            font_color=style.title_color,
        )
        _apply_title_position(shape, style)
        element_report["actions"].extend(
            ["applied_title_style", "positioned_title"]
        )
    elif element_type == "subtitle":
        _apply_text_style(
            shape,
            font_name=style.title_font,
            font_size=style.section_title_size,
            font_color=style.title_color,
        )
        element_report["actions"].append("applied_subtitle_style")
    elif element_type == "footer":
        _apply_text_style(
            shape,
            font_name=style.body_font,
            font_size=style.caption_size,
            font_color=style.body_color,
        )
        element_report["actions"].append("applied_footer_style")
    else:
        _apply_text_style(
            shape,
            font_name=style.body_font,
            font_size=style.body_size,
            font_color=style.body_color,
        )
        element_report["actions"].append("applied_body_style")

    return element_report


def _apply_table_style(shape: Any, style: RestyleStyle) -> None:
    table = shape.table
    for row in table.rows:
        for cell in row.cells:
            _apply_text_frame_style(
                cell.text_frame,
                font_name=style.body_font,
                font_size=style.table_body_size,
                font_color=style.body_color,
            )


def _apply_text_style(
    shape: Any,
    font_name: str | None,
    font_size: float,
    font_color: str | None,
) -> None:
    if not getattr(shape, "has_text_frame", False):
        return
    _apply_text_frame_style(shape.text_frame, font_name, font_size, font_color)


def _apply_text_frame_style(
    text_frame: Any,
    font_name: str | None,
    font_size: float,
    font_color: str | None,
) -> None:
    for paragraph in text_frame.paragraphs:
        _apply_font(paragraph.font, font_name, font_size, font_color)
        for run in paragraph.runs:
            _apply_font(run.font, font_name, font_size, font_color)


def _apply_font(
    font: Any,
    font_name: str | None,
    font_size: float,
    font_color: str | None,
) -> None:
    if font_name:
        font.name = font_name
    if font_size:
        font.size = Pt(font_size)
    rgb = _rgb_color(font_color)
    if rgb:
        font.color.rgb = rgb


def _apply_title_position(shape: Any, style: RestyleStyle) -> None:
    if style.title_x is not None:
        shape.left = style.title_x
    if style.title_y is not None:
        shape.top = style.title_y
    if style.title_width is not None:
        shape.width = style.title_width
    if style.title_height is not None:
        shape.height = style.title_height


def _resolve_style(style_data: dict[str, Any], presentation: Any) -> RestyleStyle:
    font_spec = style_data.get("font_spec", {})
    font_families = font_spec.get("font_families", [])
    title_font = _first_present(
        style_data.get("title_font"),
        font_spec.get("title_font"),
        font_spec.get("most_used_family"),
        font_families[0] if font_families else None,
    )
    body_font = _first_present(
        style_data.get("body_font"),
        font_spec.get("body_font"),
        _first_different(font_families, title_font),
        title_font,
    )

    font_size_spec = style_data.get("font_size_spec", {})
    sizes = sorted(float(size) for size in font_size_spec.get("sizes", []))
    slide_title_size = float(
        _first_present(
            style_data.get("slide_title"),
            font_size_spec.get("slide_title"),
            font_size_spec.get("max_size"),
            max(sizes) if sizes else None,
            32.0,
        )
    )
    body_size = float(
        _first_present(
            style_data.get("body"),
            font_size_spec.get("body"),
            _body_size_from_sizes(sizes, slide_title_size),
            18.0,
        )
    )
    section_title_size = float(
        _first_present(
            style_data.get("section_title"),
            font_size_spec.get("section_title"),
            max(body_size + 6, min(slide_title_size, 24.0)),
        )
    )
    caption_size = float(
        _first_present(
            style_data.get("caption"),
            font_size_spec.get("caption"),
            _caption_size_from_sizes(sizes, body_size),
        )
    )
    table_body_size = float(
        _first_present(
            style_data.get("table_body"),
            font_size_spec.get("table_body"),
            body_size,
        )
    )

    color_palette = style_data.get("color_palette", {})
    text_colors = color_palette.get("text_colors", [])
    title_color = _first_present(
        style_data.get("title_color"),
        color_palette.get("title_color"),
        text_colors[0] if text_colors else None,
        _first(color_palette.get("most_used", [])),
    )
    body_color = _first_present(
        style_data.get("body_color"),
        color_palette.get("body_color"),
        text_colors[1] if len(text_colors) > 1 else None,
        text_colors[0] if text_colors else None,
        title_color,
    )

    layout = style_data.get("layout_spec", {})
    title_position = style_data.get("title_position", {})
    title_x = _layout_value("title_x", style_data, layout, title_position)
    title_y = _layout_value("title_y", style_data, layout, title_position)
    title_width = _layout_value("title_width", style_data, layout, title_position)
    title_height = _layout_value("title_height", style_data, layout, title_position)
    used_default_title_layout = any(
        value is None for value in [title_x, title_y, title_width, title_height]
    )

    if title_x is None:
        title_x = int(presentation.slide_width * 0.07)
    if title_y is None:
        title_y = int(presentation.slide_height * 0.05)
    if title_width is None:
        title_width = int(presentation.slide_width * 0.86)
    if title_height is None:
        title_height = int(presentation.slide_height * 0.12)

    return RestyleStyle(
        title_font=title_font,
        body_font=body_font,
        title_color=title_color,
        body_color=body_color,
        slide_title_size=slide_title_size,
        section_title_size=section_title_size,
        body_size=body_size,
        caption_size=caption_size,
        table_body_size=table_body_size,
        title_x=title_x,
        title_y=title_y,
        title_width=title_width,
        title_height=title_height,
        used_default_title_layout=used_default_title_layout,
    )


def _initial_report(input_path: Path, output_path: Path, style_path: Path) -> dict[str, Any]:
    return {
        "input": str(input_path),
        "output": str(output_path),
        "style": str(style_path),
        "slides": [],
    }


def _merge_warnings(existing: list[str], new_warnings: list[str]) -> list[str]:
    merged: list[str] = []
    for warning in [*existing, *new_warnings]:
        if warning not in merged:
            merged.append(warning)
    return merged


def _body_size_from_sizes(sizes: list[float], title_size: float) -> float:
    smaller_sizes = [size for size in sizes if size < title_size]
    if smaller_sizes:
        return smaller_sizes[-1]
    return sizes[0] if sizes else 18.0


def _caption_size_from_sizes(sizes: list[float], body_size: float) -> float:
    smaller_sizes = [size for size in sizes if size < body_size]
    if smaller_sizes:
        return smaller_sizes[0]
    return min(body_size, 12.0)


def _layout_value(
    key: str,
    style_data: dict[str, Any],
    layout: dict[str, Any],
    title_position: dict[str, Any],
) -> int | None:
    value = _first_present(
        style_data.get(key),
        layout.get(key),
        title_position.get(key.replace("title_", "")),
    )
    if value is None:
        return None
    return _to_emu(value)


def _to_emu(value: Any) -> int:
    number = float(value)
    if abs(number) < 1000:
        return int(number * EMU_PER_INCH)
    return int(number)


def _rgb_color(hex_color: str | None) -> RGBColor | None:
    if not hex_color:
        return None
    normalized = hex_color.strip().lstrip("#").upper()
    if len(normalized) != 6:
        return None
    return RGBColor.from_string(normalized)


def _first_present(*values: Any) -> Any | None:
    for value in values:
        if value is not None:
            return value
    return None


def _first(values: list[Any]) -> Any | None:
    return values[0] if values else None


def _first_different(values: list[str], current: str | None) -> str | None:
    for value in values:
        if value != current:
            return value
    return None
