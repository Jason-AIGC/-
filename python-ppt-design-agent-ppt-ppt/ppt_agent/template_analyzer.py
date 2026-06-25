"""Analyze a template PPT and extract style information."""

from __future__ import annotations

from collections import Counter
from pathlib import Path
from typing import Any

from pptx import Presentation

from ppt_agent.style_schema import (
    ColorPalette,
    FontSizeSpec,
    FontSpec,
    LayoutSpec,
    TemplateStyle,
)
from ppt_agent.utils import first_most_common, most_common_values, sorted_unique


def analyze_template(template_path: str | Path) -> TemplateStyle:
    """Extract reusable style rules from a template PPTX file."""

    path = Path(template_path)
    if not path.exists():
        raise FileNotFoundError(f"Template PPT not found: {path}")

    presentation = Presentation(str(path))

    color_counter: Counter[str] = Counter()
    text_color_counter: Counter[str] = Counter()
    shape_color_counter: Counter[str] = Counter()
    background_color_counter: Counter[str] = Counter()
    font_counter: Counter[str] = Counter()
    font_size_counter: Counter[float] = Counter()
    layout_counter: Counter[str] = Counter()
    placeholder_types: set[str] = set()
    bold_used = False
    italic_used = False

    for slide in presentation.slides:
        layout_name = _safe_layout_name(slide)
        layout_counter[layout_name] += 1

        background_color = _slide_background_color(slide)
        if background_color:
            background_color_counter[background_color] += 1
            color_counter[background_color] += 1

        for shape in slide.shapes:
            placeholder = _placeholder_type(shape)
            if placeholder:
                placeholder_types.add(placeholder)

            for color in _shape_colors(shape):
                shape_color_counter[color] += 1
                color_counter[color] += 1

            if getattr(shape, "has_text_frame", False):
                for run in _iter_text_runs(shape):
                    font = run.font
                    if font.name:
                        font_counter[font.name] += 1
                    if font.size:
                        font_size_counter[_font_size_pt(font.size)] += 1
                    if font.bold:
                        bold_used = True
                    if font.italic:
                        italic_used = True

                    text_color = _color_format_to_hex(font.color)
                    if text_color:
                        text_color_counter[text_color] += 1
                        color_counter[text_color] += 1

    sizes = sorted_unique(font_size_counter.keys())
    return TemplateStyle(
        color_palette=ColorPalette(
            colors=sorted_unique(color_counter.keys()),
            most_used=most_common_values(color_counter),
            text_colors=sorted_unique(text_color_counter.keys()),
            shape_colors=sorted_unique(shape_color_counter.keys()),
            background_colors=sorted_unique(background_color_counter.keys()),
        ),
        font_spec=FontSpec(
            font_families=sorted_unique(font_counter.keys()),
            most_used_family=first_most_common(font_counter),
            bold_used=bold_used,
            italic_used=italic_used,
        ),
        font_size_spec=FontSizeSpec(
            sizes=sizes,
            most_used_size=first_most_common(font_size_counter),
            min_size=min(sizes) if sizes else None,
            max_size=max(sizes) if sizes else None,
        ),
        layout_spec=LayoutSpec(
            slide_width_emu=int(presentation.slide_width),
            slide_height_emu=int(presentation.slide_height),
            slide_count=len(presentation.slides),
            layouts=_layout_summary(layout_counter),
            placeholder_types=sorted(placeholder_types),
        ),
    )


def _iter_text_runs(shape: Any):
    for paragraph in shape.text_frame.paragraphs:
        yield from paragraph.runs


def _font_size_pt(size: Any) -> float:
    return round(float(size.pt), 2)


def _rgb_to_hex(rgb: Any) -> str | None:
    if rgb is None:
        return None
    return f"#{str(rgb).upper()}"


def _color_format_to_hex(color_format: Any) -> str | None:
    try:
        return _rgb_to_hex(color_format.rgb)
    except (AttributeError, TypeError, ValueError):
        return None


def _shape_colors(shape: Any) -> list[str]:
    colors: list[str] = []
    fill_color = _fill_color(shape)
    if fill_color:
        colors.append(fill_color)

    line_color = _line_color(shape)
    if line_color:
        colors.append(line_color)

    return colors


def _fill_color(shape: Any) -> str | None:
    try:
        return _color_format_to_hex(shape.fill.fore_color)
    except (AttributeError, TypeError, ValueError):
        return None


def _line_color(shape: Any) -> str | None:
    try:
        return _color_format_to_hex(shape.line.color)
    except (AttributeError, TypeError, ValueError):
        return None


def _slide_background_color(slide: Any) -> str | None:
    try:
        return _color_format_to_hex(slide.background.fill.fore_color)
    except (AttributeError, TypeError, ValueError):
        return None


def _placeholder_type(shape: Any) -> str | None:
    try:
        if not shape.is_placeholder:
            return None
        return str(shape.placeholder_format.type)
    except (AttributeError, TypeError, ValueError):
        return None


def _safe_layout_name(slide: Any) -> str:
    try:
        return slide.slide_layout.name or "Unnamed Layout"
    except AttributeError:
        return "Unknown Layout"


def _layout_summary(layout_counter: Counter[str]) -> list[dict[str, Any]]:
    return [
        {"name": name, "slide_count": count}
        for name, count in sorted(layout_counter.items(), key=lambda item: item[0])
    ]
