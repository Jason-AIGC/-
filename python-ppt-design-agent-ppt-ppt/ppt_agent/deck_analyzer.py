"""Analyze slide structure in a PPT deck that needs cleanup."""

from __future__ import annotations

from collections import Counter
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE


MIN_READABLE_FONT_SIZE = 12.0
TOO_MANY_TEXT_BOXES = 6
TOO_MANY_ELEMENTS = 20


def analyze_deck(pptx_path: str) -> dict[str, Any]:
    """Analyze a PPTX deck and return slide structure as JSON-ready data."""

    path = Path(pptx_path)
    if not path.exists():
        raise FileNotFoundError(f"PPT deck not found: {path}")

    presentation = Presentation(str(path))
    slide_width = int(presentation.slide_width)
    slide_height = int(presentation.slide_height)
    slides: list[dict[str, Any]] = []

    for slide_index, slide in enumerate(presentation.slides, start=1):
        elements = [
            _analyze_shape(shape, index, slide_width, slide_height)
            for index, shape in enumerate(slide.shapes, start=1)
        ]
        slides.append(
            {
                "slide_index": slide_index,
                "elements": elements,
                "issues": _detect_issues(elements, slide_width, slide_height),
            }
        )

    return {
        "file": str(path),
        "slide_count": len(slides),
        "slide_width_emu": slide_width,
        "slide_height_emu": slide_height,
        "slides": slides,
    }


def _analyze_shape(
    shape: Any,
    element_index: int,
    slide_width: int,
    slide_height: int,
) -> dict[str, Any]:
    text = _shape_text(shape)
    font_info = _font_info(shape)
    element_type = _element_type(shape, text, font_info, slide_height)

    element: dict[str, Any] = {
        "element_id": f"element_{element_index}",
        "type": element_type,
        "x": int(shape.left),
        "y": int(shape.top),
        "width": int(shape.width),
        "height": int(shape.height),
    }

    if text:
        element["text"] = text
    if font_info["font_name"]:
        element["font_name"] = font_info["font_name"]
    if font_info["font_size"] is not None:
        element["font_size"] = font_info["font_size"]
    if font_info["font_color"]:
        element["font_color"] = font_info["font_color"]
    if font_info["is_bold"] is not None:
        element["is_bold"] = font_info["is_bold"]

    element["off_canvas"] = _is_off_canvas(element, slide_width, slide_height)
    element["text_overflow_risk"] = _has_text_overflow_risk(element)
    return element


def _element_type(
    shape: Any,
    text: str,
    font_info: dict[str, Any],
    slide_height: int,
) -> str:
    if getattr(shape, "has_table", False):
        return "table"
    if getattr(shape, "shape_type", None) == MSO_SHAPE_TYPE.PICTURE:
        return "image"
    if not text:
        return "shape"

    font_size = font_info["font_size"]
    y = int(shape.top)
    is_top = y <= slide_height * 0.25
    is_bottom = y >= slide_height * 0.85
    is_large = font_size is not None and font_size >= 24
    is_subtitle_size = font_size is not None and font_size >= 20
    is_small = font_size is not None and font_size <= 12

    if is_bottom and is_small:
        return "footer"
    if is_top and is_large:
        return "title"
    if is_subtitle_size:
        return "subtitle"
    if len(text) >= 80:
        return "body"
    return "text_box"


def _shape_text(shape: Any) -> str:
    if not getattr(shape, "has_text_frame", False):
        return ""
    return "\n".join(
        paragraph.text.strip()
        for paragraph in shape.text_frame.paragraphs
        if paragraph.text.strip()
    )


def _font_info(shape: Any) -> dict[str, Any]:
    names: Counter[str] = Counter()
    sizes: Counter[float] = Counter()
    colors: Counter[str] = Counter()
    bold_values: list[bool] = []

    if getattr(shape, "has_text_frame", False):
        for paragraph in shape.text_frame.paragraphs:
            for run in paragraph.runs:
                font = run.font
                if font.name:
                    names[font.name] += 1
                if font.size:
                    sizes[_font_size_pt(font.size)] += 1
                color = _color_format_to_hex(font.color)
                if color:
                    colors[color] += 1
                if font.bold is not None:
                    bold_values.append(bool(font.bold))

    return {
        "font_name": _most_common(names),
        "font_size": _most_common(sizes),
        "font_color": _most_common(colors),
        "is_bold": any(bold_values) if bold_values else None,
    }


def _detect_issues(
    elements: list[dict[str, Any]],
    slide_width: int,
    slide_height: int,
) -> list[str]:
    issues: list[str] = []
    text_elements = [element for element in elements if "text" in element]
    font_names = {
        element["font_name"]
        for element in text_elements
        if element.get("font_name")
    }

    if len(font_names) > 1:
        issues.append("font_inconsistent")
    if any(
        element.get("font_size") is not None
        and element["font_size"] < MIN_READABLE_FONT_SIZE
        for element in text_elements
    ):
        issues.append("font_size_too_small")
    if len(text_elements) > TOO_MANY_TEXT_BOXES:
        issues.append("too_many_text_boxes")
    if len(elements) > TOO_MANY_ELEMENTS:
        issues.append("too_many_elements")
    if any(_is_off_canvas(element, slide_width, slide_height) for element in elements):
        issues.append("off_canvas")
    if any(_has_text_overflow_risk(element) for element in text_elements):
        issues.append("text_overflow_risk")

    return issues


def _has_text_overflow_risk(element: dict[str, Any]) -> bool:
    text = element.get("text", "")
    if not text:
        return False

    font_size = float(element.get("font_size") or 14.0)
    width_inches = max(float(element["width"]) / 914400, 0.1)
    height_inches = max(float(element["height"]) / 914400, 0.1)
    estimated_capacity = max(int(width_inches * height_inches * (120 / font_size)), 12)
    return len(text) > estimated_capacity


def _is_off_canvas(
    element: dict[str, Any],
    slide_width: int,
    slide_height: int,
) -> bool:
    x = int(element["x"])
    y = int(element["y"])
    width = int(element["width"])
    height = int(element["height"])
    return x < 0 or y < 0 or x + width > slide_width or y + height > slide_height


def _font_size_pt(size: Any) -> float:
    return round(float(size.pt), 2)


def _color_format_to_hex(color_format: Any) -> str | None:
    try:
        rgb = color_format.rgb
    except (AttributeError, TypeError, ValueError):
        return None
    if rgb is None:
        return None
    return f"#{str(rgb).upper()}"


def _most_common(counter: Counter[Any]) -> Any | None:
    if not counter:
        return None
    return counter.most_common(1)[0][0]
