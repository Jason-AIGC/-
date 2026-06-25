"""Quality checks for possible slide overflow and layout risks."""

from __future__ import annotations

from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

from ppt_agent.utils import write_json


MAX_TEXT_CHARS_PER_SLIDE = 600
MAX_TEXT_BOXES_PER_SLIDE = 12
MIN_BODY_FONT_SIZE = 12.0
MIN_TABLE_FONT_SIZE = 9.0
OVERLAP_AREA_RATIO = 0.2
MIN_IMAGE_ASPECT_RATIO = 0.25
MAX_IMAGE_ASPECT_RATIO = 4.0


def check_slide_overflow(slide: Any, slide_width: int, slide_height: int) -> list[str]:
    """Return warning names for a single slide."""

    warnings: list[str] = []
    text_shapes = [
        shape
        for shape in slide.shapes
        if getattr(shape, "has_text_frame", False) and _shape_text(shape)
    ]

    if any(_is_off_canvas(shape, slide_width, slide_height) for shape in text_shapes):
        warnings.append("off_canvas")
    if _has_overlap_risk(text_shapes):
        warnings.append("overlap_risk")
    if sum(len(_shape_text(shape)) for shape in text_shapes) > MAX_TEXT_CHARS_PER_SLIDE:
        warnings.append("too_much_text")
    if len(text_shapes) > MAX_TEXT_BOXES_PER_SLIDE:
        warnings.append("too_many_text_boxes")
    if any(_min_text_font_size(shape) < MIN_BODY_FONT_SIZE for shape in text_shapes):
        warnings.append("font_size_too_small")
    if any(_table_font_too_small(shape) for shape in slide.shapes):
        warnings.append("table_font_too_small")
    if any(_image_aspect_ratio_risk(shape) for shape in slide.shapes):
        warnings.append("image_aspect_ratio_risk")

    return warnings


def check_deck_overflow(pptx_path: str) -> dict[str, Any]:
    """Check every slide in a PPTX deck and return a JSON-ready report."""

    path = Path(pptx_path)
    if not path.exists():
        raise FileNotFoundError(f"PPT deck not found: {path}")

    presentation = Presentation(str(path))
    slide_width = int(presentation.slide_width)
    slide_height = int(presentation.slide_height)
    slides = [
        {
            "slide_index": slide_index,
            "warnings": check_slide_overflow(slide, slide_width, slide_height),
        }
        for slide_index, slide in enumerate(presentation.slides, start=1)
    ]

    return {
        "file": str(path),
        "slide_count": len(slides),
        "slides": slides,
    }


def write_overflow_report(pptx_path: str, output_path: str) -> dict[str, Any]:
    report = check_deck_overflow(pptx_path)
    write_json(Path(output_path), report)
    return report


def _shape_text(shape: Any) -> str:
    return shape.text.strip()


def _is_off_canvas(shape: Any, slide_width: int, slide_height: int) -> bool:
    x = int(shape.left)
    y = int(shape.top)
    width = int(shape.width)
    height = int(shape.height)
    return x < 0 or y < 0 or x + width > slide_width or y + height > slide_height


def _has_overlap_risk(text_shapes: list[Any]) -> bool:
    for index, shape in enumerate(text_shapes):
        for other in text_shapes[index + 1 :]:
            if _overlap_ratio(shape, other) >= OVERLAP_AREA_RATIO:
                return True
    return False


def _overlap_ratio(first: Any, second: Any) -> float:
    first_left, first_top, first_right, first_bottom = _bounds(first)
    second_left, second_top, second_right, second_bottom = _bounds(second)

    overlap_width = max(0, min(first_right, second_right) - max(first_left, second_left))
    overlap_height = max(0, min(first_bottom, second_bottom) - max(first_top, second_top))
    overlap_area = overlap_width * overlap_height
    if overlap_area == 0:
        return 0.0

    smaller_area = min(int(first.width) * int(first.height), int(second.width) * int(second.height))
    if smaller_area <= 0:
        return 0.0
    return overlap_area / smaller_area


def _bounds(shape: Any) -> tuple[int, int, int, int]:
    left = int(shape.left)
    top = int(shape.top)
    return left, top, left + int(shape.width), top + int(shape.height)


def _min_text_font_size(shape: Any) -> float:
    sizes = _text_frame_font_sizes(shape.text_frame)
    return min(sizes) if sizes else 999.0


def _table_font_too_small(shape: Any) -> bool:
    if not getattr(shape, "has_table", False):
        return False

    for row in shape.table.rows:
        for cell in row.cells:
            sizes = _text_frame_font_sizes(cell.text_frame)
            if sizes and min(sizes) < MIN_TABLE_FONT_SIZE:
                return True
    return False


def _text_frame_font_sizes(text_frame: Any) -> list[float]:
    sizes: list[float] = []
    for paragraph in text_frame.paragraphs:
        if paragraph.font.size:
            sizes.append(_font_size_pt(paragraph.font.size))
        for run in paragraph.runs:
            if run.font.size:
                sizes.append(_font_size_pt(run.font.size))
    return sizes


def _font_size_pt(size: Any) -> float:
    return round(float(size.pt), 2)


def _image_aspect_ratio_risk(shape: Any) -> bool:
    if getattr(shape, "shape_type", None) != MSO_SHAPE_TYPE.PICTURE:
        return False
    if int(shape.height) == 0:
        return True
    ratio = int(shape.width) / int(shape.height)
    return ratio < MIN_IMAGE_ASPECT_RATIO or ratio > MAX_IMAGE_ASPECT_RATIO
