"""Safe layout reflow for restyled slides."""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any

from ppt_agent.deck_analyzer import _element_type, _font_info, _shape_text


EMU_PER_INCH = 914400
BODY_TYPES = {"body", "text_box"}
GAP_EMU = int(0.12 * EMU_PER_INCH)
DENSE_TEXT_THRESHOLD = 900


@dataclass(frozen=True)
class SafeLayout:
    slide_width: int
    slide_height: int
    title_x: int
    title_y: int
    title_width: int
    title_height: int
    content_x: int
    content_y: int
    content_width: int
    content_height: int
    margin_right: int

    @property
    def content_bottom(self) -> int:
        return self.content_y + self.content_height


def apply_safe_reflow(
    slide: Any,
    template_style: Any,
    slide_analysis: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Move text boxes into a safe content area without changing content."""

    layout = _resolve_layout(template_style)
    report: dict[str, Any] = {"actions": [], "warnings": []}
    text_shapes = _text_shapes(slide, layout.slide_height)
    body_shapes = [
        item
        for item in text_shapes
        if item["type"] in BODY_TYPES
    ]

    for item in text_shapes:
        shape = item["shape"]
        if item["type"] == "title":
            _position_shape(
                shape,
                layout.title_x,
                layout.title_y,
                layout.title_width,
                layout.title_height,
            )
            report["actions"].append(
                {
                    "element_id": item["element_id"],
                    "type": "title",
                    "action": "fixed_to_title_area",
                }
            )

    total_body_chars = sum(len(item["text"]) for item in body_shapes)
    if total_body_chars > DENSE_TEXT_THRESHOLD:
        report["warnings"].append("reflow_content_too_dense")

    sorted_body_shapes = sorted(
        body_shapes,
        key=lambda item: (int(item["shape"].top), int(item["shape"].left)),
    )
    current_top = layout.content_y
    max_width = max(
        min(
            layout.content_width,
            layout.slide_width - layout.margin_right - layout.content_x,
        ),
        int(0.5 * EMU_PER_INCH),
    )

    for item in sorted_body_shapes:
        shape = item["shape"]
        _enable_word_wrap(shape)
        height = _safe_body_height(shape, item["text"], max_width)
        _position_shape(shape, layout.content_x, current_top, max_width, height)
        current_top += height + GAP_EMU
        report["actions"].append(
            {
                "element_id": item["element_id"],
                "type": item["type"],
                "action": "moved_to_content_area",
            }
        )

    if sorted_body_shapes and current_top - GAP_EMU > layout.content_bottom:
        report["warnings"].append("reflow_content_too_dense")

    if _body_overlap_unresolved(sorted_body_shapes, _non_text_shapes(slide)):
        report["warnings"].append("reflow_overlap_unresolved")

    report["warnings"] = _unique(report["warnings"])
    return report


def _text_shapes(slide: Any, slide_height: int) -> list[dict[str, Any]]:
    items: list[dict[str, Any]] = []
    for index, shape in enumerate(slide.shapes, start=1):
        text = _shape_text(shape)
        if not text:
            continue
        element_type = _element_type(shape, text, _font_info(shape), slide_height)
        items.append(
            {
                "element_id": f"element_{index}",
                "shape": shape,
                "text": text,
                "type": element_type,
            }
        )
    return items


def _non_text_shapes(slide: Any) -> list[Any]:
    return [
        shape
        for shape in slide.shapes
        if not (getattr(shape, "has_text_frame", False) and _shape_text(shape))
    ]


def _enable_word_wrap(shape: Any) -> None:
    if getattr(shape, "has_text_frame", False):
        shape.text_frame.word_wrap = True


def _position_shape(shape: Any, left: int, top: int, width: int, height: int) -> None:
    shape.left = int(left)
    shape.top = int(top)
    shape.width = int(width)
    shape.height = int(height)


def _safe_body_height(shape: Any, text: str, width: int) -> int:
    font_size = _dominant_font_size(shape) or 18.0
    width_inches = max(width / EMU_PER_INCH, 0.5)
    chars_per_line = max(int(width_inches * (120 / font_size)), 12)
    lines = max((len(text) // chars_per_line) + 1, text.count("\n") + 1)
    estimated_height = int(lines * font_size * 1.35 / 72 * EMU_PER_INCH)
    return max(int(shape.height), estimated_height, int(0.45 * EMU_PER_INCH))


def _dominant_font_size(shape: Any) -> float | None:
    info = _font_info(shape)
    if info["font_size"] is not None:
        return float(info["font_size"])
    return None


def _body_overlap_unresolved(body_items: list[dict[str, Any]], other_shapes: list[Any]) -> bool:
    for item in body_items:
        body_shape = item["shape"]
        if any(_overlaps(body_shape, other) for other in other_shapes):
            return True
    return False


def _overlaps(first: Any, second: Any) -> bool:
    first_left, first_top, first_right, first_bottom = _bounds(first)
    second_left, second_top, second_right, second_bottom = _bounds(second)
    return (
        first_left < second_right
        and first_right > second_left
        and first_top < second_bottom
        and first_bottom > second_top
    )


def _bounds(shape: Any) -> tuple[int, int, int, int]:
    left = int(shape.left)
    top = int(shape.top)
    return left, top, left + int(shape.width), top + int(shape.height)


def _resolve_layout(template_style: Any) -> SafeLayout:
    style = _style_dict(template_style)
    layout = _nested(style, "layout") or _nested(style, "layout_spec") or {}
    slide_width = _as_emu(
        _first_present(
            _get(layout, "slide_width"),
            _get(layout, "slide_width_emu"),
            _get(style, "slide_width_emu"),
            10 * EMU_PER_INCH,
        )
    )
    slide_height = _as_emu(
        _first_present(
            _get(layout, "slide_height"),
            _get(layout, "slide_height_emu"),
            _get(style, "slide_height_emu"),
            7.5 * EMU_PER_INCH,
        )
    )
    margin_left = _as_emu(_first_present(_get(layout, "margin_left"), slide_width * 0.07))
    margin_right = _as_emu(_first_present(_get(layout, "margin_right"), slide_width * 0.07))
    title_x = _as_emu(_first_present(_get(layout, "title_x"), _get(style, "title_x"), margin_left))
    title_y = _as_emu(_first_present(_get(layout, "title_y"), _get(style, "title_y"), slide_height * 0.05))
    title_width = _as_emu(
        _first_present(
            _get(layout, "title_width"),
            _get(style, "title_width"),
            slide_width - margin_left - margin_right,
        )
    )
    title_height = _as_emu(
        _first_present(
            _get(layout, "title_height"),
            _get(style, "title_height"),
            slide_height * 0.12,
        )
    )
    content_x = _as_emu(_first_present(_get(layout, "content_x"), margin_left))
    content_y = _as_emu(
        _first_present(
            _get(layout, "content_y"),
            title_y + title_height + int(0.25 * EMU_PER_INCH),
        )
    )
    content_width = _as_emu(
        _first_present(
            _get(layout, "content_width"),
            min(slide_width * 0.58, slide_width - content_x - margin_right),
        )
    )
    content_height = _as_emu(
        _first_present(
            _get(layout, "content_height"),
            slide_height - content_y - int(0.45 * EMU_PER_INCH),
        )
    )
    max_content_width = max(slide_width - margin_right - content_x, int(0.5 * EMU_PER_INCH))

    return SafeLayout(
        slide_width=slide_width,
        slide_height=slide_height,
        title_x=title_x,
        title_y=title_y,
        title_width=min(title_width, slide_width - margin_right - title_x),
        title_height=title_height,
        content_x=content_x,
        content_y=content_y,
        content_width=min(content_width, max_content_width),
        content_height=max(content_height, int(0.5 * EMU_PER_INCH)),
        margin_right=margin_right,
    )


def _style_dict(template_style: Any) -> dict[str, Any]:
    if isinstance(template_style, dict):
        return template_style
    if hasattr(template_style, "to_dict"):
        return template_style.to_dict()
    if hasattr(template_style, "__dict__"):
        return dict(template_style.__dict__)
    return {}


def _nested(data: dict[str, Any], key: str) -> dict[str, Any] | None:
    value = data.get(key)
    return value if isinstance(value, dict) else None


def _get(data: dict[str, Any], key: str) -> Any | None:
    return data.get(key)


def _first_present(*values: Any) -> Any | None:
    for value in values:
        if value is not None:
            return value
    return None


def _as_emu(value: Any) -> int:
    number = float(value)
    if abs(number) < 1000:
        return int(number * EMU_PER_INCH)
    return int(number)


def _unique(values: list[str]) -> list[str]:
    unique_values: list[str] = []
    for value in values:
        if value not in unique_values:
            unique_values.append(value)
    return unique_values
