"""Data structures for extracted PPT template style rules."""

from __future__ import annotations

import json
from dataclasses import asdict, dataclass, field
from typing import Any


@dataclass(frozen=True)
class ColorPalette:
    """Colors discovered in a template PPT."""

    colors: list[str] = field(default_factory=list)
    most_used: list[str] = field(default_factory=list)
    text_colors: list[str] = field(default_factory=list)
    shape_colors: list[str] = field(default_factory=list)
    background_colors: list[str] = field(default_factory=list)


@dataclass(frozen=True)
class FontSpec:
    """Font family usage discovered in a template PPT."""

    font_families: list[str] = field(default_factory=list)
    most_used_family: str | None = None
    bold_used: bool = False
    italic_used: bool = False


@dataclass(frozen=True)
class FontSizeSpec:
    """Font size usage discovered in a template PPT."""

    sizes: list[float] = field(default_factory=list)
    most_used_size: float | None = None
    min_size: float | None = None
    max_size: float | None = None


@dataclass(frozen=True)
class LayoutSpec:
    """Slide and layout information discovered in a template PPT."""

    slide_width_emu: int
    slide_height_emu: int
    slide_count: int
    layouts: list[dict[str, Any]] = field(default_factory=list)
    placeholder_types: list[str] = field(default_factory=list)


@dataclass(frozen=True)
class TemplateStyle:
    """Complete template style description."""

    color_palette: ColorPalette
    font_spec: FontSpec
    font_size_spec: FontSizeSpec
    layout_spec: LayoutSpec

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)

    def to_json(self, indent: int = 2) -> str:
        return json.dumps(self.to_dict(), ensure_ascii=False, indent=indent)
