"""Shared helpers for PPT template analysis."""

from __future__ import annotations

import json
from collections import Counter
from pathlib import Path
from typing import Any, Iterable, TypeVar

T = TypeVar("T")


def ensure_parent_dir(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)


def write_json(path: Path, data: dict[str, Any]) -> None:
    ensure_parent_dir(path)
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def sorted_unique(values: Iterable[T]) -> list[T]:
    return sorted(set(values))


def most_common_values(counter: Counter[T], limit: int = 5) -> list[T]:
    return [value for value, _ in counter.most_common(limit)]


def first_most_common(counter: Counter[T]) -> T | None:
    if not counter:
        return None
    return counter.most_common(1)[0][0]
