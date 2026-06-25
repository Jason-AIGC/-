"""Rule-based layout planning from analysis and quality reports."""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from ppt_agent.utils import write_json


ACTION_RULES = [
    ("too_much_text", "split_slide"),
    ("too_many_text_boxes", "group_into_cards"),
    ("overlap_risk", "reflow_layout"),
    ("off_canvas", "fit_to_safe_area"),
    ("font_size_too_small", "increase_readability"),
    ("table_font_too_small", "split_or_simplify_table"),
    ("image_aspect_ratio_risk", "review_image_scaling"),
]

LAYOUT_BY_ACTION = {
    "split_slide": "multi_slide_content",
    "group_into_cards": "card_grid",
    "reflow_layout": "safe_content_layout",
    "fit_to_safe_area": "safe_area_fit",
    "increase_readability": "readability_first",
    "split_or_simplify_table": "table_split_layout",
    "review_image_scaling": "image_text_review",
    "keep_layout": "current_layout",
}

APPROVAL_REQUIRED_ACTIONS = {"split_slide", "split_or_simplify_table"}
HIGH_PRIORITY_ISSUES = {"too_much_text", "overlap_risk", "off_canvas"}
MEDIUM_PRIORITY_ISSUES = {"table_font_too_small", "font_size_too_small"}
LOW_PRIORITY_ISSUES = {"image_aspect_ratio_risk"}


def generate_layout_plan(
    deck_analysis_json_path: str,
    restyle_report_json_path: str,
    overflow_report_json_path: str,
    output_json_path: str,
) -> dict[str, Any]:
    """Generate a JSON layout optimization plan from existing reports."""

    deck_path = Path(deck_analysis_json_path)
    restyle_path = Path(restyle_report_json_path)
    overflow_path = Path(overflow_report_json_path)
    output_path = Path(output_json_path)

    deck_analysis = _read_json(deck_path)
    restyle_report = _read_json(restyle_path)
    overflow_report = _read_json(overflow_path)

    slide_indexes = _slide_indexes(deck_analysis, restyle_report, overflow_report)
    slides = [
        _plan_slide(
            slide_index=slide_index,
            detected_issues=_detected_issues(
                slide_index,
                deck_analysis,
                restyle_report,
                overflow_report,
            ),
        )
        for slide_index in slide_indexes
    ]

    plan = {
        "input_files": {
            "deck_analysis_json": str(deck_path),
            "restyle_report_json": str(restyle_path),
            "overflow_report_json": str(overflow_path),
        },
        "slides": slides,
    }
    write_json(output_path, plan)
    return plan


def _plan_slide(slide_index: int, detected_issues: list[str]) -> dict[str, Any]:
    action = _recommended_action(detected_issues)
    return {
        "slide_index": slide_index,
        "detected_issues": detected_issues,
        "recommended_action": action,
        "recommended_layout": LAYOUT_BY_ACTION[action],
        "requires_user_approval": action in APPROVAL_REQUIRED_ACTIONS,
        "priority": _priority(action, detected_issues),
        "reason": _reason(action, detected_issues),
    }


def _recommended_action(detected_issues: list[str]) -> str:
    for issue, action in ACTION_RULES:
        if issue in detected_issues:
            return action
    return "keep_layout"


def _priority(action: str, detected_issues: list[str]) -> str:
    if action == "keep_layout":
        return "none"
    if any(issue in HIGH_PRIORITY_ISSUES for issue in detected_issues):
        return "high"
    if any(issue in MEDIUM_PRIORITY_ISSUES for issue in detected_issues):
        return "medium"
    if any(issue in LOW_PRIORITY_ISSUES for issue in detected_issues):
        return "low"
    return "medium"


def _reason(action: str, detected_issues: list[str]) -> str:
    if action == "keep_layout":
        return "No layout warnings were detected for this slide."
    return f"Detected {', '.join(detected_issues)}; recommended {action}."


def _detected_issues(
    slide_index: int,
    deck_analysis: dict[str, Any],
    restyle_report: dict[str, Any],
    overflow_report: dict[str, Any],
) -> list[str]:
    issues: list[str] = []
    for report in [deck_analysis, restyle_report, overflow_report]:
        slide = _slide_by_index(report, slide_index)
        if not slide:
            continue
        issues.extend(slide.get("issues", []))
        issues.extend(slide.get("warnings", []))
    return _unique(issues)


def _slide_indexes(*reports: dict[str, Any]) -> list[int]:
    indexes: set[int] = set()
    for report in reports:
        for slide in report.get("slides", []):
            if "slide_index" in slide:
                indexes.add(int(slide["slide_index"]))
    return sorted(indexes)


def _slide_by_index(report: dict[str, Any], slide_index: int) -> dict[str, Any] | None:
    for slide in report.get("slides", []):
        if int(slide.get("slide_index", -1)) == slide_index:
            return slide
    return None


def _read_json(path: Path) -> dict[str, Any]:
    return json.loads(path.read_text(encoding="utf-8"))


def _unique(values: list[str]) -> list[str]:
    unique_values: list[str] = []
    for value in values:
        if value not in unique_values:
            unique_values.append(value)
    return unique_values
