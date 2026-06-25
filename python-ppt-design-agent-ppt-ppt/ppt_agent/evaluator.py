"""Batch evaluation tools for PPT Design Agent."""

from __future__ import annotations

from collections import Counter
import json
from pathlib import Path
from typing import Any

from ppt_agent.pipeline import run_pipeline
from ppt_agent.utils import write_json


def evaluate_batch(
    template_pptx_path: str,
    input_dir: str,
    output_dir: str,
    generate_plan: bool = False,
) -> dict[str, Any]:
    """Run the full pipeline for every PPTX file in a directory."""

    template_path = Path(template_pptx_path)
    input_path = Path(input_dir)
    output_path = Path(output_dir)

    if not template_path.exists():
        raise FileNotFoundError(f"Template PPT not found: {template_path}")
    if not input_path.exists():
        raise FileNotFoundError(f"Input directory not found: {input_path}")
    if not input_path.is_dir():
        raise NotADirectoryError(f"Input path is not a directory: {input_path}")

    output_path.mkdir(parents=True, exist_ok=True)
    files = sorted(
        path
        for path in input_path.iterdir()
        if path.is_file() and path.suffix.lower() == ".pptx"
    )

    succeeded_files: list[str] = []
    failed_files: list[dict[str, str]] = []
    file_reports: list[dict[str, Any]] = []
    warning_summary: Counter[str] = Counter()
    recommended_action_summary: Counter[str] = Counter()
    total_slides = 0
    total_warnings = 0

    for pptx_path in files:
        file_output_dir = _unique_output_dir(output_path, pptx_path.stem)
        restyled_path = file_output_dir / "restyled.pptx"

        try:
            final_report = run_pipeline(
                template_pptx_path=str(template_path),
                input_pptx_path=str(pptx_path),
                output_pptx_path=str(restyled_path),
                workdir=str(file_output_dir),
                generate_plan=generate_plan,
            )
        except Exception as exc:  # pragma: no cover - exact pptx failures vary.
            failed_files.append(
                {
                    "file": str(pptx_path),
                    "error": f"{type(exc).__name__}: {exc}",
                }
            )
            file_reports.append(
                {
                    "file": str(pptx_path),
                    "status": "failed",
                    "output_dir": str(file_output_dir),
                    "error": f"{type(exc).__name__}: {exc}",
                }
            )
            continue

        succeeded_files.append(str(pptx_path))
        slide_count = int(final_report.get("slide_count", 0))
        warnings = int(final_report.get("total_warnings", 0))
        total_slides += slide_count
        total_warnings += warnings
        warning_summary.update(final_report.get("warning_summary", {}))
        action_summary = _layout_action_summary(file_output_dir / "layout_plan.json")
        recommended_action_summary.update(action_summary)
        file_reports.append(
            {
                "file": str(pptx_path),
                "status": final_report.get("status", "success"),
                "output_dir": str(file_output_dir),
                "restyled_pptx": str(restyled_path),
                "final_report_json": str(file_output_dir / "final_report.json"),
                "slide_count": slide_count,
                "total_warnings": warnings,
                "warning_summary": final_report.get("warning_summary", {}),
                "layout_plan_json": final_report.get("layout_plan_json"),
                "recommended_action_summary": dict(sorted(action_summary.items())),
            }
        )

    batch_report = {
        "total_files": len(files),
        "succeeded_files": succeeded_files,
        "failed_files": failed_files,
        "total_slides": total_slides,
        "total_warnings": total_warnings,
        "average_warnings_per_slide": _average_warnings(total_warnings, total_slides),
        "warning_summary": dict(sorted(warning_summary.items())),
        "recommended_action_summary": dict(sorted(recommended_action_summary.items())),
        "most_common_warning_types": [
            {"warning": warning, "count": count}
            for warning, count in warning_summary.most_common()
        ],
        "files": file_reports,
    }
    write_json(output_path / "batch_report.json", batch_report)
    return batch_report


def _unique_output_dir(output_dir: Path, stem: str) -> Path:
    candidate = output_dir / _safe_stem(stem)
    suffix = 2
    while candidate.exists():
        candidate = output_dir / f"{_safe_stem(stem)}_{suffix}"
        suffix += 1
    candidate.mkdir(parents=True, exist_ok=True)
    return candidate


def _safe_stem(stem: str) -> str:
    cleaned = "".join(char if char.isalnum() or char in "-_" else "_" for char in stem)
    return cleaned or "deck"


def _average_warnings(total_warnings: int, total_slides: int) -> float:
    if total_slides == 0:
        return 0.0
    return round(total_warnings / total_slides, 4)


def _layout_action_summary(layout_plan_path: Path) -> Counter[str]:
    if not layout_plan_path.exists():
        return Counter()
    plan = json.loads(layout_plan_path.read_text(encoding="utf-8"))
    return Counter(
        slide["recommended_action"]
        for slide in plan.get("slides", [])
        if slide.get("recommended_action")
    )
