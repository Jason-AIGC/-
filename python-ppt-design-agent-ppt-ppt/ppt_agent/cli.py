"""Command line interface for PPT Design Agent."""

from __future__ import annotations

from pathlib import Path
from typing import Optional

import typer

from ppt_agent.deck_analyzer import analyze_deck as analyze_deck_file
from ppt_agent.evaluator import evaluate_batch
from ppt_agent.layout_planner import generate_layout_plan
from ppt_agent.overflow_checker import check_deck_overflow
from ppt_agent.pipeline import run_pipeline as run_pipeline_workflow
from ppt_agent.restyler import restyle_deck
from ppt_agent.template_analyzer import analyze_template as analyze_template_file
from ppt_agent.utils import write_json

app = typer.Typer(help="PPT Design Agent command line tools.")


@app.callback()
def main() -> None:
    """PPT Design Agent command line tools."""


@app.command("analyze-template")
def analyze_template(
    template_path: Path = typer.Argument(
        ...,
        exists=True,
        readable=True,
        help="Path to the template PPTX file.",
    ),
    output: Optional[Path] = typer.Option(
        None,
        "--output",
        "-o",
        help="Path for the extracted template style JSON.",
    ),
) -> None:
    """Analyze a template PPT and export its style rules as JSON."""

    style = analyze_template_file(template_path)
    if output:
        write_json(output, style.to_dict())
        typer.echo(f"Template style written to {output}")
        return

    typer.echo(style.to_json())


@app.command("analyze-deck")
def analyze_deck(
    pptx_path: Path = typer.Argument(
        ...,
        exists=True,
        readable=True,
        help="Path to the PPTX deck to analyze.",
    ),
    output: Optional[Path] = typer.Option(
        None,
        "--output",
        "-o",
        help="Path for the deck analysis JSON.",
    ),
) -> None:
    """Analyze a PPT deck and export its slide structure as JSON."""

    analysis = analyze_deck_file(str(pptx_path))
    if output:
        write_json(output, analysis)
        typer.echo(f"Deck analysis written to {output}")
        return

    typer.echo_json(analysis)


@app.command("restyle")
def restyle(
    input_pptx_path: Path = typer.Argument(
        ...,
        exists=True,
        readable=True,
        help="Path to the PPTX deck to restyle.",
    ),
    style: Path = typer.Option(
        ...,
        "--style",
        exists=True,
        readable=True,
        help="Path to the template style JSON.",
    ),
    output: Path = typer.Option(
        ...,
        "--output",
        "-o",
        help="Path for the restyled PPTX output.",
    ),
    report: Path = typer.Option(
        ...,
        "--report",
        help="Path for the restyle report JSON.",
    ),
    safe_reflow: bool = typer.Option(
        True,
        "--safe-reflow/--no-safe-reflow",
        help="Enable safe layout reflow after restyling.",
    ),
) -> None:
    """Apply template style rules to a PPT deck."""

    restyle_deck(
        input_pptx_path=str(input_pptx_path),
        style_json_path=str(style),
        output_pptx_path=str(output),
        report_json_path=str(report),
        safe_reflow=safe_reflow,
    )
    typer.echo(f"Restyled PPT written to {output}")
    typer.echo(f"Restyle report written to {report}")


@app.command("check-overflow")
def check_overflow(
    pptx_path: Path = typer.Argument(
        ...,
        exists=True,
        readable=True,
        help="Path to the PPTX deck to check.",
    ),
    output: Optional[Path] = typer.Option(
        None,
        "--output",
        "-o",
        help="Path for the overflow report JSON.",
    ),
) -> None:
    """Check a PPT deck for overflow and layout warnings."""

    report = check_deck_overflow(str(pptx_path))
    if output:
        write_json(output, report)
        typer.echo(f"Overflow report written to {output}")
        return

    typer.echo_json(report)


@app.command("run-pipeline")
def run_pipeline(
    template: Path = typer.Option(
        ...,
        "--template",
        exists=True,
        readable=True,
        help="Path to the template PPTX file.",
    ),
    input_pptx: Path = typer.Option(
        ...,
        "--input",
        exists=True,
        readable=True,
        help="Path to the PPTX deck to restyle.",
    ),
    output: Path = typer.Option(
        ...,
        "--output",
        "-o",
        help="Path for the restyled PPTX output.",
    ),
    workdir: Path = typer.Option(
        ...,
        "--workdir",
        help="Directory for pipeline reports and intermediate JSON files.",
    ),
    safe_reflow: bool = typer.Option(
        True,
        "--safe-reflow/--no-safe-reflow",
        help="Enable safe layout reflow during restyling.",
    ),
    generate_plan: bool = typer.Option(
        False,
        "--generate-plan/--no-generate-plan",
        help="Generate a rule-based layout plan after pipeline reports.",
    ),
) -> None:
    """Run the full PPT Design Agent workflow."""

    final_report = run_pipeline_workflow(
        template_pptx_path=str(template),
        input_pptx_path=str(input_pptx),
        output_pptx_path=str(output),
        workdir=str(workdir),
        safe_reflow=safe_reflow,
        generate_plan=generate_plan,
    )
    typer.echo(f"Pipeline finished with status: {final_report['status']}")
    typer.echo(f"Final report written to {Path(workdir) / 'final_report.json'}")


@app.command("batch-evaluate")
def batch_evaluate(
    template: Path = typer.Option(
        ...,
        "--template",
        exists=True,
        readable=True,
        help="Path to the template PPTX file.",
    ),
    input_dir: Path = typer.Option(
        ...,
        "--input-dir",
        exists=True,
        file_okay=False,
        readable=True,
        help="Directory containing PPTX files to evaluate.",
    ),
    output_dir: Path = typer.Option(
        ...,
        "--output-dir",
        help="Directory for batch evaluation outputs.",
    ),
    generate_plan: bool = typer.Option(
        False,
        "--generate-plan/--no-generate-plan",
        help="Generate layout plans for each evaluated PPT.",
    ),
) -> None:
    """Run the full pipeline over a directory of PPTX files."""

    report = evaluate_batch(
        template_pptx_path=str(template),
        input_dir=str(input_dir),
        output_dir=str(output_dir),
        generate_plan=generate_plan,
    )
    typer.echo(
        "Batch evaluation finished: "
        f"{len(report['succeeded_files'])}/{report['total_files']} succeeded"
    )
    typer.echo(f"Batch report written to {Path(output_dir) / 'batch_report.json'}")


@app.command("plan-layout")
def plan_layout(
    deck_analysis: Path = typer.Option(
        ...,
        "--deck-analysis",
        exists=True,
        readable=True,
        help="Path to deck_analysis.json.",
    ),
    restyle_report: Path = typer.Option(
        ...,
        "--restyle-report",
        exists=True,
        readable=True,
        help="Path to restyle_report.json.",
    ),
    overflow_report: Path = typer.Option(
        ...,
        "--overflow-report",
        exists=True,
        readable=True,
        help="Path to overflow_report.json.",
    ),
    output: Path = typer.Option(
        ...,
        "--output",
        "-o",
        help="Path for the generated layout_plan.json.",
    ),
) -> None:
    """Generate a rule-based layout optimization plan."""

    generate_layout_plan(
        deck_analysis_json_path=str(deck_analysis),
        restyle_report_json_path=str(restyle_report),
        overflow_report_json_path=str(overflow_report),
        output_json_path=str(output),
    )
    typer.echo(f"Layout plan written to {output}")


if __name__ == "__main__":
    app()
