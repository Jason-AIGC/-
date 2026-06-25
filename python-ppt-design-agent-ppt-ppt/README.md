# PPT Design Agent

PPT Design Agent is a Python project for extracting style rules from a standard PowerPoint template. The long-term goal is to use those rules to normalize another PPT into the same visual style.

This first stage only implements template style extraction. It does not reorganize PPT files, call an LLM, provide a web service, or include a frontend.
The second stage adds deck structure analysis for PPT files that need cleanup. It still does not modify PPT files.
The third stage adds basic restyling: it applies template-derived fonts, font sizes, colors, and a simple title position to another PPT without deleting or rewriting content.
The fourth stage adds overflow and quality checks for restyled decks.
The fifth stage adds a one-command pipeline that runs the complete workflow.
The sixth stage adds safe layout reflow to constrain long body text to a content area.
The seventh stage adds batch evaluation for testing multiple real PPT files.
The eighth stage adds a rule-based layout planner that recommends slide-level optimization actions.

## Current Features

- Read `.pptx` files with `python-pptx`
- Extract explicit RGB colors from text, shapes, lines, and slide backgrounds
- Extract explicit font families, font sizes, bold usage, and italic usage
- Extract slide size, slide count, layout usage, and placeholder types
- Export the result as JSON
- Provide a Typer CLI
- Analyze a messy deck's slide elements and report structural issues
- Restyle a deck and generate a processing report
- Check a deck for overflow and layout warnings
- Run the full workflow from template PPT and input PPT to final reports
- Safely reflow long text boxes without deleting or rewriting content
- Batch evaluate multiple PPT files and summarize warnings
- Generate layout optimization plans from analysis and warning reports

## Project Structure

```text
ppt_agent/
  cli.py
  style_schema.py
  template_analyzer.py
  deck_analyzer.py
  restyler.py
  overflow_checker.py
  pipeline.py
  layout_reflow.py
  evaluator.py
  layout_planner.py
  utils.py
tests/
examples/
outputs/
```

## Install Dependencies

```bash
python -m pip install -r requirements.txt
```

## Usage

Analyze a template PPT and write JSON output:

```bash
python -m ppt_agent.cli analyze-template examples/template.pptx --output outputs/template_style.json
```

Analyze a deck that needs cleanup and write JSON output:

```bash
python -m ppt_agent.cli analyze-deck examples/messy.pptx --output outputs/deck_analysis.json
```

Restyle a deck using extracted template style:

```bash
python -m ppt_agent.cli restyle examples/messy.pptx --style outputs/template_style.json --output outputs/restyled.pptx --report outputs/restyle_report.json
```

Disable safe layout reflow when restyling:

```bash
python -m ppt_agent.cli restyle examples/messy.pptx --style outputs/template_style.json --output outputs/restyled.pptx --report outputs/restyle_report.json --no-safe-reflow
```

Check a deck for overflow and layout warnings:

```bash
python -m ppt_agent.cli check-overflow outputs/restyled.pptx --output outputs/overflow_report.json
```

Run the complete workflow:

```bash
python -m ppt_agent.cli run-pipeline --template examples/template.pptx --input examples/messy.pptx --output outputs/restyled.pptx --workdir outputs
```

Batch evaluate a directory of PPTX files:

```bash
python -m ppt_agent.cli batch-evaluate --template examples/template.pptx --input-dir examples/batch_inputs --output-dir outputs/batch_eval
```

Generate a layout plan from existing reports:

```bash
python -m ppt_agent.cli plan-layout --deck-analysis outputs/deck_analysis.json --restyle-report outputs/restyle_report.json --overflow-report outputs/overflow_report.json --output outputs/layout_plan.json
```

Generate layout plans during the full pipeline or batch evaluation:

```bash
python -m ppt_agent.cli run-pipeline --template examples/template.pptx --input examples/messy.pptx --output outputs/restyled.pptx --workdir outputs --generate-plan
python -m ppt_agent.cli batch-evaluate --template examples/template.pptx --input-dir examples/batch_inputs --output-dir outputs/batch_eval --generate-plan
```

Print JSON to the terminal:

```bash
python -m ppt_agent.cli analyze-template examples/template.pptx
```

## Run Tests

```bash
python -m pytest
```
