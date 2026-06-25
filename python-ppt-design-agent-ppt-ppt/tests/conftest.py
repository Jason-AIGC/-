from __future__ import annotations

from pathlib import Path

import pytest
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt


@pytest.fixture
def sample_template_path(tmp_path: Path) -> Path:
    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[5])

    title = slide.shapes.title
    title.text = "Quarterly Review"
    title_run = title.text_frame.paragraphs[0].runs[0]
    title_run.font.name = "Aptos Display"
    title_run.font.size = Pt(32)
    title_run.font.bold = True
    title_run.font.color.rgb = RGBColor(31, 78, 121)

    body = slide.shapes.add_textbox(Inches(1), Inches(2), Inches(6), Inches(1))
    body.text = "Revenue grew across all regions"
    body_run = body.text_frame.paragraphs[0].runs[0]
    body_run.font.name = "Aptos"
    body_run.font.size = Pt(18)
    body_run.font.color.rgb = RGBColor(68, 68, 68)

    accent = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(1),
        Inches(3.2),
        Inches(2),
        Inches(0.5),
    )
    accent.fill.solid()
    accent.fill.fore_color.rgb = RGBColor(237, 125, 49)
    accent.line.color.rgb = RGBColor(31, 78, 121)

    path = tmp_path / "template.pptx"
    presentation.save(path)
    return path


@pytest.fixture
def sample_deck_path(tmp_path: Path) -> Path:
    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])

    title = slide.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(8), Inches(0.7))
    title.text = "Messy Sales Update"
    title_run = title.text_frame.paragraphs[0].runs[0]
    title_run.font.name = "Aptos Display"
    title_run.font.size = Pt(34)
    title_run.font.bold = True
    title_run.font.color.rgb = RGBColor(31, 78, 121)

    note = slide.shapes.add_textbox(Inches(1), Inches(2), Inches(3), Inches(0.7))
    note.text = "Short note"
    note_run = note.text_frame.paragraphs[0].runs[0]
    note_run.font.name = "Aptos"
    note_run.font.size = Pt(14)
    note_run.font.color.rgb = RGBColor(68, 68, 68)

    footer = slide.shapes.add_textbox(Inches(0.5), Inches(7.1), Inches(4), Inches(0.3))
    footer.text = "Confidential"
    footer_run = footer.text_frame.paragraphs[0].runs[0]
    footer_run.font.name = "Aptos"
    footer_run.font.size = Pt(9)
    footer_run.font.color.rgb = RGBColor(127, 127, 127)

    accent = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(6.5),
        Inches(2),
        Inches(2),
        Inches(1),
    )
    accent.fill.solid()
    accent.fill.fore_color.rgb = RGBColor(237, 125, 49)

    path = tmp_path / "messy.pptx"
    presentation.save(path)
    return path
