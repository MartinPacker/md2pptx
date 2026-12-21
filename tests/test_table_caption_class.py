"""End-to-end tests for defaultTableCaptionClass (issue #250).

The class styles a table caption's own text, including the "Table n." prefix,
while a span inside the caption keeps its own class.
"""

import os
import subprocess
import sys

from pptx import Presentation

REPO = os.path.join(os.path.dirname(__file__), "..")
SCRIPT = os.path.join(REPO, "md2pptx")

TABLE = "| A | B |\n|---|---|\n| 1 | 2 |\n"


def caption_runs(tmp_path, metadata, caption):
    markdown = (
        "style.fgcolor.turquoise: 40E0D0\n"
        "style.fgcolor.red: FF0000\n"
        f"{metadata}\n# Table Slide\n\n{TABLE}[{caption}]\n"
    )
    (tmp_path / "in.md").write_text(markdown)
    subprocess.run(
        [sys.executable, SCRIPT, "in.md", "out.pptx"],
        cwd=tmp_path,
        check=True,
        capture_output=True,
    )
    slide = Presentation(str(tmp_path / "out.pptx")).slides[-1]
    for shape in slide.shapes:
        frames = [cell.text_frame for row in shape.table.rows for cell in row.cells] if shape.has_table else []
        for frame in frames:
            for paragraph in frame.paragraphs:
                runs = [
                    (run.text, str(run.font.color.rgb) if run.font.color.type else None, run.font.italic)
                    for run in paragraph.runs
                    if run.text
                ]
                if any("caption" in text or "Table" in text for text, _, _ in runs):
                    return runs
    raise AssertionError("no caption found")


def test_without_a_class_the_caption_is_plain_italic(tmp_path):
    assert caption_runs(tmp_path, "", "A caption") == [("A caption", None, True)]


def test_the_class_colours_the_whole_caption(tmp_path):
    runs = caption_runs(tmp_path, "defaultTableCaptionClass: turquoise\n", "A caption")
    assert runs == [("A caption", "40E0D0", None)]


def test_the_class_covers_the_table_number(tmp_path):
    runs = caption_runs(
        tmp_path,
        "defaultTableCaptionClass: turquoise\nnumberedTableCaptions: yes\n",
        "A caption",
    )
    assert runs == [("Table 1. A caption", "40E0D0", None)]


def test_a_span_in_the_caption_keeps_its_own_class(tmp_path):
    runs = caption_runs(
        tmp_path,
        "defaultTableCaptionClass: turquoise\n",
        'A caption for <span class="red">2026</span> results',
    )
    assert runs == [
        ("A caption for ", "40E0D0", None),
        ("2026", "FF0000", None),
        (" results", "40E0D0", None),
    ]


def test_emphasis_in_the_class_keeps_the_caption_italic(tmp_path):
    runs = caption_runs(
        tmp_path,
        "defaultTableCaptionClass: turquoise\nstyle.emphasis.turquoise: italic\n",
        "A caption",
    )
    assert runs == [("A caption", "40E0D0", True)]
