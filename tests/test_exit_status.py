"""Check what a script invoking md2pptx can infer from the exit status (#246)."""

from pathlib import Path
import subprocess
import sys

import pytest
from pptx import Presentation


SCRIPT = Path(__file__).resolve().parents[1] / "md2pptx"


def convert(tmp_path, *args, markdown=""):
    return subprocess.run(
        [sys.executable, str(SCRIPT), *args],
        cwd=tmp_path,
        input=markdown,
        text=True,
        capture_output=True,
    )


@pytest.mark.parametrize("from_file", [False, True])
def test_whitespace_only_input_does_not_create_an_empty_deck(tmp_path, from_file):
    blank = " \t\n\n  \n"
    if from_file:
        (tmp_path / "blank.md").write_text(blank)
        result = convert(tmp_path, "blank.md", "out.pptx")
    else:
        result = convert(tmp_path, "out.pptx", markdown=blank)
    assert result.returncode == 1
    assert "Empty input file" in result.stdout
    assert not (tmp_path / "out.pptx").exists()


def test_success_from_stdin(tmp_path):
    result = convert(tmp_path, "out.pptx", markdown="# Title\n")
    assert result.returncode == 0, result.stderr
    assert len(Presentation(str(tmp_path / "out.pptx")).slides) == 1


@pytest.mark.parametrize("media", [
    "![](missing.png)",
    "![](missing.svg)",
    "![](missing.eps)",
    '<video width="400" height="300" src="missing.mp4"></video>',
    "|![](missing.png)|![](also-missing.png)|",
])
def test_missing_media_still_saves_the_rest_of_the_deck(tmp_path, media):
    (tmp_path / "input.md").write_text(f"### First\n\n{media}\n\n### Last\n\n* Done\n")
    result = convert(tmp_path, "input.md", "out.pptx")
    assert result.returncode == 2, result.stderr
    slides = Presentation(str(tmp_path / "out.pptx")).slides
    assert any(
        shape.has_text_frame and shape.text.startswith("Missing Media: ")
        for shape in slides[0].shapes
    )
    assert slides[-1].shapes.title.text == "Last"


@pytest.mark.parametrize("args", [(), ("absent.md", "out.pptx"), ("out.pptx",)])
def test_early_termination_does_not_report_success(tmp_path, args):
    result = convert(tmp_path, *args)
    assert result.returncode == 1
    assert "Terminating" in result.stdout
    assert not (tmp_path / "out.pptx").exists()
