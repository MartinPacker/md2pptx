"""Check the saved PowerPoint slide jumps, including forward references."""

import subprocess
import sys
from pathlib import Path

import pytest
from PIL import Image
from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.opc.constants import RELATIONSHIP_TYPE as RT

SCRIPT = Path(__file__).resolve().parents[1] / "md2pptx"

# Stand in for the user's MathML stylesheet. Link tests only need one OMML run.
XSL = """<xsl:stylesheet version="1.0"
    xmlns:xsl="http://www.w3.org/1999/XSL/Transform"
    xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
    <xsl:template match="/">
        <m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>
    </xsl:template>
</xsl:stylesheet>"""


def render(tmp_path, markdown, xsl=XSL):
    pytest.importorskip("latex2mathml.converter")
    (tmp_path / "test.xsl").write_text(xsl, encoding="utf-8")
    (tmp_path / "in.md").write_text("mathxsl: test.xsl\n\n" + markdown, encoding="utf-8")
    result = subprocess.run(
        [sys.executable, str(SCRIPT), "in.md", "out.pptx"],
        cwd=tmp_path,
        capture_output=True,
        check=True,
    )
    return Presentation(tmp_path / "out.pptx"), result.stdout


def jumps(slide):
    targets = {}
    for run in slide._element.iter(qn("a:r")):
        for link in run.iter(qn("a:hlinkClick")):
            assert link.get("action") == "ppaction://hlinksldjump"
            rel = slide.part.rels[link.get(qn("r:id"))]
            assert rel.reltype == RT.SLIDE
            targets[run.find(qn("a:t")).text] = rel.target_part.slide
    return targets


def test_links_in_both_directions_and_repeated_references(tmp_path):
    prs, output = render(tmp_path, """### Before

* [first](#eq:A.1) and [again](#eq:A.1)
* [other](#eq:a.1)

### Upper

```math A.1
x
```

### Lower

```maths a.1
y
```

### After

* [back](#eq:A.1)
""")
    before, upper, lower, after = prs.slides
    assert b"Hyperlink Reference Errors" not in output
    assert jumps(before) == {"first": upper, "again": upper, "other": lower}
    assert jumps(after) == {"back": upper}
    assert any("(A.1)" in s.text for s in upper.shapes if s.has_text_frame)


def test_ambiguous_and_missing_numbers_do_not_link(tmp_path):
    prs, output = render(tmp_path, """### References

* [ambiguous](#eq:2)
* [missing](#eq:3)
* [explicit](#eq:1)

### One [eq:1]

```math 2
x
```

### Two

```math 2
y
```

### Three

```math 1
z
```
""")
    assert jumps(prs.slides[0]) == {"explicit": prs.slides[1]}
    assert b"'eq:2'" in output and b"duplicate equation number" in output
    assert b"'eq:3'" in output


def test_references_in_a_table_and_on_a_picture(tmp_path):
    Image.new("RGB", (16, 16)).save(tmp_path / "box.png")
    prs, output = render(tmp_path, """### Table

| First | Second |
|---|---|
| [valid](#eq:1) | [missing](#eq:2) |

### Picture

[![box](box.png)](#eq:1)

### Equation

```math 1
x
```
""")
    table, picture, equation = prs.slides
    assert jumps(table) == {"valid": equation}
    assert b"Slide 1: 'eq:2'" in output
    assert any(s.click_action.target_slide == equation for s in picture.shapes)


def test_a_failed_conversion_leaves_no_equation_target(tmp_path):
    no_math = XSL.replace("m:oMath", "m:missing")
    prs, output = render(tmp_path, """### Reference

* [reference](#eq:1)

### Fallback

```math 1
x
```
""", xsl=no_math)
    assert b"'eq:1'" in output
    assert jumps(prs.slides[0]) == {}
