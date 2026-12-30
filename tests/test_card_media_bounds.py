"""Check media placement in the saved presentation, including missing-media cards."""

from pathlib import Path
import subprocess
import sys

import pytest
from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.util import Inches


SCRIPT = Path(__file__).resolve().parents[1] / "md2pptx"


@pytest.mark.parametrize("layout", ["horizontal", "vertical"])
@pytest.mark.parametrize("position", ["before", "after"])
@pytest.mark.parametrize("size, padding", [(0.75, 0.2), (15, 0.2), (0.75, 20)])
def test_card_media_fits_its_padded_body(tmp_path, layout, position, size, padding):
    Image.new("RGB", (120, 40), "blue").save(tmp_path / "wide.png")
    source = f"""cardLayout: {layout}
cardGraphicPosition: {position}
cardGraphicSize: {size}
cardGraphicPadding: {padding}
cardShape: rounded

### Cards

#### Picture

![](wide.png)

* One

#### Placeholder

<video height=300 width=400 src="absent.mp4"></video>

* Two
"""
    result = subprocess.run(
        [sys.executable, str(SCRIPT), "out.pptx"],
        cwd=tmp_path, input=source, text=True, capture_output=True,
    )
    assert result.returncode == 2, result.stderr
    assert ("CardGraphicSize reduced" in result.stdout) == (size == 15)
    shapes = Presentation(str(tmp_path / "out.pptx")).slides[0].shapes
    cards = [
        shape for shape in shapes
        if shape.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE
        and shape.auto_shape_type == MSO_SHAPE.ROUNDED_RECTANGLE
    ]
    assert len(cards) == 2
    cards.sort(key=lambda card: (card.top, card.left))
    picture = next(shape for shape in shapes if shape.shape_type == MSO_SHAPE_TYPE.PICTURE)
    text = {shape.text: shape for shape in shapes if shape.has_text_frame}
    placeholder = text["Missing Media: absent.mp4"]
    assert picture.width == pytest.approx(3 * picture.height, abs=3)
    if size == 0.75:
        assert picture.width == Inches(size)
    assert ("CardGraphicPadding ignored" in result.stdout) == (padding == 20)
    pad = Inches(0 if padding == 20 else padding)
    for card, media, body in zip(cards, [picture, placeholder], [text["One"], text["Two"]]):
        assert media.width > 0 and media.height > 0
        assert media.left >= card.left + pad - 1
        assert media.top >= card.top + pad - 1
        assert media.left + media.width <= card.left + card.width - pad + 1
        assert media.top + media.height <= card.top + card.height - pad + 1
        first, last = (media, body) if position == "before" else (body, media)
        if layout == "horizontal":
            assert first.top + first.height <= last.top
        else:
            assert first.left + first.width <= last.left
