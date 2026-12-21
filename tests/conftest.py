"""Shared pytest fixtures for pptx-pro test suite."""

from __future__ import annotations

import io
import random
import zipfile
from pathlib import Path
from typing import Callable

import pytest
from PIL import Image
from pptx import Presentation
from pptx.util import Inches

from pptx_pro.template_optimizer import MINIMAL_MP4_STUB


def create_synthetic_bloated_pptx(path: Path, video_size_bytes: int = 2 * 1024 * 1024) -> Path:
    """Create a valid .pptx containing a referenced dummy .mp4 and an unreferenced .png."""
    base_pptx = path.with_suffix(".base.pptx")
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]
    slide = prs.slides.add_slide(blank)
    tb = slide.shapes.add_textbox(Inches(1.0), Inches(1.0), Inches(6.0), Inches(1.0))
    tb.text_frame.text = "Synthetic Template Slide"

    # Add one legitimate referenced PNG so we confirm referenced images stay intact
    img_buf = io.BytesIO()
    Image.new("RGB", (64, 64), color=(15, 23, 42)).save(img_buf, format="PNG")
    img_buf.seek(0)
    slide.shapes.add_picture(img_buf, Inches(1.0), Inches(2.5), width=Inches(1.5))
    prs.save(str(base_pptx))

    # Build a synthetic unreferenced PNG payload
    orphan_buf = io.BytesIO()
    Image.new("RGB", (128, 128), color=(220, 38, 38)).save(orphan_buf, format="PNG")
    orphan_png_bytes = orphan_buf.getvalue()

    # Build a large incompressible dummy MP4 payload (like real H.264 video)
    rng = random.Random(42)
    dummy_mp4_bytes = MINIMAL_MP4_STUB + rng.randbytes(
        max(0, video_size_bytes - len(MINIMAL_MP4_STUB))
    )

    with zipfile.ZipFile(base_pptx, "r") as z_in:
        with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as z_out:
            for item in z_in.infolist():
                data = z_in.read(item.filename)
                if item.filename == "[Content_Types].xml":
                    ct = data.decode("utf-8")
                    if 'Extension="mp4"' not in ct:
                        ct = ct.replace(
                            "</Types>",
                            '<Default Extension="mp4" ContentType="video/mp4"/></Types>',
                        )
                    data = ct.encode("utf-8")
                elif item.filename == "ppt/slides/_rels/slide1.xml.rels":
                    rels = data.decode("utf-8")
                    video_rel = (
                        '<Relationship Id="rId99" '
                        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/video" '
                        'Target="../media/hero_loop.mp4"/>'
                    )
                    rels = rels.replace("</Relationships>", f"{video_rel}</Relationships>")
                    data = rels.encode("utf-8")
                z_out.writestr(item, data)

            z_out.writestr("ppt/media/hero_loop.mp4", dummy_mp4_bytes)
            z_out.writestr("ppt/media/orphan_unused.png", orphan_png_bytes)

    base_pptx.unlink()
    return path


@pytest.fixture
def bloated_pptx_factory() -> Callable[[Path, int], Path]:
    """Return a factory function that builds a synthetic media-bloated .pptx file."""
    return create_synthetic_bloated_pptx
