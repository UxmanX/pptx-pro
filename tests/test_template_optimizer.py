"""Tests for pptx_pro.template_optimizer MP4 stubbing and orphan media purging."""

from __future__ import annotations

import zipfile
from pathlib import Path
from typing import Callable

import pytest
from pptx import Presentation

from pptx_pro.template_optimizer import (
    MINIMAL_MP4_STUB,
    inventory_template_media,
    optimize_template,
)


def test_inventory_and_optimize_template_with_mp4_stub(
    tmp_path: Path, bloated_pptx_factory: Callable[[Path, int], Path]
) -> None:
    src_pptx = bloated_pptx_factory(tmp_path / "bloated_template.pptx", 2 * 1024 * 1024)
    out_pptx = tmp_path / "optimized_template.pptx"

    inv = inventory_template_media(str(src_pptx))
    assert inv.total_media_count == 3
    assert inv.video_count == 1
    assert inv.video_bytes >= 2 * 1024 * 1024
    assert inv.unreferenced_count == 1
    assert inv.unreferenced_bytes > 0

    inv_dict = inv.to_dict()
    assert inv_dict["video_count"] == 1
    assert inv_dict["unreferenced_count"] == 1

    result = optimize_template(
        source_pptx=str(src_pptx),
        output_pptx=str(out_pptx),
        strip_videos=True,
        strip_unreferenced=True,
        video_strategy="stub",
    )

    assert out_pptx.is_file()
    assert result["stub_size_bytes"] == 36
    assert len(MINIMAL_MP4_STUB) == 36
    assert result["replaced_videos"] == ["ppt/media/hero_loop.mp4"]
    assert result["removed_files"] == ["ppt/media/orphan_unused.png"]
    assert result["removed_files_count"] == 1
    # Verify massive size reduction (>95%)
    assert result["saved_pct"] > 95.0
    assert result["new_size_bytes"] < result["original_size_bytes"] * 0.05

    # Inspect optimized OOXML archive directly
    with zipfile.ZipFile(out_pptx, "r") as z_opt:
        names = set(z_opt.namelist())
        assert "ppt/media/orphan_unused.png" not in names
        assert "ppt/media/hero_loop.mp4" in names
        stub_bytes = z_opt.read("ppt/media/hero_loop.mp4")
        assert stub_bytes == MINIMAL_MP4_STUB
        assert len(stub_bytes) == 36
        assert stub_bytes[4:8] == b"ftyp"
        assert stub_bytes[32:36] == b"free"
        # Referenced image must remain intact
        assert any(n.startswith("ppt/media/image") and n.endswith(".png") for n in names)

    # Optimized .pptx must reopen cleanly in python-pptx
    prs = Presentation(str(out_pptx))
    assert len(prs.slides) == 1
    texts = [sh.text_frame.text for sh in prs.slides[0].shapes if sh.has_text_frame]
    assert any("Synthetic Template Slide" in t for t in texts)


def test_optimize_template_remove_video_strategy_and_errors(
    tmp_path: Path, bloated_pptx_factory: Callable[[Path, int], Path]
) -> None:
    src_pptx = bloated_pptx_factory(tmp_path / "bloated_remove.pptx", 512 * 1024)
    out_pptx = tmp_path / "removed_video.pptx"

    result = optimize_template(
        source_pptx=str(src_pptx),
        output_pptx=str(out_pptx),
        strip_videos=True,
        strip_unreferenced=True,
        video_strategy="remove",
    )
    assert "ppt/media/hero_loop.mp4" in result["removed_files"]
    assert result["replaced_videos"] == []

    with zipfile.ZipFile(out_pptx, "r") as z_opt:
        assert "ppt/media/hero_loop.mp4" not in z_opt.namelist()
        rels_text = z_opt.read("ppt/slides/_rels/slide1.xml.rels").decode("utf-8")
        assert "hero_loop.mp4" not in rels_text

    prs = Presentation(str(out_pptx))
    assert len(prs.slides) == 1

    with pytest.raises(ValueError):
        optimize_template(str(src_pptx), str(out_pptx), video_strategy="invalid")

    with pytest.raises(FileNotFoundError):
        inventory_template_media(str(tmp_path / "nonexistent.pptx"))
