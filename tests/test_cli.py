"""Tests for pptx_pro.cli subcommands and --json machine-readable output."""

from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path
from typing import Any, Callable, Dict, List

import pytest
from pptx import Presentation

from pptx_pro.cli import main as cli_main
from pptx_pro.dsl import ElementDSL, PresentationDSL, SlideDSL

REPO_ROOT = Path(__file__).resolve().parent.parent


def _hidden_subprocess_kwargs() -> Dict[str, Any]:
    kwargs: Dict[str, Any] = {}
    if sys.platform == "win32":
        si = subprocess.STARTUPINFO()
        si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
        si.wShowWindow = 0
        kwargs["startupinfo"] = si
        kwargs["creationflags"] = 0x08000000
    return kwargs


def _run_cli(args: List[str], capsys: pytest.CaptureFixture[str]) -> tuple[int, str]:
    rc = cli_main(args)
    captured = capsys.readouterr()
    return rc, captured.out


def test_cli_schema_and_sample(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    rc, out = _run_cli(["schema", "--json"], capsys)
    assert rc == 0
    schema = json.loads(out)
    assert schema["title"] == "PresentationDSL"
    assert "properties" in schema

    schema_file = tmp_path / "dsl_schema.json"
    rc_f, out_f = _run_cli(["schema", "-o", str(schema_file), "--json"], capsys)
    assert rc_f == 0
    assert json.loads(out_f)["success"] is True
    assert schema_file.is_file()

    sample_file = tmp_path / "sample.json"
    rc_s, out_s = _run_cli(["sample", "-o", str(sample_file), "--json"], capsys)
    assert rc_s == 0
    sample_meta = json.loads(out_s)
    assert sample_meta["success"] is True
    assert sample_meta["slides"] == 3
    assert sample_file.is_file()

    # stdout sample output
    rc_stdout, out_stdout = _run_cli(["sample", "--json"], capsys)
    assert rc_stdout == 0
    parsed = json.loads(out_stdout)
    assert len(parsed["slides"]) == 3


def test_cli_audit_and_patch_json(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    broken_deck = PresentationDSL(
        slides=[
            SlideDSL(
                id="s_cli",
                elements=[
                    ElementDSL(id="box_1", left=1.0, top=1.5, width=4.0, height=2.0),
                    ElementDSL(id="box_2", left=2.5, top=2.0, width=4.0, height=2.0),
                ],
            )
        ]
    )
    spec_path = tmp_path / "broken.json"
    spec_path.write_text(broken_deck.to_json(), encoding="utf-8")

    # Strict audit fails with exit code 1 and reports collision
    rc, out = _run_cli(["audit", str(spec_path), "--strict", "--json"], capsys)
    assert rc == 1
    audit_data = json.loads(out)
    assert audit_data["is_valid"] is False
    assert len(audit_data["slide_reports"]["s_cli"]["collisions"]) == 1

    # Audit with --auto-fix repairs deck and saves output
    repaired_via_audit = tmp_path / "repaired_audit.json"
    rc_fix, out_fix = _run_cli(
        [
            "audit",
            str(spec_path),
            "--auto-fix",
            "-o",
            str(repaired_via_audit),
            "--strict",
            "--json",
        ],
        capsys,
    )
    assert rc_fix == 0
    fix_data = json.loads(out_fix)
    assert fix_data["auto_fixed"] is True
    assert fix_data["is_valid_after_fix"] is True
    assert repaired_via_audit.is_file()

    # Patch subcommand with explicit inline patches + auto-fix
    patched_out = tmp_path / "patched.json"
    inline_patches = json.dumps(
        [{"op": "shift", "slide_id": "s_cli", "element_id": "box_2", "dx": 3.0, "dy": 0.0}]
    )
    rc_p, out_p = _run_cli(
        [
            "patch",
            str(spec_path),
            "-p",
            inline_patches,
            "-o",
            str(patched_out),
            "--json",
        ],
        capsys,
    )
    assert rc_p == 0
    patch_data = json.loads(out_p)
    assert patch_data["success"] is True
    assert patch_data["is_valid"] is True
    assert patch_data["patches_applied"] == 1
    assert patched_out.is_file()


def test_cli_compile_inventory_and_optimize(
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
    bloated_pptx_factory: Callable[[Path, int], Path],
) -> None:
    sample_spec = REPO_ROOT / "examples" / "sample_deck.json"
    compiled_pptx = tmp_path / "compiled_cli.pptx"

    rc_c, out_c = _run_cli(
        ["compile", str(sample_spec), "-o", str(compiled_pptx), "--json"], capsys
    )
    assert rc_c == 0
    compile_res = json.loads(out_c)
    assert compile_res["success"] is True
    assert compiled_pptx.is_file()

    prs = Presentation(str(compiled_pptx))
    assert len(prs.slides) == 3

    bloated = bloated_pptx_factory(tmp_path / "cli_bloated.pptx", 512 * 1024)
    rc_i, out_i = _run_cli(["inventory", str(bloated), "--json"], capsys)
    assert rc_i == 0
    inv_res = json.loads(out_i)
    assert inv_res["video_count"] == 1
    assert inv_res["unreferenced_count"] == 1

    opt_out = tmp_path / "cli_optimized.pptx"
    rc_o, out_o = _run_cli(
        ["optimize", str(bloated), "-o", str(opt_out), "--json"], capsys
    )
    assert rc_o == 0
    opt_res = json.loads(out_o)
    assert opt_res["stub_size_bytes"] == 36
    assert opt_res["saved_pct"] > 80.0
    assert opt_out.is_file()


def test_cli_visual_audit_and_improve(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    sample_spec = REPO_ROOT / "examples" / "sample_deck.json"
    compiled_pptx = tmp_path / "base_for_improve.pptx"

    rc_c, _ = _run_cli(["compile", str(sample_spec), "-o", str(compiled_pptx), "--json"], capsys)
    assert rc_c == 0

    rc_v, out_v = _run_cli(["visual-audit", str(sample_spec), "--json"], capsys)
    assert rc_v == 0
    va_res = json.loads(out_v)
    assert va_res["total_slides"] == 3
    assert va_res["passed"] is True
    assert va_res["used_vlm"] is False

    improved_pptx = tmp_path / "improved_out.pptx"
    rc_imp, out_imp = _run_cli(
        [
            "improve",
            str(compiled_pptx),
            "-o",
            str(improved_pptx),
            "--theme",
            "emerald_exec",
            "--json",
        ],
        capsys,
    )
    assert rc_imp == 0
    imp_res = json.loads(out_imp)
    assert imp_res["success"] is True
    assert improved_pptx.is_file()
    assert len(Presentation(str(improved_pptx)).slides) == 3


def test_cli_subprocess_entrypoint_version_and_global_json_flag() -> None:
    proc = subprocess.run(
        [sys.executable, "-m", "pptx_pro.cli", "--version"],
        capture_output=True,
        text=True,
        timeout=30,
        **_hidden_subprocess_kwargs(),
    )
    assert proc.returncode == 0
    from pptx_pro import __version__
    assert f"pptx-pro {__version__}" in proc.stdout

    proc_schema = subprocess.run(
        [sys.executable, "-m", "pptx_pro.cli", "--json", "schema"],
        capture_output=True,
        text=True,
        timeout=30,
        **_hidden_subprocess_kwargs(),
    )
    assert proc_schema.returncode == 0
    parsed = json.loads(proc_schema.stdout)
    assert parsed["title"] == "PresentationDSL"
