"""Security tests for pptx_pro.security allowed-root path-traversal sandboxing."""

from __future__ import annotations

import json
import os
import subprocess
import sys
from pathlib import Path
from typing import Any, Dict

import pytest
from pptx import Presentation

from pptx_pro import mcp_server
from pptx_pro.dsl import ImageElement, PresentationDSL, PresentationMeta, SlideDSL
from pptx_pro.security import (
    ALLOWED_ROOTS_ENV,
    PathSecurityError,
    resolve_safe_path,
    scoped_allowed_roots,
)


def _hidden_subprocess_kwargs() -> Dict[str, Any]:
    kwargs: Dict[str, Any] = {}
    if sys.platform == "win32":
        si = subprocess.STARTUPINFO()
        si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
        si.wShowWindow = 0
        kwargs["startupinfo"] = si
        kwargs["creationflags"] = 0x08000000
    return kwargs


def _make_minimal_pptx(path: Path) -> Path:
    prs = Presentation()
    prs.slides.add_slide(prs.slide_layouts[6])
    prs.save(str(path))
    return path


def test_resolve_safe_path_blocks_traversal_prefix_nul_and_device_paths(tmp_path: Path) -> None:
    allowed = tmp_path / "workspace"
    allowed.mkdir()
    sibling_prefix = tmp_path / "workspace_evil"
    sibling_prefix.mkdir()
    outside_file = _make_minimal_pptx(tmp_path / "secret.pptx")
    sibling_file = _make_minimal_pptx(sibling_prefix / "trick.pptx")
    inside_file = _make_minimal_pptx(allowed / "ok.pptx")

    with scoped_allowed_roots([allowed]):
        # Inside allowed root works
        assert resolve_safe_path(str(inside_file), must_exist=True) == inside_file.resolve()

        # Relative .. escape blocked
        with pytest.raises(PathSecurityError):
            resolve_safe_path(str(allowed / ".." / "secret.pptx"))

        # Direct outside absolute path blocked
        with pytest.raises(PathSecurityError):
            resolve_safe_path(str(outside_file))

        # Prefix collision (/workspace_evil vs /workspace) blocked
        with pytest.raises(PathSecurityError):
            resolve_safe_path(str(sibling_file))

        # NUL-byte injection blocked
        with pytest.raises(PathSecurityError):
            resolve_safe_path(str(allowed / "ok.pptx\x00.png"))

        # Windows device namespace prefix blocked
        with pytest.raises(PathSecurityError):
            resolve_safe_path(r"\\?\C:\Windows\System32\drivers\etc\hosts")

        # Disallowed file extension blocked
        with pytest.raises(PathSecurityError):
            resolve_safe_path(
                str(allowed / "out.exe"),
                allowed_extensions=(".pptx",),
            )


def test_symlink_escape_outside_allowed_root_is_blocked(tmp_path: Path) -> None:
    allowed = tmp_path / "sandbox"
    allowed.mkdir()
    outside = _make_minimal_pptx(tmp_path / "outside_secret.pptx")
    link_path = allowed / "sneaky_link.pptx"

    try:
        os.symlink(outside, link_path)
    except OSError:
        pytest.skip("Symlink creation requires elevated privileges on this Windows host")

    with scoped_allowed_roots([allowed]):
        with pytest.raises(PathSecurityError):
            resolve_safe_path(str(link_path), must_exist=True)


def test_mcp_tools_enforce_sandbox_on_top_level_and_nested_paths(tmp_path: Path) -> None:
    allowed = tmp_path / "allowed"
    allowed.mkdir()
    outside = tmp_path / "outside"
    outside.mkdir()

    inside_deck = _make_minimal_pptx(allowed / "inside.pptx")
    outside_deck = _make_minimal_pptx(outside / "outside.pptx")
    outside_img = outside / "secret.png"
    outside_img.write_bytes(b"\x89PNG\r\n\x1a\n")

    with scoped_allowed_roots([allowed]):
        # Top-level reads/writes outside allowed root fail across MCP tools
        with pytest.raises(PathSecurityError):
            mcp_server.lint_pptx_file(str(outside_deck))
        with pytest.raises(PathSecurityError):
            mcp_server.inspect_pptx_file(str(outside_deck))
        with pytest.raises(PathSecurityError):
            mcp_server.fix_pptx_file(str(inside_deck), str(outside / "escape.pptx"))
        with pytest.raises(PathSecurityError):
            mcp_server.edit_pptx_deck(
                str(inside_deck),
                str(outside / "escape_edit.pptx"),
                [{"op": "set_notes", "slide_index": 1, "text": "x"}],
            )
        with pytest.raises(PathSecurityError):
            mcp_server.hydrate_pptx_template(
                str(outside_deck),
                str(allowed / "out.pptx"),
                {"global_tags": {}},
            )

        # Nested DSL meta.template_path outside root is blocked
        bad_tpl_dsl = PresentationDSL(
            meta=PresentationMeta(template_path=str(outside_deck)),
            slides=[SlideDSL(id="s1", title="Test")],
        )
        with pytest.raises(PathSecurityError):
            mcp_server.compile_presentation(
                output_path=str(allowed / "out.pptx"),
                dsl_json=bad_tpl_dsl.to_dict(),
            )

        # Nested DSL ImageElement.image_path outside root is blocked
        bad_img_dsl = PresentationDSL(
            slides=[
                SlideDSL(
                    id="s1",
                    elements=[
                        ImageElement(
                            id="img1",
                            left=1.0,
                            top=1.0,
                            width=3.0,
                            height=2.0,
                            image_path=str(outside_img),
                        )
                    ],
                )
            ]
        )
        with pytest.raises(PathSecurityError):
            mcp_server.compile_presentation(
                output_path=str(allowed / "out.pptx"),
                dsl_json=bad_img_dsl.to_dict(),
            )

        # Nested Markdown frontmatter template: outside root is blocked
        bad_md = f"---\ntemplate: {outside_deck}\n---\n# Slide 1\n"
        with pytest.raises(PathSecurityError):
            mcp_server.compile_markdown_deck(
                output_path=str(allowed / "md_out.pptx"),
                markdown_text=bad_md,
            )

        # Nested edit_pptx_deck add_element image_path outside root is blocked
        with pytest.raises(PathSecurityError):
            mcp_server.edit_pptx_deck(
                str(inside_deck),
                str(allowed / "edited.pptx"),
                [
                    {
                        "op": "add_element",
                        "slide_index": 1,
                        "element": {
                            "id": "evil_img",
                            "type": "image",
                            "left": 1.0,
                            "top": 1.0,
                            "width": 2.0,
                            "height": 2.0,
                            "image_path": str(outside_img),
                        },
                    }
                ],
            )

        # Nested hydrate_pptx_template picture outside root is blocked
        with pytest.raises(PathSecurityError):
            mcp_server.hydrate_pptx_template(
                str(inside_deck),
                str(allowed / "hydrated.pptx"),
                {"slides": [{"title": "Hi", "picture": str(outside_img)}]},
            )


def test_env_var_and_cli_allowed_root_enforcement(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    allowed = tmp_path / "only_here"
    allowed.mkdir()
    outside = _make_minimal_pptx(tmp_path / "blocked.pptx")
    inside = _make_minimal_pptx(allowed / "ok.pptx")

    # Test env var PPTX_PRO_ALLOWED_ROOTS
    with scoped_allowed_roots(None):
        monkeypatch.setenv(ALLOWED_ROOTS_ENV, str(allowed))
        assert resolve_safe_path(str(inside), must_exist=True) == inside.resolve()
        with pytest.raises(PathSecurityError):
            resolve_safe_path(str(outside))

        # Wildcard '*' opts into unrestricted mode explicitly
        monkeypatch.setenv(ALLOWED_ROOTS_ENV, "*")
        assert resolve_safe_path(str(outside), must_exist=True) == outside.resolve()

    # Test CLI `--allowed-root` over stdio JSON-RPC subprocess
    req_blocked = json.dumps(
        {
            "jsonrpc": "2.0",
            "id": 1,
            "method": "tools/call",
            "params": {"name": "lint_pptx_file", "arguments": {"pptx_path": str(outside)}},
        }
    )
    req_ok = json.dumps(
        {
            "jsonrpc": "2.0",
            "id": 2,
            "method": "tools/call",
            "params": {"name": "lint_pptx_file", "arguments": {"pptx_path": str(inside)}},
        }
    )
    proc = subprocess.run(
        [
            sys.executable,
            "-m",
            "pptx_pro.mcp_server",
            "--fallback",
            "--allowed-root",
            str(allowed),
        ],
        input=f"{req_blocked}\n{req_ok}\n",
        capture_output=True,
        text=True,
        timeout=30,
        **_hidden_subprocess_kwargs(),
    )
    assert proc.returncode == 0, proc.stderr
    r1, r2 = (json.loads(line) for line in proc.stdout.splitlines() if line.strip())
    assert r1["result"]["isError"] is True
    assert r1["result"]["structuredContent"]["error_type"] == "PathSecurityError"
    assert r2["result"]["isError"] is False
    assert r2["result"]["structuredContent"]["success"] is True
