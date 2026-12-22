"""Tests for pptx_pro.mcp_server tool registration, invocation, and JSON-RPC stdio framing."""

from __future__ import annotations

import asyncio
import io
import json
import subprocess
import sys
from pathlib import Path
from typing import Any, Callable, Dict

import pytest
from pptx import Presentation

from pptx_pro import mcp_server
from pptx_pro.dsl import ElementDSL, PresentationDSL, SlideDSL

REPO_ROOT = Path(__file__).resolve().parent.parent

EXPECTED_TOOLS = {
    "get_slide_dsl_schema",
    "audit_deck_geometry",
    "auto_fix_deck_layout",
    "compile_presentation",
    "optimize_pptx_template",
    "inventory_pptx_media",
    "render_slides_to_png",
    "lint_pptx_file",
    "inspect_pptx_file",
    "fix_pptx_file",
    "compile_markdown_deck",
    "list_layout_blueprints",
    "list_themes",
    "edit_pptx_deck",
    "hydrate_pptx_template",
}


def _hidden_subprocess_kwargs() -> Dict[str, Any]:
    kwargs: Dict[str, Any] = {}
    if sys.platform == "win32":
        si = subprocess.STARTUPINFO()
        si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
        si.wShowWindow = 0
        kwargs["startupinfo"] = si
        kwargs["creationflags"] = 0x08000000
    return kwargs


def test_mcp_tool_specs_and_sdk_registration() -> None:
    assert len(EXPECTED_TOOLS) == 15
    spec_names = {spec["name"] for spec in mcp_server.TOOL_SPECS}
    assert spec_names == EXPECTED_TOOLS
    assert set(mcp_server.TOOL_HANDLERS.keys()) == EXPECTED_TOOLS

    # Verify zero unguarded os.path.abspath calls remain in mcp_server.py
    mcp_src = (REPO_ROOT / "src" / "pptx_pro" / "mcp_server.py").read_text(encoding="utf-8")
    assert "os.path.abspath" not in mcp_src

    server = mcp_server.create_mcp_server()
    if server is not None:
        tools = asyncio.run(server.list_tools())
        registered_names = {t.name for t in tools}
        assert registered_names == EXPECTED_TOOLS
        for tool in tools:
            assert tool.description and len(tool.description) >= 40
            assert tool.annotations is not None
            input_schema = getattr(tool, "inputSchema", None) or getattr(tool, "input_schema", None) or {}
            props = input_schema.get("properties", {})
            for param_name, prop_schema in props.items():
                assert prop_schema.get("description"), (
                    f"Tool {tool.name!r} parameter {param_name!r} is missing a schema description"
                )

    for spec in mcp_server.TOOL_SPECS:
        assert spec.get("annotations"), f"Tool {spec['name']!r} is missing MCP annotations"
        props = spec["inputSchema"].get("properties", {})
        for param_name, prop_schema in props.items():
            assert prop_schema.get("description"), (
                f"Fallback spec for {spec['name']!r} parameter {param_name!r} missing description"
            )


def test_mcp_tools_end_to_end_invocation(
    tmp_path: Path, bloated_pptx_factory: Callable[[Path, int], Path]
) -> None:
    # 1. get_slide_dsl_schema
    schema = mcp_server.get_slide_dsl_schema()
    assert schema["title"] == "PresentationDSL"
    assert "meta" in schema["properties"]
    assert "slides" in schema["properties"]

    # 2. audit_deck_geometry on colliding deck
    broken = PresentationDSL(
        slides=[
            SlideDSL(
                id="s_mcp",
                elements=[
                    ElementDSL(id="a", left=1.0, top=1.5, width=4.0, height=2.0),
                    ElementDSL(id="b", left=2.0, top=2.0, width=4.0, height=2.0),
                ],
            )
        ]
    )
    audit_res = mcp_server.audit_deck_geometry(dsl_json=broken.to_dict())
    assert audit_res["is_valid"] is False
    assert len(audit_res["slide_reports"]["s_mcp"]["collisions"]) == 1

    # 3. auto_fix_deck_layout repairs collisions and writes optional output file
    fixed_json_path = tmp_path / "fixed_mcp.json"
    fix_res = mcp_server.auto_fix_deck_layout(
        dsl_json=broken.to_json(),
        output_path=str(fixed_json_path),
    )
    assert fix_res["success"] is True
    assert fix_res["is_valid"] is True
    assert fix_res["patches_applied"] >= 1
    assert fixed_json_path.is_file()

    # 4. compile_presentation builds real .pptx from sample_deck.json
    sample_path = REPO_ROOT / "examples" / "sample_deck.json"
    out_pptx = tmp_path / "mcp_compiled.pptx"
    comp_res = mcp_server.compile_presentation(
        output_path=str(out_pptx),
        dsl_path=str(sample_path),
        run_pre_check=True,
        auto_fix=True,
    )
    assert comp_res["success"] is True
    assert comp_res["slide_count"] == 3
    assert out_pptx.is_file()
    prs = Presentation(str(out_pptx))
    assert len(prs.slides) == 3

    # 5. inventory_pptx_media & optimize_pptx_template
    bloated = bloated_pptx_factory(tmp_path / "mcp_bloated.pptx", 512 * 1024)
    inv_res = mcp_server.inventory_pptx_media(str(bloated))
    assert inv_res["success"] is True
    assert inv_res["video_count"] == 1
    assert inv_res["unreferenced_count"] == 1

    slim_pptx = tmp_path / "mcp_slim.pptx"
    opt_res = mcp_server.optimize_pptx_template(
        source_path=str(bloated),
        output_path=str(slim_pptx),
    )
    assert opt_res["success"] is True
    assert opt_res["stub_size_bytes"] == 36
    assert opt_res["saved_pct"] > 80.0
    assert slim_pptx.is_file()
    assert len(Presentation(str(slim_pptx)).slides) == 1

    # 6. render_slides_to_png returns structured error cleanly for nonexistent file
    missing_render = mcp_server.render_slides_to_png(str(tmp_path / "missing.pptx"))
    assert missing_render["success"] is False
    assert "not found" in missing_render["message"].lower()

    # 7. list_themes & list_layout_blueprints
    themes_res = mcp_server.list_themes()
    assert themes_res["success"] is True
    assert themes_res["count"] == 5

    bp_res = mcp_server.list_layout_blueprints()
    assert bp_res["success"] is True
    assert bp_res["count"] == 8

    # 8. compile_markdown_deck (from file path and inline markdown_text)
    md_path = REPO_ROOT / "examples" / "showcase_deck.md"
    md_out = tmp_path / "mcp_showcase.pptx"
    md_res = mcp_server.compile_markdown_deck(
        output_path=str(md_out),
        markdown_path=str(md_path),
        theme="modern_cobalt",
    )
    assert md_res["success"] is True
    assert md_res["slide_count"] == 6
    assert md_out.is_file()

    # 9. lint_pptx_file & inspect_pptx_file on compiled showcase deck
    lint_res = mcp_server.lint_pptx_file(str(md_out))
    assert lint_res["success"] is True
    assert lint_res["is_valid"] is True
    assert lint_res["error_count"] == 0
    assert lint_res["score"] >= 90

    insp_res = mcp_server.inspect_pptx_file(str(md_out))
    assert insp_res["success"] is True
    assert insp_res["slide_count"] == 6
    assert insp_res["aspect_ratio"] == "16:9"

    # 10. fix_pptx_file on a synthetic broken .pptx
    from pptx.util import Inches, Pt

    broken_pptx = tmp_path / "mcp_broken.pptx"
    prs_bad = Presentation()
    prs_bad.slide_width = Inches(13.333)
    prs_bad.slide_height = Inches(7.5)
    s_bad = prs_bad.slides.add_slide(prs_bad.slide_layouts[6])
    oob = s_bad.shapes.add_textbox(Inches(12.0), Inches(6.9), Inches(2.8), Inches(1.0))
    oob.text_frame.paragraphs[0].text = "Edge clipped"
    oob.text_frame.paragraphs[0].font.size = Pt(14)
    prs_bad.save(str(broken_pptx))

    fixed_pptx = tmp_path / "mcp_fixed.pptx"
    fix_pptx_res = mcp_server.fix_pptx_file(
        source_path=str(broken_pptx),
        output_path=str(fixed_pptx),
    )
    assert fix_pptx_res["success"] is True
    assert fix_pptx_res["fixes_count"] >= 1
    assert fix_pptx_res["after_score"] > fix_pptx_res["before_score"]
    assert fixed_pptx.is_file()

    # 11. edit_pptx_deck on compiled showcase deck
    edited_pptx = tmp_path / "mcp_edited.pptx"
    edit_res = mcp_server.edit_pptx_deck(
        source_path=str(md_out),
        output_path=str(edited_pptx),
        operations=[
            {"op": "replace_text", "find": "Nimbus Cloud", "replace": "Stratos Cloud"},
            {"op": "set_notes", "slide_index": 1, "text": "Updated MCP speaker note"},
        ],
    )
    assert edit_res["success"] is True
    assert edit_res["operations_applied"] == 2
    assert edit_res["lint_is_valid"] is True
    assert edited_pptx.is_file()

    # 12. hydrate_pptx_template on a corporate template
    tpl_pptx = tmp_path / "mcp_corp_tpl.pptx"
    prs_tpl = Presentation()
    s_tpl = prs_tpl.slides.add_slide(prs_tpl.slide_layouts[0])
    s_tpl.shapes.title.text = "Review for {{client}}"
    prs_tpl.save(str(tpl_pptx))

    hydrated_pptx = tmp_path / "mcp_hydrated.pptx"
    hyd_res = mcp_server.hydrate_pptx_template(
        template_path=str(tpl_pptx),
        output_path=str(hydrated_pptx),
        hydration_spec={
            "global_tags": {"client": "Acme Robotics"},
            "slides": [
                {
                    "layout": "Title and Content",
                    "title": "Q4 Highlights",
                    "body": ["Revenue up **32%**", "Zero Sev-1 outages"],
                }
            ],
        },
    )
    assert hyd_res["success"] is True
    assert hyd_res["tags_replaced"] >= 1
    assert hyd_res["slides_created"] == 1
    assert hyd_res["total_slides"] == 2
    assert hyd_res["lint_is_valid"] is True
    assert hydrated_pptx.is_file()


def test_jsonrpc_stdio_newline_and_content_length_framing() -> None:
    # A. Newline-delimited JSON-RPC 2.0 framing
    requests_ndjson = "\n".join(
        [
            json.dumps(
                {
                    "jsonrpc": "2.0",
                    "id": 1,
                    "method": "initialize",
                    "params": {"protocolVersion": "2024-11-05"},
                }
            ),
            json.dumps({"jsonrpc": "2.0", "method": "notifications/initialized"}),
            json.dumps({"jsonrpc": "2.0", "id": 2, "method": "tools/list"}),
            json.dumps(
                {
                    "jsonrpc": "2.0",
                    "id": 3,
                    "method": "tools/call",
                    "params": {"name": "get_slide_dsl_schema", "arguments": {}},
                }
            ),
            json.dumps({"jsonrpc": "2.0", "id": 4, "method": "unknown/method"}),
        ]
    ) + "\n"

    out_buf = io.StringIO()
    mcp_server.run_stdio_fallback(stdin=io.StringIO(requests_ndjson), stdout=out_buf)
    lines = [ln for ln in out_buf.getvalue().splitlines() if ln.strip()]
    # Notification produces no response -> 4 responses total
    assert len(lines) == 4
    responses = [json.loads(ln) for ln in lines]

    assert responses[0]["id"] == 1
    assert responses[0]["result"]["serverInfo"]["name"] == "pptx-pro"
    assert responses[0]["result"]["serverInfo"]["version"] == mcp_server.__version__
    assert responses[1]["id"] == 2
    assert {t["name"] for t in responses[1]["result"]["tools"]} == EXPECTED_TOOLS
    assert responses[2]["id"] == 3
    assert responses[2]["result"]["isError"] is False
    assert responses[2]["result"]["structuredContent"]["title"] == "PresentationDSL"
    assert responses[3]["id"] == 4
    assert responses[3]["error"]["code"] == -32601

    # B. LSP-style Content-Length framing
    req_body = json.dumps({"jsonrpc": "2.0", "id": 9, "method": "ping"})
    framed_in = f"Content-Length: {len(req_body.encode('utf-8'))}\r\n\r\n{req_body}"
    framed_out = io.StringIO()
    mcp_server.run_stdio_fallback(stdin=io.StringIO(framed_in), stdout=framed_out)
    raw_out = framed_out.getvalue()
    assert raw_out.startswith("Content-Length: ")
    header, body = raw_out.split("\r\n\r\n", 1)
    declared_len = int(header.split(":", 1)[1].strip())
    assert declared_len == len(body.encode("utf-8"))
    parsed = json.loads(body)
    assert parsed == {"jsonrpc": "2.0", "id": 9, "result": {}}


def test_mcp_server_subprocess_fallback_stdio(tmp_path: Path) -> None:
    sample_path = REPO_ROOT / "examples" / "sample_deck.json"
    showcase_md = REPO_ROOT / "examples" / "showcase_deck.md"
    out_pptx = tmp_path / "stdio_subproc.pptx"
    md_pptx = tmp_path / "stdio_md.pptx"

    stdin_payload = "\n".join(
        [
            json.dumps({"jsonrpc": "2.0", "id": 1, "method": "tools/list"}),
            json.dumps(
                {
                    "jsonrpc": "2.0",
                    "id": 2,
                    "method": "tools/call",
                    "params": {
                        "name": "audit_deck_geometry",
                        "arguments": {"dsl_path": str(sample_path)},
                    },
                }
            ),
            json.dumps(
                {
                    "jsonrpc": "2.0",
                    "id": 3,
                    "method": "tools/call",
                    "params": {
                        "name": "compile_presentation",
                        "arguments": {
                            "dsl_path": str(sample_path),
                            "output_path": str(out_pptx),
                        },
                    },
                }
            ),
            json.dumps(
                {
                    "jsonrpc": "2.0",
                    "id": 4,
                    "method": "tools/call",
                    "params": {"name": "list_themes", "arguments": {}},
                }
            ),
            json.dumps(
                {
                    "jsonrpc": "2.0",
                    "id": 5,
                    "method": "tools/call",
                    "params": {"name": "list_layout_blueprints", "arguments": {}},
                }
            ),
            json.dumps(
                {
                    "jsonrpc": "2.0",
                    "id": 6,
                    "method": "tools/call",
                    "params": {
                        "name": "compile_markdown_deck",
                        "arguments": {
                            "markdown_path": str(showcase_md),
                            "output_path": str(md_pptx),
                        },
                    },
                }
            ),
            json.dumps(
                {
                    "jsonrpc": "2.0",
                    "id": 7,
                    "method": "tools/call",
                    "params": {
                        "name": "lint_pptx_file",
                        "arguments": {"pptx_path": str(md_pptx)},
                    },
                }
            ),
            json.dumps(
                {
                    "jsonrpc": "2.0",
                    "id": 8,
                    "method": "tools/call",
                    "params": {
                        "name": "inspect_pptx_file",
                        "arguments": {"pptx_path": str(md_pptx)},
                    },
                }
            ),
        ]
    ) + "\n"

    proc = subprocess.run(
        [sys.executable, "-m", "pptx_pro.mcp_server", "--fallback"],
        input=stdin_payload,
        capture_output=True,
        text=True,
        timeout=60,
        **_hidden_subprocess_kwargs(),
    )
    assert proc.returncode == 0, proc.stderr
    lines = [ln for ln in proc.stdout.splitlines() if ln.strip()]
    assert len(lines) == 8

    (
        resp_list,
        resp_audit,
        resp_compile,
        resp_themes,
        resp_bps,
        resp_md,
        resp_lint,
        resp_insp,
    ) = (json.loads(ln) for ln in lines)
    assert {t["name"] for t in resp_list["result"]["tools"]} == EXPECTED_TOOLS
    assert resp_audit["result"]["structuredContent"]["is_valid"] is True
    assert resp_compile["result"]["structuredContent"]["success"] is True
    assert resp_themes["result"]["structuredContent"]["count"] == 5
    assert resp_bps["result"]["structuredContent"]["count"] == 8
    assert resp_md["result"]["structuredContent"]["success"] is True
    assert resp_md["result"]["structuredContent"]["slide_count"] == 6
    assert resp_lint["result"]["structuredContent"]["is_valid"] is True
    assert resp_insp["result"]["structuredContent"]["slide_count"] == 6
    assert out_pptx.is_file()
    assert md_pptx.is_file()
    assert len(Presentation(str(out_pptx)).slides) == 3
    assert len(Presentation(str(md_pptx)).slides) == 6


def test_mcp_server_sdk_call_tool_if_installed() -> None:
    server = mcp_server.create_mcp_server()
    if server is None:
        pytest.skip("Optional 'mcp' SDK not installed")

    tools = asyncio.run(server.list_tools())
    assert {t.name for t in tools} == EXPECTED_TOOLS

    for tool_name in ("get_slide_dsl_schema", "list_themes", "list_layout_blueprints"):
        result = asyncio.run(server.call_tool(tool_name, {}))
        assert result is not None
