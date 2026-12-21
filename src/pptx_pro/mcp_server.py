"""
mcp_server.py - Model Context Protocol (MCP) server for pptx-pro.

Exposes 7 focused PowerPoint engineering tools returning structured JSON:
  1. get_slide_dsl_schema
  2. audit_deck_geometry
  3. auto_fix_deck_layout
  4. compile_presentation
  5. optimize_pptx_template
  6. inventory_pptx_media
  7. render_slides_to_png

Runtime support:
  - Uses the official MCP Python SDK (`mcp.server.fastmcp.FastMCP` on mcp 1.x or
    `mcp.server.mcpserver.MCPServer` on mcp 2.x) when `mcp` is installed.
  - Includes a zero-dependency pure-Python stdlib JSON-RPC 2.0 stdio fallback so
    `pptx-pro-mcp` runs cleanly even without optional extras installed.
"""

import argparse
import json
import os
import sys
from typing import Any, Callable, Dict, List, Optional, TextIO, Tuple, Union

from . import __version__
from .compiler import compile_presentation_dsl
from .dsl import PresentationDSL, export_json_schema
from .geometry import DeterministicGeometricAuditor
from .patcher import auto_resolve_violations
from .renderer import render_presentation
from .template_optimizer import inventory_template_media, optimize_template

SERVER_NAME = "pptx-pro"
PROTOCOL_VERSION = "2024-11-05"
SERVER_INSTRUCTIONS = (
    "Deterministic PowerPoint engineering workflow: "
    "1) Inspect PresentationDSL JSON Schema with get_slide_dsl_schema. "
    "2) Validate slide geometry with audit_deck_geometry. "
    "3) Auto-repair collisions/margins/overflows with auto_fix_deck_layout. "
    "4) Build .pptx with compile_presentation. "
    "5) Optionally render previews via render_slides_to_png or shrink heavy templates "
    "via inventory_pptx_media and optimize_pptx_template."
)


def _load_dsl(
    dsl_json: Optional[Union[str, Dict[str, Any]]] = None,
    dsl_path: Optional[str] = None,
) -> PresentationDSL:
    """Load and validate a PresentationDSL from a dict, JSON string, or file path."""
    if dsl_json is not None:
        if isinstance(dsl_json, dict):
            return PresentationDSL.from_dict(dsl_json)
        if isinstance(dsl_json, str):
            stripped = dsl_json.strip()
            if stripped.startswith("{"):
                return PresentationDSL.from_json(stripped)
            if os.path.isfile(stripped):
                with open(stripped, "r", encoding="utf-8") as f:
                    return PresentationDSL.from_json(f.read())
            return PresentationDSL.from_json(stripped)
        raise TypeError(f"dsl_json must be a JSON string or dict, got {type(dsl_json).__name__}")

    if dsl_path:
        abs_path = os.path.abspath(dsl_path)
        if not os.path.isfile(abs_path):
            raise FileNotFoundError(f"DSL file not found: {abs_path}")
        with open(abs_path, "r", encoding="utf-8") as f:
            return PresentationDSL.from_json(f.read())

    raise ValueError("Provide either 'dsl_json' (JSON string or dict) or 'dsl_path' (file path).")


def get_slide_dsl_schema() -> Dict[str, Any]:
    """Return the complete Pydantic v2 JSON Schema for PresentationDSL."""
    return export_json_schema()


def audit_deck_geometry(
    dsl_json: Optional[Union[str, Dict[str, Any]]] = None,
    dsl_path: Optional[str] = None,
    use_font_metrics: bool = True,
    margin_left: float = 0.5,
    margin_right: float = 0.5,
    margin_top: float = 0.5,
    margin_bottom: float = 0.5,
) -> Dict[str, Any]:
    """Run Stage A deterministic AABB collision, margin, Pillow text-overflow, whitespace, and balance audit."""
    dsl = _load_dsl(dsl_json=dsl_json, dsl_path=dsl_path)
    auditor = DeterministicGeometricAuditor(
        margin_left=margin_left,
        margin_right=margin_right,
        margin_top=margin_top,
        margin_bottom=margin_bottom,
        use_font_metrics=use_font_metrics,
    )
    report = auditor.audit_presentation(dsl)
    return report.to_dict()


def auto_fix_deck_layout(
    dsl_json: Optional[Union[str, Dict[str, Any]]] = None,
    dsl_path: Optional[str] = None,
    output_path: Optional[str] = None,
    max_iterations: int = 5,
    use_font_metrics: bool = True,
) -> Dict[str, Any]:
    """Run the closed-loop parametric patcher until collisions, margin breaches, and text overflows are resolved."""
    dsl = _load_dsl(dsl_json=dsl_json, dsl_path=dsl_path)
    auditor = DeterministicGeometricAuditor(use_font_metrics=use_font_metrics)
    fixed_dsl, applied_patches, is_valid = auto_resolve_violations(
        dsl,
        max_iterations=max_iterations,
        auditor=auditor,
    )

    saved_path: Optional[str] = None
    if output_path:
        saved_path = os.path.abspath(output_path)
        parent = os.path.dirname(saved_path)
        if parent:
            os.makedirs(parent, exist_ok=True)
        with open(saved_path, "w", encoding="utf-8") as f:
            f.write(fixed_dsl.to_json())

    return {
        "success": True,
        "is_valid": is_valid,
        "patches_applied": len(applied_patches),
        "patches": applied_patches,
        "output_path": saved_path,
        "fixed_dsl": fixed_dsl.to_dict(),
    }


def compile_presentation(
    output_path: str,
    dsl_json: Optional[Union[str, Dict[str, Any]]] = None,
    dsl_path: Optional[str] = None,
    run_pre_check: bool = True,
    auto_fix: bool = True,
    export_pdf: bool = False,
    export_png: bool = False,
    png_dir: Optional[str] = None,
    renderer_backend: str = "auto",
) -> Dict[str, Any]:
    """Compile a PresentationDSL specification into a 16:9 .pptx deck with 300-DPI Matplotlib charts."""
    dsl = _load_dsl(dsl_json=dsl_json, dsl_path=dsl_path)
    abs_output = os.path.abspath(output_path)
    ok, msg = compile_presentation_dsl(
        spec=dsl,
        output_pptx_path=abs_output,
        export_pdf=export_pdf,
        export_png=export_png,
        png_dir=png_dir,
        run_pre_check=run_pre_check,
        auto_fix=auto_fix,
        renderer_backend=renderer_backend,
    )
    return {
        "success": ok,
        "output_path": abs_output,
        "slide_count": len(dsl.slides),
        "title": dsl.meta.title,
        "message": msg,
    }


def optimize_pptx_template(
    source_path: str,
    output_path: str,
    strip_videos: bool = True,
    strip_unreferenced: bool = True,
    video_strategy: str = "stub",
) -> Dict[str, Any]:
    """Replace heavy embedded videos with valid 36-byte ISO MP4 stubs and purge unreferenced media assets."""
    result = optimize_template(
        source_pptx=source_path,
        output_pptx=output_path,
        strip_videos=strip_videos,
        strip_unreferenced=strip_unreferenced,
        video_strategy=video_strategy,
    )
    return {"success": True, **result}


def inventory_pptx_media(pptx_path: str) -> Dict[str, Any]:
    """Audit all embedded media files, video sizes, and .rels references inside a .pptx archive."""
    inv = inventory_template_media(pptx_path)
    return {
        "success": True,
        "pptx_path": os.path.abspath(pptx_path),
        **inv.to_dict(),
    }


def render_slides_to_png(
    pptx_path: str,
    output_dir: Optional[str] = None,
    pdf_path: Optional[str] = None,
    backend: str = "auto",
    dpi: int = 150,
    width: int = 1920,
    height: int = 1080,
) -> Dict[str, Any]:
    """Render .pptx slides to PNG images (and/or PDF) via LibreOffice + PyMuPDF or Windows PowerPoint COM."""
    abs_pptx = os.path.abspath(pptx_path)
    target_dir = output_dir
    if not target_dir and not pdf_path:
        target_dir = f"{os.path.splitext(abs_pptx)[0]}_slides"

    res = render_presentation(
        pptx_path=abs_pptx,
        out_pdf_path=pdf_path,
        out_png_dir=target_dir,
        backend=backend,
        dpi=dpi,
        width=width,
        height=height,
    )
    return res.to_dict()


TOOL_SPECS: List[Dict[str, Any]] = [
    {
        "name": "get_slide_dsl_schema",
        "description": (
            "Return the complete Pydantic v2 JSON Schema for PresentationDSL "
            "(slides, themes, KPI rows, charts, tables, textboxes, split columns)."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {},
            "additionalProperties": False,
        },
        "handler": get_slide_dsl_schema,
    },
    {
        "name": "audit_deck_geometry",
        "description": (
            "Run Stage A deterministic geometric auditing on a PresentationDSL spec: "
            "AABB element collisions (with IoU), 4-edge safe margin breaches, Pillow "
            "font-metrics text overflow, whitespace ratio, and visual balance."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "dsl_json": {
                    "description": "PresentationDSL as a JSON string or JSON object.",
                    "anyOf": [{"type": "string"}, {"type": "object"}],
                },
                "dsl_path": {
                    "type": "string",
                    "description": "Path to a PresentationDSL JSON file on disk.",
                },
                "use_font_metrics": {
                    "type": "boolean",
                    "default": True,
                    "description": "Use Pillow TrueType glyph metrics when available.",
                },
                "margin_left": {"type": "number", "default": 0.5},
                "margin_right": {"type": "number", "default": 0.5},
                "margin_top": {"type": "number", "default": 0.5},
                "margin_bottom": {"type": "number", "default": 0.5},
            },
        },
        "handler": audit_deck_geometry,
    },
    {
        "name": "auto_fix_deck_layout",
        "description": (
            "Run the closed-loop parametric layout patcher to automatically resolve "
            "element collisions, safe-margin breaches, and text overflows."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "dsl_json": {
                    "description": "PresentationDSL as a JSON string or JSON object.",
                    "anyOf": [{"type": "string"}, {"type": "object"}],
                },
                "dsl_path": {
                    "type": "string",
                    "description": "Path to a PresentationDSL JSON file on disk.",
                },
                "output_path": {
                    "type": "string",
                    "description": "Optional output path to save the repaired DSL JSON.",
                },
                "max_iterations": {
                    "type": "integer",
                    "default": 5,
                    "minimum": 1,
                    "description": "Maximum solver iterations (default: 5).",
                },
                "use_font_metrics": {
                    "type": "boolean",
                    "default": True,
                    "description": "Use Pillow TrueType glyph metrics when available.",
                },
            },
        },
        "handler": auto_fix_deck_layout,
    },
    {
        "name": "compile_presentation",
        "description": (
            "Compile a PresentationDSL specification into a production 16:9 .pptx file "
            "with KPI cards, 300-DPI Matplotlib charts, styled tables, and optional PDF/PNG exports."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "output_path": {
                    "type": "string",
                    "description": "Destination .pptx file path.",
                },
                "dsl_json": {
                    "description": "PresentationDSL as a JSON string or JSON object.",
                    "anyOf": [{"type": "string"}, {"type": "object"}],
                },
                "dsl_path": {
                    "type": "string",
                    "description": "Path to a PresentationDSL JSON file on disk.",
                },
                "run_pre_check": {
                    "type": "boolean",
                    "default": True,
                    "description": "Run Stage A deterministic geometry pre-check before compiling.",
                },
                "auto_fix": {
                    "type": "boolean",
                    "default": True,
                    "description": "Automatically repair Stage A violations before compiling.",
                },
                "export_pdf": {
                    "type": "boolean",
                    "default": False,
                    "description": "Also export vector PDF after compilation.",
                },
                "export_png": {
                    "type": "boolean",
                    "default": False,
                    "description": "Also render slide PNG previews after compilation.",
                },
                "png_dir": {
                    "type": "string",
                    "description": "Optional directory for rendered slide PNGs.",
                },
                "renderer_backend": {
                    "type": "string",
                    "enum": ["auto", "libreoffice", "com"],
                    "default": "auto",
                },
            },
            "required": ["output_path"],
        },
        "handler": compile_presentation,
    },
    {
        "name": "optimize_pptx_template",
        "description": (
            "Shrink heavy PowerPoint templates by replacing embedded videos with valid "
            "36-byte ISO/IEC 14496-12 MP4 stubs and purging unreferenced media assets "
            "while preserving 100% layout and XML integrity."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "source_path": {
                    "type": "string",
                    "description": "Source .pptx template file path.",
                },
                "output_path": {
                    "type": "string",
                    "description": "Output optimized .pptx file path.",
                },
                "strip_videos": {
                    "type": "boolean",
                    "default": True,
                    "description": "Stub or remove embedded video media files.",
                },
                "strip_unreferenced": {
                    "type": "boolean",
                    "default": True,
                    "description": "Remove orphaned media files not referenced in .rels.",
                },
                "video_strategy": {
                    "type": "string",
                    "enum": ["stub", "remove"],
                    "default": "stub",
                    "description": "'stub' replaces videos with 36-byte ISO MP4 stubs; 'remove' deletes them.",
                },
            },
            "required": ["source_path", "output_path"],
        },
        "handler": optimize_pptx_template,
    },
    {
        "name": "inventory_pptx_media",
        "description": (
            "Inspect all embedded media files inside a .pptx archive, reporting sizes, "
            "video assets, and relationship cross-references."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "pptx_path": {
                    "type": "string",
                    "description": "Path to the .pptx file to inspect.",
                },
            },
            "required": ["pptx_path"],
        },
        "handler": inventory_pptx_media,
    },
    {
        "name": "render_slides_to_png",
        "description": (
            "Render .pptx slides to PNG images (and optionally PDF) using LibreOffice "
            "headless + PyMuPDF cross-platform or Windows PowerPoint COM."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "pptx_path": {
                    "type": "string",
                    "description": "Source .pptx file path.",
                },
                "output_dir": {
                    "type": "string",
                    "description": "Destination folder for rendered PNG slides.",
                },
                "pdf_path": {
                    "type": "string",
                    "description": "Optional output PDF file path.",
                },
                "backend": {
                    "type": "string",
                    "enum": ["auto", "libreoffice", "com"],
                    "default": "auto",
                    "description": "Rendering backend selection.",
                },
                "dpi": {
                    "type": "integer",
                    "default": 150,
                    "description": "Rasterization DPI for LibreOffice + PyMuPDF.",
                },
                "width": {
                    "type": "integer",
                    "default": 1920,
                    "description": "Output PNG width for Windows PowerPoint COM.",
                },
                "height": {
                    "type": "integer",
                    "default": 1080,
                    "description": "Output PNG height for Windows PowerPoint COM.",
                },
            },
            "required": ["pptx_path"],
        },
        "handler": render_slides_to_png,
    },
]

TOOL_HANDLERS: Dict[str, Callable[..., Dict[str, Any]]] = {
    spec["name"]: spec["handler"] for spec in TOOL_SPECS
}


def _import_mcp_server_class() -> Tuple[Optional[Any], str]:
    """Return (FastMCP/MCPServer class, backend_label) if the official `mcp` SDK is installed."""
    try:
        from mcp.server.fastmcp import FastMCP  # type: ignore[import-not-found]

        return FastMCP, "fastmcp"
    except ImportError:
        pass

    try:
        from mcp.server.mcpserver import MCPServer  # type: ignore[import-not-found]

        return MCPServer, "mcpserver"
    except ImportError:
        return None, "stdlib-jsonrpc"


def create_mcp_server() -> Optional[Any]:
    """Build and return an official MCP SDK server (`FastMCP` or `MCPServer`) if installed."""
    server_cls, _ = _import_mcp_server_class()
    if server_cls is None:
        return None

    server = server_cls(SERVER_NAME, instructions=SERVER_INSTRUCTIONS)
    for spec in TOOL_SPECS:
        server.tool(name=spec["name"], description=spec["description"])(spec["handler"])
    return server


def _jsonrpc_result(req_id: Any, result: Any) -> Dict[str, Any]:
    return {"jsonrpc": "2.0", "id": req_id, "result": result}


def _jsonrpc_error(
    req_id: Any,
    code: int,
    message: str,
    data: Optional[Any] = None,
) -> Dict[str, Any]:
    err: Dict[str, Any] = {"code": code, "message": message}
    if data is not None:
        err["data"] = data
    return {"jsonrpc": "2.0", "id": req_id, "error": err}


def handle_jsonrpc_request(request: Dict[str, Any]) -> Optional[Dict[str, Any]]:
    """
    Dispatch a single JSON-RPC 2.0 MCP message and return the response dict,
    or None for notifications (requests without an `id`).
    """
    if not isinstance(request, dict):
        return _jsonrpc_error(None, -32600, "Invalid Request: expected a JSON object.")

    req_id = request.get("id")
    is_notification = "id" not in request
    method = request.get("method")
    params = request.get("params") or {}

    if not isinstance(method, str):
        if is_notification:
            return None
        return _jsonrpc_error(req_id, -32600, "Invalid Request: missing string 'method'.")

    if method == "initialize":
        client_version = (
            params.get("protocolVersion") if isinstance(params, dict) else None
        ) or PROTOCOL_VERSION
        return _jsonrpc_result(
            req_id,
            {
                "protocolVersion": client_version,
                "capabilities": {"tools": {"listChanged": False}},
                "serverInfo": {"name": SERVER_NAME, "version": __version__},
                "instructions": SERVER_INSTRUCTIONS,
            },
        )

    if method in ("notifications/initialized", "notifications/cancelled", "initialized"):
        return None

    if method == "ping":
        return None if is_notification else _jsonrpc_result(req_id, {})

    if method == "tools/list":
        tools_payload = [
            {
                "name": spec["name"],
                "description": spec["description"],
                "inputSchema": spec["inputSchema"],
            }
            for spec in TOOL_SPECS
        ]
        return None if is_notification else _jsonrpc_result(req_id, {"tools": tools_payload})

    if method == "tools/call":
        if not isinstance(params, dict):
            return _jsonrpc_error(req_id, -32602, "Invalid params: expected an object.")
        tool_name = params.get("name")
        arguments = params.get("arguments") or {}

        if not isinstance(tool_name, str) or tool_name not in TOOL_HANDLERS:
            return _jsonrpc_error(req_id, -32602, f"Unknown tool: {tool_name!r}")
        if not isinstance(arguments, dict):
            return _jsonrpc_error(req_id, -32602, "Tool 'arguments' must be a JSON object.")

        handler = TOOL_HANDLERS[tool_name]
        try:
            result = handler(**arguments)
            payload = {
                "content": [{"type": "text", "text": json.dumps(result, indent=2)}],
                "structuredContent": result,
                "isError": False,
            }
        except Exception as exc:
            err_payload = {
                "success": False,
                "error": str(exc),
                "error_type": type(exc).__name__,
            }
            payload = {
                "content": [{"type": "text", "text": json.dumps(err_payload, indent=2)}],
                "structuredContent": err_payload,
                "isError": True,
            }
        return None if is_notification else _jsonrpc_result(req_id, payload)

    if is_notification:
        return None
    return _jsonrpc_error(req_id, -32601, f"Method not found: {method}")


class StdioJsonRpcServer:
    """
    Zero-dependency pure-Python JSON-RPC 2.0 MCP stdio server.

    Supports both standard MCP newline-delimited JSON messages and LSP-style
    `Content-Length:` framed streams, responding in the matching format.
    """

    def __init__(
        self,
        stdin: Optional[TextIO] = None,
        stdout: Optional[TextIO] = None,
    ) -> None:
        self.stdin: TextIO = stdin if stdin is not None else sys.stdin
        self.stdout: TextIO = stdout if stdout is not None else sys.stdout

    def _read_message(self) -> Tuple[Optional[str], bool]:
        """Read one JSON-RPC message; returns (raw_json_str, used_content_length_framing)."""
        while True:
            line = self.stdin.readline()
            if line == "":
                return None, False
            stripped = line.strip()
            if not stripped:
                continue

            if stripped.lower().startswith("content-length:"):
                try:
                    length = int(stripped.split(":", 1)[1].strip())
                except ValueError:
                    return stripped, False
                # Consume remaining headers up to the blank separator line.
                while True:
                    hdr = self.stdin.readline()
                    if hdr in ("", "\r\n", "\n"):
                        break
                body = self.stdin.read(length)
                return body, True

            return stripped, False

    def _write_message(
        self,
        payload: Union[Dict[str, Any], List[Dict[str, Any]]],
        content_length: bool,
    ) -> None:
        encoded = json.dumps(payload, separators=(",", ":"))
        if content_length:
            byte_len = len(encoded.encode("utf-8"))
            self.stdout.write(f"Content-Length: {byte_len}\r\n\r\n{encoded}")
        else:
            self.stdout.write(encoded + "\n")
        self.stdout.flush()

    def serve(self) -> None:
        """Process incoming JSON-RPC 2.0 requests until EOF."""
        while True:
            raw, use_cl = self._read_message()
            if raw is None:
                break
            try:
                msg = json.loads(raw)
            except json.JSONDecodeError as exc:
                self._write_message(
                    _jsonrpc_error(None, -32700, f"Parse error: {exc}"),
                    content_length=use_cl,
                )
                continue

            if isinstance(msg, list):
                responses = [
                    resp for item in msg if (resp := handle_jsonrpc_request(item)) is not None
                ]
                if responses:
                    self._write_message(responses, content_length=use_cl)
                continue

            response = handle_jsonrpc_request(msg)
            if response is not None:
                self._write_message(response, content_length=use_cl)


def run_stdio_fallback(
    stdin: Optional[TextIO] = None,
    stdout: Optional[TextIO] = None,
) -> None:
    """Run the built-in pure-Python stdlib JSON-RPC 2.0 stdio server."""
    StdioJsonRpcServer(stdin=stdin, stdout=stdout).serve()


def _build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="pptx-pro-mcp",
        description="MCP server for pptx-pro (FastMCP/MCPServer with stdlib JSON-RPC 2.0 fallback).",
    )
    parser.add_argument(
        "--version",
        action="version",
        version=f"pptx-pro-mcp {__version__}",
    )
    parser.add_argument(
        "--transport",
        default="stdio",
        choices=["stdio", "sse", "streamable-http"],
        help="MCP transport protocol (default: stdio).",
    )
    parser.add_argument(
        "--fallback",
        "--stdio-fallback",
        dest="force_fallback",
        action="store_true",
        help="Force the pure-Python stdlib JSON-RPC 2.0 stdio transport.",
    )
    return parser


def main(argv: Optional[List[str]] = None) -> int:
    """Entry point for the `pptx-pro-mcp` console script."""
    args = _build_arg_parser().parse_args(argv)

    if not args.force_fallback:
        server = create_mcp_server()
        if server is not None:
            server.run(transport=args.transport)
            return 0
        if args.transport != "stdio":
            sys.stderr.write(
                "Error: non-stdio transports require the optional 'mcp' package "
                "(pip install 'pptx-pro[mcp]').\n"
            )
            return 1

    run_stdio_fallback()
    return 0


if __name__ == "__main__":
    sys.exit(main())
