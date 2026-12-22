# MCP Setup Guide for `pptx-pro`

`pptx-pro` ships a native, path-sandboxed 15-tool Model Context Protocol (MCP) server (`pptx-pro-mcp`) over **stdio**. It automatically uses the official MCP Python SDK (`mcp.server.fastmcp.FastMCP` on `mcp` 1.x or `mcp.server.mcpserver.MCPServer` on `mcp` 2.x) when the `mcp` extra is installed (`pptx-pro[mcp]`) and falls back to a built-in pure-Python stdlib JSON-RPC 2.0 stdio transport when running with zero optional extras.

---

## Prerequisites

- **Recommended (zero local venv required):** [`uv`](https://docs.astral.sh/uv/) (`uvx`) with Python 3.10+
- **Alternative (local install):**
  ```bash
  pip install "pptx-pro[mcp]"
  # or minimal core install (uses built-in JSON-RPC 2.0 stdio fallback):
  pip install pptx-pro
  ```
- **Optional environment variables & security flags:**
  - `PPTX_PRO_ALLOWED_ROOTS` (or repeatable CLI `--allowed-root <dir>`): OS `os.pathsep`-delimited (`:` on Linux/macOS, `;` on Windows) list of allowed root directories for MCP file access. Defaults safely to `[cwd, tempdir]` to block path-traversal and symlink escapes. Pass `*` only if you explicitly want unrestricted local filesystem access.
  - `GEMINI_API_KEY` (or `GOOGLE_API_KEY`): Enables Stage B Vision-Language aesthetic auditing. Omit to run 100% locally with deterministic geometry auditing, universal `.pptx` linting, and offline heuristic scoring.

---

## Client Configuration Snippets

### 1. Claude Code

**One-command CLI setup:**
```bash
claude mcp add pptx-pro -- uvx --from "pptx-pro[mcp]" pptx-pro-mcp
```

**Or install as a full Claude Code Plugin (bundles both `skills/pptx-pro` and `pptx-pro-mcp`):**
```bash
/plugin marketplace add UxmanX/pptx-pro
/plugin install pptx-pro@uxmanx-pptx-pro
```

**Or project-scoped `.mcp.json`:**
```json
{
  "mcpServers": {
    "pptx-pro": {
      "command": "uvx",
      "args": ["--from", "pptx-pro[mcp]", "pptx-pro-mcp"]
    }
  }
}
```

---

### 2. Claude Desktop

Add to your `claude_desktop_config.json`:
- **macOS:** `~/Library/Application Support/Claude/claude_desktop_config.json`
- **Windows:** `%APPDATA%\Claude\claude_desktop_config.json`

```json
{
  "mcpServers": {
    "pptx-pro": {
      "command": "uvx",
      "args": ["--from", "pptx-pro[mcp]", "pptx-pro-mcp"],
      "env": {
        "GEMINI_API_KEY": ""
      }
    }
  }
}
```

---

### 3. Cursor

Add to `.cursor/mcp.json` (project) or `~/.cursor/mcp.json` (global):

```json
{
  "mcpServers": {
    "pptx-pro": {
      "command": "uvx",
      "args": ["--from", "pptx-pro[mcp]", "pptx-pro-mcp"]
    }
  }
}
```

---

### 4. VS Code (GitHub Copilot MCP)

Add to `.vscode/mcp.json` in your workspace (or user MCP settings):

```json
{
  "servers": {
    "pptx-pro": {
      "type": "stdio",
      "command": "uvx",
      "args": ["--from", "pptx-pro[mcp]", "pptx-pro-mcp"]
    }
  }
}
```

---

### 5. Windsurf

Add to `~/.codeium/windsurf/mcp_config.json`:

```json
{
  "mcpServers": {
    "pptx-pro": {
      "command": "uvx",
      "args": ["--from", "pptx-pro[mcp]", "pptx-pro-mcp"]
    }
  }
}
```

---

### 6. Antigravity

Add to your Antigravity `mcp_config.json`:

```json
{
  "mcpServers": {
    "pptx-pro": {
      "command": "uvx",
      "args": ["--from", "pptx-pro[mcp]", "pptx-pro-mcp"]
    }
  }
}
```

---

### 7. Hermes Agent

Add to `~/.hermes/config.yaml`:

```yaml
mcp_servers:
  pptx-pro:
    command: "uvx"
    args:
      - "--from"
      - "pptx-pro[mcp]"
      - "pptx-pro-mcp"
    env:
      GEMINI_API_KEY: ""
```

Or register via the Hermes CLI:

```bash
hermes mcp add pptx-pro \
  --command "uvx" \
  --args "--from" "pptx-pro[mcp]" "pptx-pro-mcp"
```

---

## Using a Local Python Environment Instead of `uvx`

If you installed `pptx-pro` into a local virtual environment (or prefer not to use `uvx`), replace `"command"` and `"args"` with the direct console script:

```json
{
  "mcpServers": {
    "pptx-pro": {
      "command": "pptx-pro-mcp",
      "args": []
    }
  }
}
```

Or invoke via Python module:

```json
{
  "mcpServers": {
    "pptx-pro": {
      "command": "python",
      "args": ["-m", "pptx_pro.mcp_server"]
    }
  }
}
```

---

## Exposed MCP Tools (15 Sandboxed Tools)

Every tool validates all file/directory arguments against the allowed-root sandbox and returns structured JSON suitable for direct agent consumption:

| Tool | Purpose |
| --- | --- |
| `lint_pptx_file` | Lints *any* existing `.pptx` or `.potx` deck for OOXML ZIP/XML integrity, dangling `.rels` targets, orphaned/oversized media, AABB shape collisions, out-of-bounds shapes, Pillow text overflow, font sprawl, tiny text, and WCAG 2.1 contrast (returns 0–100 score and A–F grade). |
| `inspect_pptx_file` | Extracts structured slides, dimensions, master layouts with native placeholder maps, `{{tag}}` tokens, shape coordinates, text, tables, native chart metadata, speaker notes, detected font families, theme colors/fonts, and media inventory from any `.pptx`/`.potx`. |
| `fix_pptx_file` | Directly repairs out-of-bounds shapes and overflowing text frames on an existing `.pptx` file and reports before/after lint scores and fixes applied. |
| `edit_pptx_deck` | Applies an atomic batch of 10 edit operations (`replace_text`, `set_shape_text`, `set_notes`, `update_table_cell`, `update_chart_data`, `add_element`, `add_slide`, `duplicate_slide`, `delete_slide`, `reorder_slides`) to any existing `.pptx`/`.potx` while preserving formatting and OOXML `.rels` integrity. |
| `hydrate_pptx_template` | Hydrates a corporate `.potx` or `.pptx` master template (with transparent in-memory `.potx` normalization), filling native placeholders, replacing `{{tag}}` tokens across split XML runs, and preserving 100% of masters, logos, fonts, and theme colors. |
| `compile_markdown_deck` | Compiles a structured Markdown string or `.md` file directly into a collision-free 16:9 `.pptx` deck with semantic blueprints, curated themes, native editable charts, rich text, speaker notes, and optional corporate template inheritance. |
| `list_layout_blueprints` | Returns metadata, content fields, and example payloads for all 8 zero-coordinate 16:9 golden-ratio semantic layout blueprints. |
| `list_themes` | Returns metadata and complete color/font tokens for all 5 WCAG-AA-verified curated themes (`modern_cobalt`, `midnight_dark`, `emerald_exec`, `warm_editorial`, `minimal_mono`). |
| `get_slide_dsl_schema` | Returns the complete Pydantic v2 JSON Schema for `PresentationDSL` so agents generate valid custom slide specs on the first attempt. |
| `audit_deck_geometry` | Runs Stage A deterministic geometry verification on DSL specs: AABB bounding-box collisions (with IoU), safe-margin checks, Pillow font-metrics text overflow, whitespace ratio, and visual center-of-mass balance. |
| `auto_fix_deck_layout` | Runs the closed-loop parametric patcher (`shift`, `reposition`, `resize`, `adjust_font`) until collisions, margin breaches, and text overflows converge to zero violations. |
| `compile_presentation` | Compiles a validated `PresentationDSL` (JSON string, dict, or file path) into a production 16:9 `.pptx` with native editable PowerPoint charts (or 300-DPI Matplotlib), KPI rows, styled tables, rich text, and speaker notes. |
| `optimize_pptx_template` | Replaces bloated embedded `.mp4`/`.mov` videos with valid 36-byte ISO/IEC 14496-12 MP4 stubs (`ftyp` + `free`) and purges unreferenced media while preserving 100% layout and XML integrity. |
| `inventory_pptx_media` | Audits all `ppt/media/*` assets inside a `.pptx` archive, reporting file sizes, video assets, and relationship cross-references. |
| `render_slides_to_png` | Renders `.pptx` slides to PNG images via LibreOffice headless + PyMuPDF (cross-platform) or PowerPoint COM (Windows) for visual inspection and Stage B auditing. |

---

## Troubleshooting

- **Strict stdio framing:** `pptx-pro-mcp` never writes diagnostic logs to `stdout`; all JSON-RPC 2.0 frames travel cleanly over `stdout`, with errors routed to `stderr`.
- **Rendering dependencies:** `render_slides_to_png` uses LibreOffice (`soffice`) + `pymupdf` (`pip install "pptx-pro[pdf]"`) cross-platform, or PowerPoint COM on Windows (`pip install "pptx-pro[windows]"`).
- **Smoke test locally (stdlib JSON-RPC 2.0 fallback):**
  ```bash
  echo '{"jsonrpc":"2.0","id":1,"method":"tools/list"}' | pptx-pro-mcp --fallback
  ```
