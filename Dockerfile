# Glama MCP inspection & portable container runtime for pptx-pro-mcp.
# Serves all 13 pptx-pro MCP tools over stdio (and supports --transport streamable-http).
# Note: Windows PowerPoint COM rendering is Windows-only; all 13 MCP tools
# (universal .pptx linting, inspection, auto-fixing, Markdown-to-PPTX, native OOXML
# charts, semantic blueprints, themes, DSL auditing/patching, and MP4-stub shrinking)
# run natively in this Linux container.
FROM python:3.12-slim

WORKDIR /app

# Install DejaVu TrueType fonts for deterministic Pillow glyph-metrics text-fit checks
RUN apt-get update && apt-get install -y --no-install-recommends \
    fonts-dejavu-core \
    && rm -rf /var/lib/apt/lists/*

COPY pyproject.toml README.md LICENSE ./
COPY src ./src

RUN pip install --no-cache-dir ".[mcp]"

RUN useradd -m appuser
USER appuser

ENV PYTHONUNBUFFERED=1

ENTRYPOINT ["pptx-pro-mcp"]
