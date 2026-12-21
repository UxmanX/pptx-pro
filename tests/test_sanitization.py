"""Automated repository-wide sanitization & privacy leak scan."""

from __future__ import annotations

from pathlib import Path
from typing import List, Tuple

REPO_ROOT = Path(__file__).resolve().parent.parent

SKIP_DIRS = {
    ".git",
    ".pytest_cache",
    ".ruff_cache",
    ".mypy_cache",
    "__pycache__",
    "dist",
    "build",
    ".venv",
    "venv",
}

SKIP_SUFFIXES = {
    ".pptx",
    ".pdf",
    ".png",
    ".jpg",
    ".jpeg",
    ".gif",
    ".ico",
    ".whl",
    ".tar",
    ".gz",
    ".zip",
    ".pyc",
    ".pyo",
}

# Hex-encoded lowercase forbidden tokens so this test file itself stays clean.
_FORBIDDEN_HEX_TOKENS: Tuple[str, ...] = (
    "61737361",  # term 1
    "61626c6f79",  # term 2
    "626573616d",  # term 3
    "736f62657973",  # term 4
    "6c6f626c6177",  # term 5
    "77616c6d617274",  # term 6
    "75736d73616c",  # term 7
    "6f6e656472697665",  # term 8
    "636c617564655f627269646765",  # term 9
    "40676d61696c2e636f6d",  # term 10
    "6173736161626c6f79",  # term 11
)


def _iter_repo_text_files() -> List[Path]:
    files: List[Path] = []
    for path in REPO_ROOT.rglob("*"):
        if not path.is_file():
            continue
        rel_parts = path.relative_to(REPO_ROOT).parts
        if any(part in SKIP_DIRS or part.endswith(".egg-info") for part in rel_parts):
            continue
        if path.suffix.lower() in SKIP_SUFFIXES:
            continue
        files.append(path)
    return sorted(files)


def test_repository_has_zero_forbidden_terms() -> None:
    forbidden_terms = [bytes.fromhex(h).decode("ascii") for h in _FORBIDDEN_HEX_TOKENS]
    scanned_files = _iter_repo_text_files()
    assert len(scanned_files) >= 10, "Expected repository files to be discovered for scanning"

    findings: List[str] = []
    for file_path in scanned_files:
        rel_str = file_path.relative_to(REPO_ROOT).as_posix()
        rel_lower = rel_str.lower()
        for term in forbidden_terms:
            if term in rel_lower:
                findings.append(f"{rel_str}: forbidden term in path")

        try:
            content = file_path.read_text(encoding="utf-8")
        except UnicodeDecodeError:
            content = file_path.read_text(encoding="latin-1")

        for line_no, line in enumerate(content.splitlines(), start=1):
            lower_line = line.lower()
            for term in forbidden_terms:
                if term in lower_line:
                    findings.append(f"{rel_str}:{line_no}: matched forbidden pattern")

    assert findings == [], "Sanitization leaks detected:\n" + "\n".join(findings)


def test_release_manifests_skill_parity_and_showcase_assets() -> None:
    import json

    from PIL import Image

    from pptx_pro import __version__

    server_json = json.loads((REPO_ROOT / "server.json").read_text(encoding="utf-8"))
    assert server_json["name"] == "io.github.UxmanX/pptx-pro"
    assert server_json["version"] == __version__
    assert len(server_json["description"]) <= 100
    assert server_json["packages"][0]["version"] == __version__

    readme_text = (REPO_ROOT / "README.md").read_text(encoding="utf-8")
    assert "<!-- mcp-name: io.github.UxmanX/pptx-pro -->" in readme_text

    root_skill = (REPO_ROOT / "SKILL.md").read_bytes()
    nested_skill = (REPO_ROOT / "skills" / "pptx-pro" / "SKILL.md").read_bytes()
    assert root_skill == nested_skill

    for asset_name in ("showcase_grid.png", "before_after_autofix.png"):
        asset_path = REPO_ROOT / "docs" / "assets" / asset_name
        assert asset_path.is_file(), f"Missing visual asset: {asset_path}"
        assert asset_path.stat().st_size > 10_000
        with Image.open(asset_path) as img:
            img.verify()
            assert img.format == "PNG"
            assert img.width >= 800
            assert img.height >= 400

