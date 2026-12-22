"""
security.py - Path-Traversal Guard & Allowed-Root Sandbox for pptx-pro.

Protects MCP server tools (and optional CLI/library callers) against path traversal,
null-byte injection, symlink escapes, and out-of-root file reads/writes — including
nested file paths inside PresentationDSL specs (`template_path`, `image_path`) and
edit/hydration operation payloads.

Configuration precedence:
  1. Explicit `allowed_roots` argument passed to `resolve_safe_path(...)`
  2. Runtime roots configured via `set_allowed_roots(...)` (e.g. `--allowed-root` CLI flag)
  3. `PPTX_PRO_ALLOWED_ROOTS` environment variable (OS `os.pathsep`-delimited; `*` opts into unrestricted mode)
  4. Safe default sandbox: `[Path.cwd().resolve(), Path(tempfile.gettempdir()).resolve()]`
"""

from __future__ import annotations

import os
import tempfile
from contextlib import contextmanager
from pathlib import Path
from typing import Any, Dict, Iterator, List, Optional, Sequence, Set, Tuple, Union

ALLOWED_ROOTS_ENV = "PPTX_PRO_ALLOWED_ROOTS"

_RUNTIME_ALLOWED_ROOTS: Optional[Tuple[Optional[Path], ...]] = None
_UNRESTRICTED_SENTINEL = "*"


class PathSecurityError(ValueError):
    """Raised when a file or directory path violates the allowed-root sandbox."""


def _parse_roots_spec(raw_entries: Sequence[Union[str, Path]]) -> List[Path]:
    """Resolve and deduplicate a list of root directories."""
    resolved: List[Path] = []
    seen: Set[str] = set()
    for entry in raw_entries:
        text = str(entry).strip()
        if not text:
            continue
        if "\x00" in text:
            raise PathSecurityError("Allowed root path contains a NUL byte.")
        p = Path(os.path.expanduser(text)).resolve(strict=False)
        key = os.path.normcase(str(p))
        if key not in seen:
            seen.add(key)
            resolved.append(p)
    return resolved


def _is_unrestricted_spec(entries: Sequence[Union[str, Path]]) -> bool:
    return any(str(e).strip() == _UNRESTRICTED_SENTINEL for e in entries)


def set_allowed_roots(roots: Optional[Sequence[Union[str, Path]]]) -> None:
    """
    Configure process-wide allowed root directories for MCP path sandboxing.

    Pass `None` to clear runtime overrides and fall back to `PPTX_PRO_ALLOWED_ROOTS`
    or the default `[cwd, tempdir]` sandbox. Pass `["*"]` to explicitly opt into
    unrestricted local filesystem access.
    """
    global _RUNTIME_ALLOWED_ROOTS
    if roots is None:
        _RUNTIME_ALLOWED_ROOTS = None
        return
    if _is_unrestricted_spec(roots):
        _RUNTIME_ALLOWED_ROOTS = (None,)
        return
    parsed = _parse_roots_spec(roots)
    if not parsed:
        raise PathSecurityError("At least one valid allowed root directory must be provided.")
    _RUNTIME_ALLOWED_ROOTS = tuple(parsed)


def get_allowed_roots(
    explicit_roots: Optional[Sequence[Union[str, Path]]] = None,
) -> Optional[List[Path]]:
    """
    Return the active list of resolved allowed root directories, or `None` ONLY when
    unrestricted mode (`*`) was explicitly configured.
    """
    if explicit_roots is not None:
        if _is_unrestricted_spec(explicit_roots):
            return None
        parsed = _parse_roots_spec(explicit_roots)
        if not parsed:
            raise PathSecurityError("Allowed roots list cannot be empty.")
        return parsed

    if _RUNTIME_ALLOWED_ROOTS is not None:
        if _RUNTIME_ALLOWED_ROOTS == (None,):
            return None
        return [p for p in _RUNTIME_ALLOWED_ROOTS if p is not None]

    env_val = os.environ.get(ALLOWED_ROOTS_ENV, "").strip()
    if env_val:
        parts = [part.strip() for part in env_val.split(os.pathsep) if part.strip()]
        if _is_unrestricted_spec(parts):
            return None
        parsed = _parse_roots_spec(parts)
        if parsed:
            return parsed

    # Safe default: current working directory + OS temporary directory
    return _parse_roots_spec([Path.cwd(), Path(tempfile.gettempdir())])


@contextmanager
def scoped_allowed_roots(
    roots: Optional[Sequence[Union[str, Path]]],
) -> Iterator[None]:
    """Context manager to temporarily override process-wide allowed roots (useful in tests)."""
    global _RUNTIME_ALLOWED_ROOTS
    previous = _RUNTIME_ALLOWED_ROOTS
    try:
        set_allowed_roots(roots)
        yield
    finally:
        _RUNTIME_ALLOWED_ROOTS = previous


def _is_within_root(candidate: Path, root: Path) -> bool:
    """
    Check whether `candidate` is equal to or strictly inside `root` using both
    `Path.is_relative_to()` and `os.path.commonpath()`, normalizing Windows case.
    """
    cand_norm = Path(os.path.normcase(str(candidate)))
    root_norm = Path(os.path.normcase(str(root)))
    try:
        if not cand_norm.is_relative_to(root_norm):
            return False
        common = os.path.commonpath([str(cand_norm), str(root_norm)])
        return common == str(root_norm)
    except ValueError:
        # Different drives on Windows (e.g., C:\ vs D:\)
        return False


def resolve_safe_path(
    raw_path: Union[str, Path],
    *,
    allowed_roots: Optional[Sequence[Union[str, Path]]] = None,
    must_exist: bool = False,
    allow_dir: bool = False,
    allowed_extensions: Optional[Sequence[str]] = None,
    label: str = "path",
) -> Path:
    """
    Validate and resolve a user- or agent-supplied filesystem path against the
    active allowed-root sandbox.

    Defends against:
      - NUL-byte injection (`\\x00`)
      - Windows device namespace escapes (`\\\\?\\`, `\\\\.\\`)
      - Relative `..` path traversal outside allowed roots
      - Symlink / junction escapes pointing outside allowed roots
      - Unexpected directory vs file targets or disallowed file extensions

    Returns the resolved `pathlib.Path` object.
    """
    if not isinstance(raw_path, (str, Path)):
        raise PathSecurityError(f"Invalid {label}: expected string or Path.")

    text = str(raw_path).strip()
    if not text:
        raise PathSecurityError(f"Invalid {label}: path cannot be empty.")
    if "\x00" in text:
        raise PathSecurityError(f"Invalid {label}: path contains forbidden NUL byte.")
    if text.startswith("\\\\?\\") or text.startswith("\\\\.\\"):
        raise PathSecurityError(
            f"Invalid {label}: Windows device namespace paths are not permitted."
        )

    expanded = os.path.expanduser(text)
    candidate = Path(expanded)
    if not candidate.is_absolute():
        candidate = Path.cwd() / candidate

    try:
        resolved = candidate.resolve(strict=False)
    except OSError as exc:
        raise PathSecurityError(f"Failed to resolve {label} '{raw_path}': {exc}") from exc

    active_roots = get_allowed_roots(allowed_roots)
    if active_roots is not None:
        if not any(_is_within_root(resolved, root) for root in active_roots):
            roots_preview = ", ".join(str(r) for r in active_roots)
            raise PathSecurityError(
                f"Access denied for {label} '{raw_path}': resolved path is outside "
                f"permitted root directories ({roots_preview}). Configure {ALLOWED_ROOTS_ENV} "
                f"or pass --allowed-root to explicitly permit additional directories."
            )

    if must_exist and not resolved.exists():
        raise FileNotFoundError(f"File not found for {label}: {resolved}")

    if not allow_dir and resolved.exists() and resolved.is_dir():
        raise PathSecurityError(f"Invalid {label}: expected a file path, got directory '{resolved}'.")

    if allowed_extensions is not None and not allow_dir:
        norm_exts = {ext.lower() if ext.startswith(".") else f".{ext.lower()}" for ext in allowed_extensions}
        if resolved.suffix.lower() not in norm_exts:
            raise PathSecurityError(
                f"Invalid {label} extension '{resolved.suffix or '(none)'}': "
                f"expected one of {sorted(norm_exts)}."
            )

    return resolved


def validate_dsl_paths(
    dsl: Any,
    *,
    allowed_roots: Optional[Sequence[Union[str, Path]]] = None,
) -> None:
    """
    Validate all filesystem paths embedded inside a PresentationDSL model
    (`meta.template_path` and every `ImageElement.image_path`, including inside
    `TwoColumnSplitElement` containers).
    """
    meta = getattr(dsl, "meta", None)
    if meta is not None and getattr(meta, "template_path", None):
        resolve_safe_path(
            meta.template_path,
            allowed_roots=allowed_roots,
            must_exist=False,
            allowed_extensions=(".pptx", ".potx", ".ppsx"),
            label="meta.template_path",
        )

    def _check_element(elem: Any) -> None:
        if elem is None:
            return
        img_path = getattr(elem, "image_path", None)
        if img_path:
            resolve_safe_path(
                img_path,
                allowed_roots=allowed_roots,
                must_exist=False,
                label="element.image_path",
            )
        left_el = getattr(elem, "left_element", None)
        right_el = getattr(elem, "right_element", None)
        if left_el is not None:
            _check_element(left_el)
        if right_el is not None:
            _check_element(right_el)

    for slide in getattr(dsl, "slides", []) or []:
        for elem in getattr(slide, "elements", []) or []:
            _check_element(elem)


def validate_nested_dict_paths(
    payload: Any,
    *,
    allowed_roots: Optional[Sequence[Union[str, Path]]] = None,
) -> None:
    """
    Recursively scan edit/hydration JSON dicts for path keys (`image_path`, `picture`,
    `template_path`) and enforce allowed-root validation on every string value.
    """
    path_keys = {"image_path", "picture", "template_path"}

    def _walk(node: Any, ctx: str) -> None:
        if isinstance(node, dict):
            for k, v in node.items():
                if k in path_keys and isinstance(v, str) and v.strip():
                    exts = (".pptx", ".potx", ".ppsx") if k == "template_path" else None
                    resolve_safe_path(
                        v,
                        allowed_roots=allowed_roots,
                        must_exist=False,
                        allowed_extensions=exts,
                        label=f"{ctx}.{k}",
                    )
                else:
                    _walk(v, f"{ctx}.{k}")
        elif isinstance(node, list):
            for idx, item in enumerate(node):
                _walk(item, f"{ctx}[{idx}]")

    _walk(payload, "spec")


def describe_sandbox_status() -> Dict[str, Any]:
    """Return a structured summary of active sandbox roots for diagnostics/CLI."""
    roots = get_allowed_roots()
    return {
        "env_var": ALLOWED_ROOTS_ENV,
        "restricted": roots is not None,
        "allowed_roots": [str(r) for r in roots] if roots is not None else ["*"],
    }


__all__ = [
    "ALLOWED_ROOTS_ENV",
    "PathSecurityError",
    "set_allowed_roots",
    "get_allowed_roots",
    "scoped_allowed_roots",
    "resolve_safe_path",
    "validate_dsl_paths",
    "validate_nested_dict_paths",
    "describe_sandbox_status",
]
