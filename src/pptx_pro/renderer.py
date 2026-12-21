"""
renderer.py - Cross-Platform Slide-to-PNG & PDF Renderer.

Supports:
1. LibreOffice headless (`soffice --headless --convert-to pdf`) + PyMuPDF (`pymupdf`)
   on Linux, macOS, and Windows.
2. Optional Windows PowerPoint COM automation (`win32com.client`) with deterministic
   `Quit()` and `pythoncom.CoUninitialize()` cleanup and hidden child processes.
"""

from __future__ import annotations

import gc
import os
import re
import shutil
import subprocess
import sys
import tempfile
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple


@dataclass
class RenderResult:
    """Structured result of a slide rendering / export operation."""

    success: bool
    backend: str
    pptx_path: str
    output_dir: Optional[str] = None
    pdf_path: Optional[str] = None
    image_paths: List[str] = field(default_factory=list)
    message: str = ""

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)


def _hidden_subprocess_kwargs() -> Dict[str, Any]:
    """Return subprocess kwargs preventing console window flashes on Windows."""
    kwargs: Dict[str, Any] = {}
    if sys.platform == "win32":
        startupinfo = subprocess.STARTUPINFO()
        startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW
        startupinfo.wShowWindow = 0
        kwargs["startupinfo"] = startupinfo
        kwargs["creationflags"] = 0x08000000  # CREATE_NO_WINDOW
    return kwargs


def _natural_sort_key(path_str: str) -> List[Any]:
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", path_str)]


def _import_pymupdf() -> Optional[Any]:
    """Import PyMuPDF without deprecation warnings when newer `pymupdf` is available."""
    try:
        import pymupdf  # type: ignore[import-not-found]

        return pymupdf
    except ImportError:
        try:
            import fitz  # type: ignore[import-not-found]

            return fitz
        except ImportError:
            return None


def find_libreoffice() -> Optional[str]:
    """Locate the LibreOffice `soffice` executable across Linux, macOS, and Windows."""
    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            return found

    candidates: List[Path] = []
    if sys.platform == "win32":
        for env_var in ("PROGRAMFILES", "PROGRAMFILES(X86)"):
            base = os.environ.get(env_var)
            if base:
                candidates.append(Path(base) / "LibreOffice" / "program" / "soffice.exe")
    elif sys.platform == "darwin":
        candidates.append(
            Path("/Applications/LibreOffice.app/Contents/MacOS/soffice")
        )
    else:
        candidates.extend(
            [
                Path("/usr/bin/soffice"),
                Path("/usr/local/bin/soffice"),
                Path("/snap/bin/libreoffice"),
            ]
        )

    for cand in candidates:
        if cand.is_file():
            return str(cand)

    return None


def _has_powerpoint_com() -> bool:
    """Return True if running on Windows with pywin32 installed."""
    if sys.platform != "win32":
        return False
    try:
        import pythoncom  # noqa: F401
        import win32com.client  # noqa: F401

        return True
    except ImportError:
        return False


def detect_available_backends() -> List[str]:
    """Return available rendering backends on the current machine in preference order."""
    backends: List[str] = []
    if find_libreoffice() is not None:
        backends.append("libreoffice")
    if _has_powerpoint_com():
        backends.append("powerpoint_com")
    return backends


def _render_pdf_pages_to_png(
    pdf_path: str,
    out_png_dir: str,
    dpi: int = 150,
) -> List[str]:
    """Rasterize each page of a PDF into PNG images using PyMuPDF."""
    pymupdf = _import_pymupdf()
    if pymupdf is None:
        raise RuntimeError(
            "PyMuPDF is required to rasterize PDF pages to PNG. "
            "Install with: pip install 'pptx-pro[pdf]'"
        )

    os.makedirs(out_png_dir, exist_ok=True)
    image_paths: List[str] = []
    zoom = dpi / 72.0
    matrix = pymupdf.Matrix(zoom, zoom)

    doc = pymupdf.open(pdf_path)
    try:
        for idx, page in enumerate(doc, start=1):
            pix = page.get_pixmap(matrix=matrix, alpha=False)
            out_img = os.path.join(out_png_dir, f"slide_{idx:02d}.png")
            pix.save(out_img)
            image_paths.append(os.path.abspath(out_img))
    finally:
        doc.close()

    return image_paths


def _render_via_libreoffice(
    pptx_path: str,
    out_pdf_path: Optional[str] = None,
    out_png_dir: Optional[str] = None,
    dpi: int = 150,
    timeout_seconds: int = 120,
) -> RenderResult:
    """Convert .pptx via headless LibreOffice to PDF and optionally rasterize PNGs."""
    soffice = find_libreoffice()
    if not soffice:
        return RenderResult(
            success=False,
            backend="libreoffice",
            pptx_path=pptx_path,
            message="LibreOffice (`soffice`) executable was not found on this system.",
        )

    with tempfile.TemporaryDirectory(prefix="pptx_pro_lo_") as tmp_dir:
        profile_dir = Path(tmp_dir) / "lo_profile"
        profile_dir.mkdir(parents=True, exist_ok=True)
        out_tmp_dir = Path(tmp_dir) / "out"
        out_tmp_dir.mkdir(parents=True, exist_ok=True)

        profile_uri = profile_dir.as_uri()
        cmd = [
            soffice,
            "--headless",
            "--nologo",
            "--nodefault",
            "--nofirststartwizard",
            f"-env:UserInstallation={profile_uri}",
            "--convert-to",
            "pdf",
            "--outdir",
            str(out_tmp_dir),
            pptx_path,
        ]

        try:
            proc = subprocess.run(
                cmd,
                capture_output=True,
                text=True,
                timeout=timeout_seconds,
                **_hidden_subprocess_kwargs(),
            )
        except Exception as exc:
            return RenderResult(
                success=False,
                backend="libreoffice",
                pptx_path=pptx_path,
                message=f"LibreOffice execution failed: {exc}",
            )

        if proc.returncode != 0:
            err = (proc.stderr or proc.stdout or "").strip()
            return RenderResult(
                success=False,
                backend="libreoffice",
                pptx_path=pptx_path,
                message=f"LibreOffice exited with code {proc.returncode}: {err}",
            )

        expected_pdf = out_tmp_dir / f"{Path(pptx_path).stem}.pdf"
        if not expected_pdf.is_file():
            pdfs = list(out_tmp_dir.glob("*.pdf"))
            if not pdfs:
                return RenderResult(
                    success=False,
                    backend="libreoffice",
                    pptx_path=pptx_path,
                    message="LibreOffice succeeded but produced no PDF output.",
                )
            expected_pdf = pdfs[0]

        final_pdf: Optional[str] = None
        if out_pdf_path:
            final_pdf = os.path.abspath(out_pdf_path)
            os.makedirs(os.path.dirname(final_pdf), exist_ok=True)
            shutil.copy2(str(expected_pdf), final_pdf)

        image_paths: List[str] = []
        final_png_dir: Optional[str] = None
        if out_png_dir:
            final_png_dir = os.path.abspath(out_png_dir)
            try:
                image_paths = _render_pdf_pages_to_png(
                    str(expected_pdf), final_png_dir, dpi=dpi
                )
            except Exception as exc:
                return RenderResult(
                    success=False,
                    backend="libreoffice",
                    pptx_path=pptx_path,
                    output_dir=final_png_dir,
                    pdf_path=final_pdf,
                    message=f"PDF-to-PNG rasterization failed: {exc}",
                )

        return RenderResult(
            success=True,
            backend="libreoffice",
            pptx_path=pptx_path,
            output_dir=final_png_dir,
            pdf_path=final_pdf,
            image_paths=image_paths,
            message=f"Rendered {len(image_paths)} slide PNG(s) via LibreOffice + PyMuPDF.",
        )


def _render_via_powerpoint_com(
    pptx_path: str,
    out_pdf_path: Optional[str] = None,
    out_png_dir: Optional[str] = None,
    width: int = 1920,
    height: int = 1080,
) -> RenderResult:
    """Export .pptx via Windows PowerPoint COM with deterministic cleanup."""
    if sys.platform != "win32":
        return RenderResult(
            success=False,
            backend="powerpoint_com",
            pptx_path=pptx_path,
            message="PowerPoint COM backend is only supported on Windows.",
        )

    try:
        import pythoncom
        import win32com.client
    except ImportError:
        return RenderResult(
            success=False,
            backend="powerpoint_com",
            pptx_path=pptx_path,
            message="pywin32 is not installed. Install with: pip install 'pptx-pro[windows]'",
        )

    ppt = None
    prs = None
    co_initialized = False
    final_pdf: Optional[str] = None
    final_png_dir: Optional[str] = None
    image_paths: List[str] = []

    try:
        pythoncom.CoInitialize()
        co_initialized = True

        ppt = win32com.client.DispatchEx("PowerPoint.Application")
        prs = ppt.Presentations.Open(
            pptx_path,
            ReadOnly=True,
            Untitled=False,
            WithWindow=False,
        )

        if out_pdf_path:
            final_pdf = os.path.abspath(out_pdf_path)
            os.makedirs(os.path.dirname(final_pdf), exist_ok=True)
            prs.SaveAs(final_pdf, 32)  # 32 = ppSaveAsPDF

        if out_png_dir:
            final_png_dir = os.path.abspath(out_png_dir)
            os.makedirs(final_png_dir, exist_ok=True)
            prs.Export(final_png_dir, "PNG", int(width), int(height))
            found = [
                os.path.abspath(os.path.join(final_png_dir, f))
                for f in os.listdir(final_png_dir)
                if f.lower().endswith(".png")
            ]
            image_paths = sorted(found, key=_natural_sort_key)

        return RenderResult(
            success=True,
            backend="powerpoint_com",
            pptx_path=pptx_path,
            output_dir=final_png_dir,
            pdf_path=final_pdf,
            image_paths=image_paths,
            message=f"Rendered {len(image_paths)} slide PNG(s) via PowerPoint COM.",
        )
    except Exception as exc:
        return RenderResult(
            success=False,
            backend="powerpoint_com",
            pptx_path=pptx_path,
            output_dir=final_png_dir,
            pdf_path=final_pdf,
            message=f"PowerPoint COM export error: {exc}",
        )
    finally:
        if prs is not None:
            try:
                prs.Close()
            except Exception:
                pass
            prs = None
        if ppt is not None:
            try:
                ppt.Quit()
            except Exception:
                pass
            ppt = None
        gc.collect()
        if co_initialized:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass


def render_presentation(
    pptx_path: str,
    out_pdf_path: Optional[str] = None,
    out_png_dir: Optional[str] = None,
    backend: str = "auto",
    dpi: int = 150,
    width: int = 1920,
    height: int = 1080,
) -> RenderResult:
    """
    Render a .pptx file to PDF and/or slide PNG images using the selected backend.

    Args:
        pptx_path: Source .pptx path.
        out_pdf_path: Optional destination PDF file path.
        out_png_dir: Optional directory for rendered PNG slide images.
        backend: "auto", "libreoffice", or "com" / "powerpoint_com".
        dpi: Rasterization DPI for LibreOffice + PyMuPDF PNG export.
        width: Target pixel width for PowerPoint COM PNG export.
        height: Target pixel height for PowerPoint COM PNG export.
    """
    abs_pptx = os.path.abspath(pptx_path)
    if not os.path.isfile(abs_pptx):
        return RenderResult(
            success=False,
            backend=backend,
            pptx_path=abs_pptx,
            message=f"PPTX file not found: {abs_pptx}",
        )

    norm_backend = backend.strip().lower()
    if norm_backend in ("com", "powerpoint", "powerpoint_com"):
        return _render_via_powerpoint_com(
            abs_pptx,
            out_pdf_path=out_pdf_path,
            out_png_dir=out_png_dir,
            width=width,
            height=height,
        )

    if norm_backend in ("libreoffice", "soffice"):
        return _render_via_libreoffice(
            abs_pptx,
            out_pdf_path=out_pdf_path,
            out_png_dir=out_png_dir,
            dpi=dpi,
        )

    # Auto selection: try LibreOffice first (cross-platform), then PowerPoint COM on Windows.
    available = detect_available_backends()
    if not available:
        return RenderResult(
            success=False,
            backend="none",
            pptx_path=abs_pptx,
            message=(
                "No rendering backend available. Install LibreOffice + pymupdf "
                "(cross-platform) or Microsoft PowerPoint + pywin32 (Windows)."
            ),
        )

    errors: List[str] = []
    for candidate in available:
        if candidate == "libreoffice":
            res = _render_via_libreoffice(
                abs_pptx,
                out_pdf_path=out_pdf_path,
                out_png_dir=out_png_dir,
                dpi=dpi,
            )
        else:
            res = _render_via_powerpoint_com(
                abs_pptx,
                out_pdf_path=out_pdf_path,
                out_png_dir=out_png_dir,
                width=width,
                height=height,
            )
        if res.success:
            return res
        errors.append(f"{candidate}: {res.message}")

    return RenderResult(
        success=False,
        backend="auto",
        pptx_path=abs_pptx,
        message="All rendering backends failed: " + " | ".join(errors),
    )


def render_slides_to_png(
    pptx_path: str,
    output_dir: str,
    backend: str = "auto",
    dpi: int = 150,
    width: int = 1920,
    height: int = 1080,
) -> RenderResult:
    """Convenience helper to render all slides of a .pptx presentation to PNGs."""
    return render_presentation(
        pptx_path=pptx_path,
        out_pdf_path=None,
        out_png_dir=output_dir,
        backend=backend,
        dpi=dpi,
        width=width,
        height=height,
    )


def export_deck_via_com(
    pptx_path: str,
    out_pdf_path: Optional[str] = None,
    out_png_dir: Optional[str] = None,
    slide_width: int = 1920,
    slide_height: int = 1080,
) -> Tuple[bool, str]:
    """Windows PowerPoint COM export wrapper returning (success, message)."""
    result = _render_via_powerpoint_com(
        pptx_path=os.path.abspath(pptx_path),
        out_pdf_path=out_pdf_path,
        out_png_dir=out_png_dir,
        width=slide_width,
        height=slide_height,
    )
    return result.success, result.message
