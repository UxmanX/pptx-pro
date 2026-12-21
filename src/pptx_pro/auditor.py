"""
auditor.py - Stage B: Batched Visual Reflection Auditor.

Evaluates rendered slide PNG images in batches of up to 5 slides using a Gemini
Vision-Language Model (when GEMINI_API_KEY or GOOGLE_API_KEY is configured),
with a deterministic offline heuristic fallback when running without API credentials.
"""

from __future__ import annotations

import base64
import glob
import json
import os
import re
import urllib.request
from dataclasses import asdict, dataclass, field
from typing import Any, Dict, List, Optional

from .dsl import PresentationDSL, SlideDSL


@dataclass
class VisualRubricScore:
    """Multi-dimensional visual evaluation rubric for a single slide."""

    slide_id: str
    visual_hierarchy_score: float = 8.5
    alignment_grid_score: float = 9.0
    contrast_readability_score: float = 9.0
    whitespace_breathing_score: float = 8.0
    overall_aesthetic_score: float = 8.6
    critique: str = "Slide layout adheres to widescreen design system guidelines."
    recommended_patches: List[Dict[str, Any]] = field(default_factory=list)

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)


@dataclass
class VisualAuditReport:
    """Aggregate deck visual reflection audit report."""

    total_slides: int
    average_score: float
    passed: bool
    used_vlm: bool = False
    slide_scores: Dict[str, VisualRubricScore] = field(default_factory=dict)
    all_recommended_patches: List[Dict[str, Any]] = field(default_factory=list)

    def to_dict(self) -> Dict[str, Any]:
        return {
            "total_slides": self.total_slides,
            "average_score": self.average_score,
            "passed": self.passed,
            "used_vlm": self.used_vlm,
            "slide_scores": {k: v.to_dict() for k, v in self.slide_scores.items()},
            "all_recommended_patches": list(self.all_recommended_patches),
        }


RUBRIC_PROMPT_TEMPLATE = """You are an expert visual presentation auditor reviewing rendered PowerPoint slide images.
Evaluate each slide image based on 5 design criteria (scored 1.0 to 10.0):
1. Visual Hierarchy: Is there an unambiguous primary focal point?
2. Alignment & Grid: Do cards, charts, tables, and text align cleanly with consistent margins and gutters?
3. Contrast & Readability: Are all text elements easily readable against their backgrounds?
4. Whitespace & Breathing Room: Is the slide comfortably spaced without overcrowding or excessive emptiness?
5. Overall Aesthetics: Does the slide look executive-ready and well-balanced?

Return valid JSON matching this schema:
{
  "slides": [
    {
      "slide_id": "slide_1",
      "visual_hierarchy_score": 8.5,
      "alignment_grid_score": 9.0,
      "contrast_readability_score": 9.0,
      "whitespace_breathing_score": 8.0,
      "overall_aesthetic_score": 8.6,
      "critique": "Concise 1-2 sentence visual assessment.",
      "recommended_patches": [
        {"op": "shift", "slide_id": "slide_1", "element_id": "chart_1", "dx": 0.2, "dy": 0.0}
      ]
    }
  ]
}
"""


def _natural_sort_key(text: str) -> List[Any]:
    """Sort strings containing numbers in natural order (Slide1, Slide2, ..., Slide10)."""
    return [int(tok) if tok.isdigit() else tok.lower() for tok in re.split(r"(\d+)", text)]


def _discover_gemini_api_key(explicit_key: Optional[str] = None) -> Optional[str]:
    """Resolve Gemini API key from explicit argument or standard environment variables."""
    if explicit_key and explicit_key.strip():
        return explicit_key.strip()
    env_key = os.environ.get("GEMINI_API_KEY") or os.environ.get("GOOGLE_API_KEY")
    if env_key and env_key.strip():
        return env_key.strip()
    return None


def _strip_json_fences(raw_text: str) -> str:
    text = raw_text.strip()
    if text.startswith("```"):
        lines = text.splitlines()
        if lines and lines[0].startswith("```"):
            lines = lines[1:]
        if lines and lines[-1].startswith("```"):
            lines = lines[:-1]
        text = "\n".join(lines).strip()
    return text


class EnvironmentGroundedAuditor:
    """
    Stage B visual reflection auditor.

    Batches rendered slide PNGs in chunks of up to 5 slides, scores them via Gemini
    VLM when `GEMINI_API_KEY` or `GOOGLE_API_KEY` is present, and falls back cleanly
    to deterministic offline rubric auditing otherwise.
    """

    def __init__(
        self,
        batch_size: int = 5,
        min_passing_score: float = 7.0,
        model: str = "gemini-2.5-flash",
        api_key: Optional[str] = None,
    ):
        self.batch_size = min(5, max(1, batch_size))
        self.min_passing_score = min_passing_score
        self.model = model
        self._explicit_api_key = api_key

    def audit_rendered_deck(
        self,
        presentation_dsl: PresentationDSL,
        rendered_images_dir: Optional[str] = None,
    ) -> VisualAuditReport:
        """
        Match rendered slide PNGs in `rendered_images_dir` to presentation slides,
        evaluate them in batches of up to 5 slides, and return a VisualAuditReport.
        """
        png_files: List[str] = []
        if rendered_images_dir and os.path.isdir(rendered_images_dir):
            raw_pngs = glob.glob(os.path.join(rendered_images_dir, "*.PNG")) + glob.glob(
                os.path.join(rendered_images_dir, "*.png")
            )
            unique_pngs = list(dict.fromkeys(os.path.abspath(p) for p in raw_pngs))
            png_files = sorted(unique_pngs, key=_natural_sort_key)

        slides = presentation_dsl.slides
        slide_map: Dict[str, Optional[str]] = {}
        for idx, slide in enumerate(slides):
            slide_map[slide.id] = png_files[idx] if idx < len(png_files) else None

        batches: List[List[SlideDSL]] = [
            slides[i : i + self.batch_size] for i in range(0, len(slides), self.batch_size)
        ]

        slide_scores: Dict[str, VisualRubricScore] = {}
        all_patches: List[Dict[str, Any]] = []
        used_vlm_any = False

        for batch in batches:
            batch_scores, batch_used_vlm = self._audit_batch(batch, slide_map)
            used_vlm_any = used_vlm_any or batch_used_vlm
            for s_id, score in batch_scores.items():
                slide_scores[s_id] = score
                all_patches.extend(score.recommended_patches)

        total_slides = len(slides)
        avg_score = (
            round(
                sum(s.overall_aesthetic_score for s in slide_scores.values())
                / max(1, total_slides),
                2,
            )
            if slide_scores
            else 0.0
        )
        passed = (avg_score >= self.min_passing_score) and all(
            s.overall_aesthetic_score >= (self.min_passing_score - 1.0)
            for s in slide_scores.values()
        )

        return VisualAuditReport(
            total_slides=total_slides,
            average_score=avg_score,
            passed=passed,
            used_vlm=used_vlm_any,
            slide_scores=slide_scores,
            all_recommended_patches=all_patches,
        )

    def _audit_batch(
        self,
        batch: List[SlideDSL],
        slide_map: Dict[str, Optional[str]],
    ) -> tuple[Dict[str, VisualRubricScore], bool]:
        """Audit up to 5 slides via Gemini VLM if configured, else offline heuristics."""
        api_key = _discover_gemini_api_key(self._explicit_api_key)
        has_images = any(
            slide_map.get(s.id) and os.path.isfile(str(slide_map.get(s.id)))
            for s in batch
        )
        if api_key and has_images:
            try:
                vlm_scores = self._call_gemini_vlm(batch, slide_map, api_key)
                if vlm_scores:
                    # Fill any missing slides in the batch with heuristic fallback
                    fallback = self._heuristic_audit_batch(batch)
                    for s in batch:
                        vlm_scores.setdefault(s.id, fallback[s.id])
                    return vlm_scores, True
            except Exception:
                pass

        return self._heuristic_audit_batch(batch), False

    def _heuristic_audit_batch(self, batch: List[SlideDSL]) -> Dict[str, VisualRubricScore]:
        """Deterministic offline heuristic rubric based on slide structure and density."""
        results: Dict[str, VisualRubricScore] = {}

        for slide in batch:
            elem_count = len(slide.elements)
            has_title = bool(slide.title)
            has_category = bool(slide.category)

            hierarchy = 8.5 if has_title else 6.5
            if has_category:
                hierarchy = min(10.0, hierarchy + 0.5)

            alignment = 9.0
            contrast = 9.0
            whitespace = 8.5

            if elem_count > 6:
                whitespace -= 1.5
                critique = (
                    "Slide contains high element density; consider simplifying or splitting "
                    "across two slides."
                )
            elif elem_count == 0 and slide.layout not in ("title", "closing"):
                whitespace = 6.0
                critique = "Slide contains no body content elements."
            else:
                critique = (
                    f"Slide layout is well-balanced with {elem_count} structured element(s)."
                )

            overall = round((hierarchy + alignment + contrast + whitespace) / 4.0, 2)

            results[slide.id] = VisualRubricScore(
                slide_id=slide.id,
                visual_hierarchy_score=hierarchy,
                alignment_grid_score=alignment,
                contrast_readability_score=contrast,
                whitespace_breathing_score=whitespace,
                overall_aesthetic_score=overall,
                critique=critique,
                recommended_patches=[],
            )

        return results

    def _parse_vlm_response(self, text_out: str) -> Dict[str, VisualRubricScore]:
        parsed = json.loads(_strip_json_fences(text_out))
        results: Dict[str, VisualRubricScore] = {}
        for s_data in parsed.get("slides", []):
            s_id = s_data.get("slide_id")
            if s_id:
                results[s_id] = VisualRubricScore(
                    slide_id=str(s_id),
                    visual_hierarchy_score=float(s_data.get("visual_hierarchy_score", 8.0)),
                    alignment_grid_score=float(s_data.get("alignment_grid_score", 8.0)),
                    contrast_readability_score=float(
                        s_data.get("contrast_readability_score", 8.0)
                    ),
                    whitespace_breathing_score=float(
                        s_data.get("whitespace_breathing_score", 8.0)
                    ),
                    overall_aesthetic_score=float(s_data.get("overall_aesthetic_score", 8.0)),
                    critique=str(s_data.get("critique", "")),
                    recommended_patches=list(s_data.get("recommended_patches") or []),
                )
        return results

    def _call_gemini_vlm(
        self,
        batch: List[SlideDSL],
        slide_map: Dict[str, Optional[str]],
        api_key: str,
    ) -> Dict[str, VisualRubricScore]:
        """Invoke Gemini VLM via google-genai SDK (if installed) or REST API."""
        # Prefer official google-genai SDK when installed
        try:
            from google import genai
            from google.genai import types

            client = genai.Client(api_key=api_key)
            contents: List[Any] = [RUBRIC_PROMPT_TEMPLATE]
            for slide in batch:
                img_path = slide_map.get(slide.id)
                if img_path and os.path.isfile(img_path):
                    with open(img_path, "rb") as f:
                        img_bytes = f.read()
                    contents.append(f"Slide ID: {slide.id}")
                    contents.append(
                        types.Part.from_bytes(data=img_bytes, mime_type="image/png")
                    )

            response = client.models.generate_content(
                model=self.model,
                contents=contents,
                config=types.GenerateContentConfig(
                    temperature=0.2,
                    response_mime_type="application/json",
                ),
            )
            if response.text:
                return self._parse_vlm_response(response.text)
        except ImportError:
            pass

        # Zero-dependency stdlib REST fallback
        url = (
            f"https://generativelanguage.googleapis.com/v1beta/models/"
            f"{self.model}:generateContent?key={api_key}"
        )
        parts: List[Dict[str, Any]] = [{"text": RUBRIC_PROMPT_TEMPLATE}]
        for slide in batch:
            img_path = slide_map.get(slide.id)
            if img_path and os.path.isfile(img_path):
                with open(img_path, "rb") as f:
                    b64_data = base64.b64encode(f.read()).decode("utf-8")
                parts.append({"text": f"Slide ID: {slide.id}"})
                parts.append(
                    {"inline_data": {"mime_type": "image/png", "data": b64_data}}
                )

        payload = {
            "contents": [{"parts": parts}],
            "generationConfig": {
                "temperature": 0.2,
                "response_mime_type": "application/json",
            },
        }
        req = urllib.request.Request(
            url,
            data=json.dumps(payload).encode("utf-8"),
            headers={"Content-Type": "application/json"},
        )
        with urllib.request.urlopen(req, timeout=30) as resp:
            data = json.loads(resp.read().decode("utf-8"))
            text_out = data["candidates"][0]["content"]["parts"][0]["text"]
            return self._parse_vlm_response(text_out)
