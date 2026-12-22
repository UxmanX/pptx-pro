"""
cli.py - Unified Command-Line Interface for pptx-pro.

Supports:
  lint, inspect, fix, edit, hydrate, from-markdown, themes, blueprints, compile,
  audit, patch, optimize, inventory, render, schema, sample, visual-audit, and improve —
  every subcommand supports `--json` for machine-readable AI agent consumption.
"""

from __future__ import annotations

import argparse
import json
import os
import sys
from typing import Any, Dict, List, Optional

from . import __version__
from .auditor import EnvironmentGroundedAuditor
from .compiler import compile_presentation_dsl
from .dsl import (
    ChartElement,
    ChartSeries,
    KPICardElement,
    KPIRowElement,
    PresentationDSL,
    PresentationMeta,
    SlideDSL,
    TableElement,
    TextBoxElement,
    ThemeConfig,
    TwoColumnSplitElement,
    export_json_schema,
)
from .editor import edit_pptx_deck
from .geometry import DeterministicGeometricAuditor
from .hydrator import hydrate_template
from .improver import THEMES, PresentationImprover
from .layouts import list_blueprints, normalize_blueprint_name
from .linter import fix_pptx_file, inspect_pptx_file, lint_pptx_file
from .markdown_parser import compile_markdown_deck
from .patcher import apply_patches, auto_resolve_violations
from .renderer import render_presentation
from .template_optimizer import inventory_template_media, optimize_template
from .themes import THEME_PRESETS, list_themes


def create_sample_dsl() -> PresentationDSL:
    """Generate a clean, generic Q4 Engineering & Product Review PresentationDSL."""
    meta = PresentationMeta(
        title="Q4 Engineering & Product Review",
        subtitle="Platform Reliability, Delivery Velocity & Q1 Roadmap",
        client="Engineering Leadership",
        author="Platform Engineering",
        date="Q4 2026",
        theme_preset="modern_cobalt",
        theme=ThemeConfig(
            primary_color="#2563EB",
            secondary_color="#0F172A",
            accent_color="#0EA5E9",
            highlight_red_color="#DC2626",
            highlight_green_color="#10B981",
            highlight_amber_color="#F59E0B",
        ),
    )

    slide1 = SlideDSL(
        id="slide_exec_summary",
        layout="kpi_grid",
        category="Executive Summary",
        title="Q4 Engineering & Product Performance",
        subtitle="Platform reliability, delivery velocity, and roadmap milestones across Q4.",
        notes="Highlight zero P1 incidents across 120 days and strong CI/CD velocity gains.",
        elements=[
            KPIRowElement(
                id="kpi_row_q4",
                start_left=0.8,
                start_top=1.6,
                columns=4,
                gap=0.24,
                card_width=2.75,
                card_height=1.1,
                cards=[
                    KPICardElement(
                        id="kpi_uptime",
                        title="Platform Uptime",
                        value="99.98%",
                        subtitle="+0.04% vs Q3 SLA",
                        accent_color="#10B981",
                    ),
                    KPICardElement(
                        id="kpi_deploys",
                        title="Deploy Frequency",
                        value="42 / wk",
                        subtitle="+28% QoQ Velocity",
                        accent_color="#2563EB",
                    ),
                    KPICardElement(
                        id="kpi_latency",
                        title="P95 API Latency",
                        value="84 ms",
                        subtitle="-31% After Cache v2",
                        accent_color="#0EA5E9",
                    ),
                    KPICardElement(
                        id="kpi_incidents",
                        title="P1 Incidents",
                        value="0",
                        subtitle="120 Days Zero Sev-1",
                        accent_color="#0F172A",
                    ),
                ],
            ),
            TableElement(
                id="table_q4_milestones",
                left=0.8,
                top=3.0,
                width=11.72,
                height=3.6,
                headers=[
                    "Workstream",
                    "Owner",
                    "Q4 Milestone",
                    "Adoption / Metric",
                    "Status",
                ],
                rows=[
                    [
                        "Core Platform",
                        "Infra Team",
                        "Multi-Region Active-Active",
                        "99.98% uptime",
                        "Complete",
                    ],
                    [
                        "Data Pipeline",
                        "Data Eng",
                        "Streaming CDC Ingestion",
                        "1.4M events/min",
                        "Complete",
                    ],
                    [
                        "Developer Experience",
                        "DevEx",
                        "Zero-Config CI Runners",
                        "-41% build time",
                        "Complete",
                    ],
                    [
                        "Search & Indexing",
                        "Retrieval",
                        "Hybrid Vector Reranker",
                        "68% rollout",
                        "At Risk",
                    ],
                ],
                chronic_column=4,
                chronic_values=["At Risk"],
                header_bg="#2563EB",
                highlight_red="#DC2626",
            ),
        ],
    )

    slide2 = SlideDSL(
        id="slide_delivery_velocity",
        layout="two_column",
        category="Delivery Analytics",
        title="Quarterly Throughput & Architecture Roadmap",
        subtitle="Completed roadmap epics by quarter alongside top Q1 architecture priorities.",
        notes="Walk through the quarterly epic throughput trend and Q1 architecture commitments.",
        elements=[
            ChartElement(
                id="velocity_chart",
                left=0.8,
                top=1.6,
                width=5.6,
                height=4.9,
                chart_type="grouped_bar",
                render_mode="native",
                chart_title="Completed Epics by Track (Q1-Q4)",
                categories=["Q1", "Q2", "Q3", "Q4"],
                series=[
                    ChartSeries(
                        name="Product Features",
                        values=[14, 18, 22, 27],
                        color="#2563EB",
                    ),
                    ChartSeries(
                        name="Platform & Infra",
                        values=[9, 11, 13, 16],
                        color="#0EA5E9",
                    ),
                ],
                ylabel="Epics Shipped",
                show_legend=True,
                show_values=True,
            ),
            TableElement(
                id="roadmap_table",
                left=6.8,
                top=1.6,
                width=5.7,
                height=4.9,
                headers=["Initiative", "Target", "Impact", "Risk"],
                rows=[
                    ["Edge Cache Mesh", "Q1 W4", "-25ms P95", "Low"],
                    ["SDK v3 Migration", "Q1 W8", "3x throughput", "Medium"],
                    ["Hybrid Search GA", "Q1 W6", "+18% recall", "Critical"],
                    ["SOC2 Type II Auto", "Q1 W10", "Continuous", "Low"],
                ],
                chronic_column=3,
                chronic_values=["Critical"],
                header_bg="#0F172A",
                highlight_red="#DC2626",
            ),
        ],
    )

    slide3 = SlideDSL(
        id="slide_latency_takeaways",
        layout="two_column",
        category="Reliability & Outlook",
        title="API Latency Trajectory & Q1 Commitments",
        subtitle="Sustained tail-latency reduction and prioritized engineering commitments.",
        notes="Emphasize P95 latency improvement from 148ms to 84ms and Q1 delivery commitments.",
        elements=[
            TwoColumnSplitElement(
                id="latency_split",
                left=0.8,
                top=1.6,
                height=4.8,
                left_width=5.6,
                right_width=5.7,
                split_gap=0.4,
                left_element=ChartElement(
                    id="latency_line_chart",
                    chart_type="line",
                    render_mode="native",
                    chart_title="P95 API Latency vs SLA Target (ms)",
                    categories=["Q1", "Q2", "Q3", "Q4"],
                    series=[
                        ChartSeries(
                            name="P95 Latency",
                            values=[148, 132, 121, 84],
                            color="#2563EB",
                        ),
                        ChartSeries(
                            name="SLA Target",
                            values=[120, 120, 120, 100],
                            color="#10B981",
                        ),
                    ],
                    ylabel="Milliseconds",
                    show_legend=True,
                    show_values=True,
                ),
                right_element=TextBoxElement(
                    id="q1_takeaways_box",
                    text="**Key Q1 Engineering Commitments:**",
                    font_size=13.0,
                    bg_color="#F8FAFC",
                    border_color="#E2E8F0",
                    bullet_points=[
                        "Complete **Hybrid Vector Search** rollout across 100% of production shards by Week 6.",
                        "Maintain P95 latency below **85 ms** while supporting 2x peak request volume.",
                        "Automate continuous compliance evidence collection for **SOC2 Type II** renewal.",
                        "Ship `sdk-v3` migration codemods and interactive developer onboarding guides.",
                    ],
                ),
            )
        ],
    )

    return PresentationDSL(meta=meta, slides=[slide1, slide2, slide3])


def _emit_json(payload: Any) -> None:
    print(json.dumps(payload, indent=2))


def _load_dsl_file(path: str) -> PresentationDSL:
    with open(path, "r", encoding="utf-8") as f:
        return PresentationDSL.from_json(f.read())


def _load_patches_arg(patches_arg: str) -> List[Dict[str, Any]]:
    if os.path.isfile(patches_arg):
        with open(patches_arg, "r", encoding="utf-8") as f:
            raw = json.load(f)
    else:
        raw = json.loads(patches_arg)
    if isinstance(raw, dict) and isinstance(raw.get("patches"), list):
        return raw["patches"]
    if isinstance(raw, list):
        return raw
    raise ValueError("Patches JSON must be a list of patch objects or {'patches': [...]}.")


def _build_parser() -> argparse.ArgumentParser:
    json_parent = argparse.ArgumentParser(add_help=False)
    json_parent.add_argument(
        "--json",
        dest="as_json",
        action="store_true",
        default=argparse.SUPPRESS,
        help="Emit machine-readable JSON output.",
    )

    parser = argparse.ArgumentParser(
        prog="pptx-pro",
        description=(
            "pptx-pro CLI - Universal PPTX Linter, OOXML Validator, Markdown-to-PPTX, "
            "Semantic Blueprints, Geometry Auditor, Patcher & Compiler."
        ),
    )
    parser.add_argument(
        "--version",
        action="version",
        version=f"pptx-pro {__version__}",
    )
    parser.add_argument(
        "--json",
        dest="as_json",
        action="store_true",
        default=False,
        help="Emit machine-readable JSON output.",
    )

    subparsers = parser.add_subparsers(dest="command", required=True)

    # lint
    p_lint = subparsers.add_parser(
        "lint",
        parents=[json_parent],
        help="Lint any existing .pptx for OOXML integrity, collisions, bounds, overflow, fonts & WCAG contrast.",
    )
    p_lint.add_argument("source", help="Path to any .pptx file.")
    p_lint.add_argument(
        "--margin",
        type=float,
        default=0.35,
        help="Safe margin threshold in inches (default: 0.35).",
    )
    p_lint.add_argument(
        "--collision-tolerance",
        type=float,
        default=0.02,
        help="Collision overlap tolerance in inches (default: 0.02).",
    )
    p_lint.add_argument(
        "--min-font",
        type=float,
        default=10.0,
        help="Minimum recommended body font size in pt (default: 10.0).",
    )
    p_lint.add_argument(
        "--max-fonts",
        type=int,
        default=3,
        help="Maximum recommended distinct font families per deck (default: 3).",
    )
    p_lint.add_argument(
        "--min-contrast",
        type=float,
        default=4.5,
        help="Minimum WCAG 2.1 contrast ratio for explicit text/bg pairs (default: 4.5).",
    )
    p_lint.add_argument(
        "--no-font-metrics",
        action="store_true",
        help="Use character-width heuristic instead of Pillow TrueType font metrics.",
    )
    p_lint.add_argument(
        "--strict",
        action="store_true",
        help="Exit with code 1 if any error-level issues are found.",
    )

    # inspect
    p_inspect = subparsers.add_parser(
        "inspect",
        parents=[json_parent],
        help="Extract structured slides, shapes, tables, charts, speaker notes, fonts & media from any .pptx.",
    )
    p_inspect.add_argument("source", help="Path to any .pptx file.")

    # fix
    p_fix = subparsers.add_parser(
        "fix",
        parents=[json_parent],
        help="Auto-repair out-of-bounds shapes and overflowing text directly on an existing .pptx file.",
    )
    p_fix.add_argument("source", help="Source .pptx file path.")
    p_fix.add_argument("-o", "--output", required=True, help="Output repaired .pptx file path.")
    p_fix.add_argument(
        "--no-overflow",
        action="store_true",
        help="Skip font-scaling fixes for overflowing text frames.",
    )
    p_fix.add_argument(
        "--no-bounds",
        action="store_true",
        help="Skip clamping shapes that extend outside slide edges.",
    )
    p_fix.add_argument(
        "--min-font",
        type=float,
        default=9.0,
        help="Minimum font size floor in pt when scaling down overflowing text (default: 9.0).",
    )

    # edit
    p_edit = subparsers.add_parser(
        "edit",
        parents=[json_parent],
        help="Apply atomic edits (replace text, edit shapes/tables/charts, add/duplicate/delete/reorder slides) to any .pptx/.potx.",
    )
    p_edit.add_argument("source", help="Source .pptx or .potx file path.")
    p_edit.add_argument("-o", "--output", required=True, help="Output modified .pptx file path.")
    p_edit.add_argument(
        "--ops",
        required=True,
        help="Path to JSON file or inline JSON array of edit operations.",
    )
    p_edit.add_argument(
        "--no-lint",
        action="store_true",
        help="Skip post-edit lint score evaluation.",
    )

    # hydrate
    p_hydrate = subparsers.add_parser(
        "hydrate",
        parents=[json_parent],
        help="Hydrate a corporate .potx or .pptx master template with tags, native placeholders, tables, charts, and notes.",
    )
    p_hydrate.add_argument("template", help="Source corporate .potx or .pptx template file path.")
    p_hydrate.add_argument("-o", "--output", required=True, help="Output hydrated .pptx file path.")
    p_hydrate.add_argument(
        "--spec",
        required=True,
        help="Path to JSON file or inline JSON hydration spec.",
    )
    p_hydrate.add_argument(
        "--no-lint",
        action="store_true",
        help="Skip post-hydration lint score evaluation.",
    )

    # from-markdown
    p_md = subparsers.add_parser(
        "from-markdown",
        parents=[json_parent],
        help="Compile a structured Markdown deck (.md) directly into a collision-free 16:9 .pptx file.",
    )
    p_md.add_argument("source", help="Path to Markdown deck (.md) file.")
    p_md.add_argument("-o", "--output", required=True, help="Output .pptx file path.")
    p_md.add_argument(
        "--theme",
        default="modern_cobalt",
        help=(
            "Curated design theme preset "
            f"({', '.join(THEME_PRESETS.keys())}; default: modern_cobalt or frontmatter theme)."
        ),
    )
    p_md.add_argument(
        "--template",
        help="Optional corporate .potx or .pptx master template file path.",
    )
    p_md.add_argument(
        "--no-auto-fix",
        action="store_true",
        help="Disable Stage A automatic geometry repair before compiling.",
    )
    p_md.add_argument(
        "--save-dsl",
        help="Optional path to also write the generated PresentationDSL JSON.",
    )

    # themes
    subparsers.add_parser(
        "themes",
        parents=[json_parent],
        help="List all curated WCAG-verified presentation design themes.",
    )

    # blueprints
    p_bp = subparsers.add_parser(
        "blueprints",
        parents=[json_parent],
        help="List all zero-coordinate 16:9 semantic layout blueprints.",
    )
    p_bp.add_argument(
        "--name",
        help="Optional blueprint name to inspect in detail.",
    )

    # compile
    p_compile = subparsers.add_parser(
        "compile",
        parents=[json_parent],
        help="Compile PresentationDSL JSON into a .pptx file.",
    )
    p_compile.add_argument("spec", help="Path to PresentationDSL JSON file.")
    p_compile.add_argument("-o", "--output", required=True, help="Output .pptx file path.")
    p_compile.add_argument(
        "--no-precheck",
        action="store_true",
        help="Skip Stage A geometric pre-check.",
    )
    p_compile.add_argument(
        "--no-auto-fix",
        action="store_true",
        help="Do not automatically patch geometry violations before compiling.",
    )
    p_compile.add_argument("--pdf", action="store_true", help="Also render vector PDF.")
    p_compile.add_argument("--png", action="store_true", help="Also render slide PNGs.")
    p_compile.add_argument("--png-dir", help="Custom output directory for slide PNGs.")
    p_compile.add_argument(
        "--backend",
        default="auto",
        choices=["auto", "libreoffice", "com"],
        help="Slide rendering backend when --pdf or --png is set.",
    )

    # audit
    p_audit = subparsers.add_parser(
        "audit",
        parents=[json_parent],
        help="Run Stage A deterministic geometric audit on a DSL spec.",
    )
    p_audit.add_argument("spec", help="Path to PresentationDSL JSON file.")
    p_audit.add_argument(
        "--auto-fix",
        action="store_true",
        help="Auto-repair collisions, margin breaches, and text overflows.",
    )
    p_audit.add_argument("-o", "--output", help="Optional path to write repaired DSL JSON.")
    p_audit.add_argument(
        "--no-font-metrics",
        action="store_true",
        help="Use average character width heuristic instead of Pillow TrueType metrics.",
    )
    p_audit.add_argument(
        "--strict",
        action="store_true",
        help="Exit with code 1 if geometric violations remain.",
    )

    # patch
    p_patch = subparsers.add_parser(
        "patch",
        parents=[json_parent],
        help="Apply surgical parametric patches or run closed-loop auto-resolution.",
    )
    p_patch.add_argument("spec", help="Path to PresentationDSL JSON file.")
    p_patch.add_argument(
        "-p",
        "--patches",
        help="Path to JSON file or inline JSON array of ParametricPatch objects.",
    )
    p_patch.add_argument(
        "--auto-fix",
        action="store_true",
        help="Run closed-loop Stage A auto_resolve_violations (default if --patches omitted).",
    )
    p_patch.add_argument(
        "--max-iterations",
        type=int,
        default=5,
        help="Maximum auto-repair solver iterations (default: 5).",
    )
    p_patch.add_argument("-o", "--output", help="Output path for patched DSL JSON.")

    # optimize (+ optimize-template alias)
    p_opt = subparsers.add_parser(
        "optimize",
        aliases=["optimize-template"],
        parents=[json_parent],
        help="Strip heavy embedded videos (36-byte MP4 stub) and unreferenced media from .pptx.",
    )
    p_opt.add_argument("source", help="Source .pptx file path.")
    p_opt.add_argument("-o", "--output", required=True, help="Output optimized .pptx path.")
    p_opt.add_argument(
        "--keep-videos",
        action="store_true",
        help="Do not replace or remove embedded video files.",
    )
    p_opt.add_argument(
        "--keep-unreferenced",
        action="store_true",
        help="Do not remove unreferenced media assets.",
    )
    p_opt.add_argument(
        "--video-strategy",
        default="stub",
        choices=["stub", "remove"],
        help="Video handling strategy: 36-byte ISO MP4 'stub' (default) or 'remove'.",
    )

    # inventory (+ inventory-template alias)
    p_inv = subparsers.add_parser(
        "inventory",
        aliases=["inventory-template"],
        parents=[json_parent],
        help="Inspect and report embedded media assets inside a .pptx archive.",
    )
    p_inv.add_argument("source", help="Path to .pptx file.")

    # render
    p_render = subparsers.add_parser(
        "render",
        parents=[json_parent],
        help="Render .pptx slides to PNG images and/or PDF.",
    )
    p_render.add_argument("source", help="Source .pptx file path.")
    p_render.add_argument(
        "-o",
        "--output-dir",
        help="Output directory for rendered slide PNGs (default: <source>_slides).",
    )
    p_render.add_argument("--pdf", help="Optional output PDF file path.")
    p_render.add_argument(
        "--backend",
        default="auto",
        choices=["auto", "libreoffice", "com"],
        help="Rendering backend (default: auto).",
    )
    p_render.add_argument("--dpi", type=int, default=150, help="Rasterization DPI (default: 150).")
    p_render.add_argument("--width", type=int, default=1920, help="COM PNG width (default: 1920).")
    p_render.add_argument("--height", type=int, default=1080, help="COM PNG height (default: 1080).")

    # schema
    p_schema = subparsers.add_parser(
        "schema",
        parents=[json_parent],
        help="Export the PresentationDSL Pydantic v2 JSON Schema.",
    )
    p_schema.add_argument("-o", "--output", help="Optional file path to write JSON Schema.")

    # sample (+ sample-dsl alias)
    p_sample = subparsers.add_parser(
        "sample",
        aliases=["sample-dsl"],
        parents=[json_parent],
        help="Generate the reference Q4 Engineering & Product Review sample DSL JSON.",
    )
    p_sample.add_argument("-o", "--output", help="Optional output JSON path.")

    # visual-audit
    p_vaudit = subparsers.add_parser(
        "visual-audit",
        parents=[json_parent],
        help="Run Stage B 5-slide batched visual audit on rendered slide PNGs.",
    )
    p_vaudit.add_argument("spec", help="Path to PresentationDSL JSON file.")
    p_vaudit.add_argument("--images-dir", help="Directory containing rendered slide PNGs.")
    p_vaudit.add_argument(
        "--model",
        default="gemini-2.5-flash",
        help="Gemini model name when GEMINI_API_KEY/GOOGLE_API_KEY is set.",
    )

    # improve
    p_imp = subparsers.add_parser(
        "improve",
        parents=[json_parent],
        help="Modernize typography, tables, and 16:9 layout of an existing .pptx deck.",
    )
    p_imp.add_argument("source", help="Source .pptx file path.")
    p_imp.add_argument("-o", "--output", help="Output .pptx file path.")
    p_imp.add_argument(
        "--theme",
        default="modern_slate",
        choices=sorted(THEMES.keys()),
        help="Neutral color theme preset.",
    )
    p_imp.add_argument(
        "--no-kpi-convert",
        action="store_true",
        help="Disable automatic metric-bullet to KPI card conversion.",
    )

    return parser


def main(argv: Optional[List[str]] = None) -> int:
    """Entry point for the `pptx-pro` console script."""
    parser = _build_parser()
    args = parser.parse_args(argv)
    as_json: bool = bool(getattr(args, "as_json", False))
    cmd = args.command

    if cmd == "lint":
        report = lint_pptx_file(
            args.source,
            margin_in=args.margin,
            collision_tolerance_in=args.collision_tolerance,
            min_font_pt=args.min_font,
            max_font_families=args.max_fonts,
            min_contrast_ratio=args.min_contrast,
            use_font_metrics=not args.no_font_metrics,
        )
        if as_json:
            _emit_json(report.to_dict())
        else:
            print(
                f"=== PPTX Lint Report: {report.file_path} ===\n"
                f"Score: {report.score}/100 (Grade {report.grade}) | "
                f"Valid: {report.is_valid} | "
                f"Errors: {report.error_count} | Warnings: {report.warning_count} | "
                f"Slides: {report.slide_count} ({report.slide_width_in:.2f}\" x {report.slide_height_in:.2f}\")"
            )
            for issue in report.all_issues:
                loc = f"Slide {issue.slide_index}" if issue.slide_index is not None else "Deck"
                shape_info = f" [{issue.shape_name}]" if issue.shape_name else ""
                print(
                    f"  [{issue.severity.upper()}] ({issue.code}) {loc}{shape_info}: {issue.message}"
                )
                if issue.hint:
                    print(f"    Hint: {issue.hint}")
            if not report.all_issues:
                print("  No OOXML, geometry, typography, or contrast issues detected.")
        return 1 if (args.strict and not report.is_valid) else 0

    if cmd == "inspect":
        report = inspect_pptx_file(args.source)
        if as_json:
            _emit_json(report.to_dict())
        else:
            kind = "POTX Template" if report.is_potx else "PPTX Deck"
            print(f"=== {kind} Inspection: {report.file_path} ===")
            print(
                f"Slides: {report.slide_count} | Size: {report.file_size_bytes:,} bytes | "
                f"Canvas: {report.slide_width_in:.3f}\" x {report.slide_height_in:.3f}\" ({report.aspect_ratio})"
            )
            print(f"Fonts: {', '.join(report.font_families) if report.font_families else 'None detected'}")
            if report.template_tags:
                print(f"Template Tags: {', '.join(report.template_tags)}")
            for s in report.slides:
                notes_flag = " [notes]" if s.notes else ""
                print(
                    f"  Slide {s.slide_index}: {s.title or '(untitled)'} "
                    f"({s.shape_count} shapes, layout={s.layout_name}){notes_flag}"
                )
        return 0

    if cmd == "fix":
        res = fix_pptx_file(
            source_pptx=args.source,
            output_pptx=args.output,
            fix_overflow=not args.no_overflow,
            fix_bounds=not args.no_bounds,
            min_font_pt=args.min_font,
        )
        if as_json:
            _emit_json({"success": True, **res})
        else:
            print("=== PPTX Auto-Fix Complete ===")
            print(
                f"Score: {res['before_score']}/100 ({res['before_grade']}) -> "
                f"{res['after_score']}/100 ({res['after_grade']})"
            )
            print(
                f"Issues: {res['before_issues']} -> {res['after_issues']} | "
                f"Fixes applied: {res['fixes_count']}"
            )
            print(f"Saved repaired deck to {res['output_path']}")
        return 0

    if cmd == "edit":
        res = edit_pptx_deck(
            source_pptx=args.source,
            output_pptx=args.output,
            operations=args.ops,
            run_lint=not args.no_lint,
        )
        if as_json:
            _emit_json({"success": True, **res})
        else:
            print("=== PPTX Deck Edit Complete ===")
            print(
                f"Operations applied: {res['operations_applied']} | "
                f"Slides: {res['before_slide_count']} -> {res['after_slide_count']}"
            )
            if "lint_score" in res:
                print(f"Post-edit Lint: {res['lint_score']}/100 (Grade {res['lint_grade']})")
            print(f"Saved edited deck to {res['output_path']}")
        return 0

    if cmd == "hydrate":
        res = hydrate_template(
            template_path=args.template,
            output_pptx=args.output,
            hydration_spec=args.spec,
            run_lint=not args.no_lint,
        )
        if as_json:
            _emit_json({"success": True, **res})
        else:
            print("=== Corporate Template Hydration Complete ===")
            print(
                f"Slides: {res['total_slides']} ({res['existing_slides_kept']} kept, "
                f"{res['slides_created']} created) | Placeholders filled: {res['placeholders_filled']} | "
                f"Tags replaced: {res['tags_replaced']}"
            )
            if "lint_score" in res:
                print(f"Post-hydration Lint: {res['lint_score']}/100 (Grade {res['lint_grade']})")
            print(f"Saved hydrated deck to {res['output_path']}")
        return 0

    if cmd == "from-markdown":
        abs_src = os.path.abspath(args.source)
        with open(abs_src, "r", encoding="utf-8") as f:
            md_text = f.read()
        abs_out = os.path.abspath(args.output)
        ok, msg, dsl = compile_markdown_deck(
            markdown_text=md_text,
            output_pptx=abs_out,
            theme=args.theme,
            auto_fix=not args.no_auto_fix,
            template_path=args.template,
        )
        saved_dsl_path: Optional[str] = None
        if args.save_dsl:
            saved_dsl_path = os.path.abspath(args.save_dsl)
            parent = os.path.dirname(saved_dsl_path)
            if parent:
                os.makedirs(parent, exist_ok=True)
            with open(saved_dsl_path, "w", encoding="utf-8") as f_dsl:
                f_dsl.write(dsl.to_json())

        if as_json:
            payload: Dict[str, Any] = {
                "success": ok,
                "source": abs_src,
                "output": abs_out,
                "title": dsl.meta.title,
                "theme": dsl.meta.theme_preset or args.theme,
                "slide_count": len(dsl.slides),
                "message": msg,
            }
            if saved_dsl_path:
                payload["dsl_output"] = saved_dsl_path
            _emit_json(payload)
        else:
            print(
                f"[{'SUCCESS' if ok else 'FAILURE'}] Compiled {len(dsl.slides)} slides "
                f"(theme={dsl.meta.theme_preset or args.theme}) -> {abs_out}"
            )
            if msg:
                print(f"  {msg}")
            if saved_dsl_path:
                print(f"  Saved PresentationDSL JSON to {saved_dsl_path}")
        return 0 if ok else 1

    if cmd == "themes":
        items = list_themes()
        if as_json:
            _emit_json({"count": len(items), "themes": items})
        else:
            print(f"=== Curated Themes ({len(items)}) ===")
            for item in items:
                mode = "dark" if item["is_dark"] else "light"
                print(
                    f"  - {item['name']} ({item['label']}, {mode}): "
                    f"primary={item['primary_color']}, bg={item['background_color']}, "
                    f"fonts={item['font_title']}/{item['font_body']}"
                )
                print(f"    {item['description']}")
        return 0

    if cmd == "blueprints":
        items = list_blueprints()
        if args.name:
            target = normalize_blueprint_name(args.name)
            items = [bp for bp in items if bp["name"] == target]
            if not items:
                err_msg = f"Unknown blueprint {args.name!r}."
                if as_json:
                    _emit_json({"success": False, "error": err_msg})
                else:
                    print(f"[ERROR] {err_msg}", file=sys.stderr)
                return 1
        if as_json:
            _emit_json({"count": len(items), "blueprints": items})
        else:
            print(f"=== Semantic Layout Blueprints ({len(items)}) ===")
            for bp in items:
                print(f"  - {bp['name']} ({bp['label']}): {bp['description']}")
                print(f"    Fields: {', '.join(bp.get('content_fields', []))}")
        return 0

    if cmd == "schema":
        schema = export_json_schema()
        if args.output:
            abs_out = os.path.abspath(args.output)
            os.makedirs(os.path.dirname(abs_out), exist_ok=True)
            with open(abs_out, "w", encoding="utf-8") as f:
                json.dump(schema, f, indent=2)
            if as_json:
                _emit_json(
                    {
                        "success": True,
                        "output": abs_out,
                        "title": schema.get("title", "PresentationDSL"),
                    }
                )
            else:
                print(f"Wrote PresentationDSL JSON Schema to {abs_out}")
        else:
            _emit_json(schema)
        return 0

    if cmd in ("sample", "sample-dsl"):
        dsl = create_sample_dsl()
        if args.output:
            abs_out = os.path.abspath(args.output)
            os.makedirs(os.path.dirname(abs_out), exist_ok=True)
            with open(abs_out, "w", encoding="utf-8") as f:
                f.write(dsl.to_json())
            if as_json:
                _emit_json(
                    {
                        "success": True,
                        "output": abs_out,
                        "title": dsl.meta.title,
                        "slides": len(dsl.slides),
                    }
                )
            else:
                print(f"Generated sample DSL ({len(dsl.slides)} slides) at {abs_out}")
        else:
            _emit_json(dsl.to_dict())
        return 0

    if cmd == "compile":
        ok, msg = compile_presentation_dsl(
            spec=args.spec,
            output_pptx_path=args.output,
            export_pdf=args.pdf,
            export_png=args.png,
            png_dir=args.png_dir,
            run_pre_check=not args.no_precheck,
            auto_fix=not args.no_auto_fix,
            renderer_backend=args.backend,
        )
        if as_json:
            _emit_json(
                {
                    "success": ok,
                    "output": os.path.abspath(args.output),
                    "message": msg,
                }
            )
        else:
            print(f"[{'SUCCESS' if ok else 'FAILURE'}] {msg}")
        return 0 if ok else 1

    if cmd == "audit":
        dsl = _load_dsl_file(args.spec)
        auditor = DeterministicGeometricAuditor(
            use_font_metrics=not args.no_font_metrics
        )
        report = auditor.audit_presentation(dsl)
        payload = report.to_dict()

        final_valid = report.is_valid
        if args.auto_fix and not report.is_valid:
            fixed_dsl, applied_patches, is_now_valid = auto_resolve_violations(
                dsl, auditor=auditor
            )
            final_valid = is_now_valid
            payload["auto_fixed"] = True
            payload["applied_patches_count"] = len(applied_patches)
            payload["applied_patches"] = applied_patches
            payload["is_valid_after_fix"] = is_now_valid
            if args.output:
                abs_out = os.path.abspath(args.output)
                os.makedirs(os.path.dirname(abs_out), exist_ok=True)
                with open(abs_out, "w", encoding="utf-8") as f_out:
                    f_out.write(fixed_dsl.to_json())
                payload["output"] = abs_out

        if as_json:
            _emit_json(payload)
        else:
            print(
                f"=== Geometric Audit: {report.valid_slides_count}/{report.total_slides} slides valid ==="
            )
            for s_id, s_rep in report.slide_reports.items():
                print(f"Slide [{s_id}]: {'PASS' if s_rep.is_valid else 'FAIL'}")
                print(
                    f"  Whitespace: {s_rep.whitespace_ratio * 100:.1f}% ({s_rep.whitespace_status}) | "
                    f"Balance X: {s_rep.visual_balance_x_offset:+.3f}, Y: {s_rep.visual_balance_y_offset:+.3f}"
                )
                for c in s_rep.collisions:
                    print(
                        f"  [COLLISION] {c.element_a_id} overlaps {c.element_b_id} (IoU: {c.iou:.3f})"
                    )
                for m in s_rep.margin_breaches:
                    print(
                        f"  [MARGIN] {m.element_id} violates {m.breach_type} "
                        f"({m.coordinate_value} vs {m.allowed_boundary})"
                    )
                for t in s_rep.text_overflows:
                    print(
                        f"  [OVERFLOW] {t.element_id} ratio: {t.overflow_ratio:.2f} "
                        f"(suggest {t.suggested_max_font_size}pt)"
                    )
            if args.auto_fix and not report.is_valid:
                print(
                    f"Auto-fix applied {payload['applied_patches_count']} patch(es). "
                    f"Valid after fix: {payload['is_valid_after_fix']}"
                )
                if args.output:
                    print(f"Saved repaired DSL to {payload['output']}")

        return 1 if (args.strict and not final_valid) else 0

    if cmd == "patch":
        dsl = _load_dsl_file(args.spec)
        auditor = DeterministicGeometricAuditor()
        applied_patches: List[Dict[str, Any]] = []

        if args.patches:
            patch_list = _load_patches_arg(args.patches)
            dsl = apply_patches(dsl, patch_list)
            applied_patches.extend(patch_list)

        if args.auto_fix or not args.patches:
            dsl, auto_patches, is_valid = auto_resolve_violations(
                dsl, max_iterations=args.max_iterations, auditor=auditor
            )
            applied_patches.extend(auto_patches)
        else:
            is_valid = auditor.audit_presentation(dsl).is_valid

        out_path: Optional[str] = None
        if args.output:
            out_path = os.path.abspath(args.output)
            os.makedirs(os.path.dirname(out_path), exist_ok=True)
            with open(out_path, "w", encoding="utf-8") as f_out:
                f_out.write(dsl.to_json())

        if as_json:
            result_obj: Dict[str, Any] = {
                "success": True,
                "is_valid": is_valid,
                "patches_applied": len(applied_patches),
                "patches": applied_patches,
            }
            if out_path:
                result_obj["output"] = out_path
            else:
                result_obj["dsl"] = dsl.to_dict()
            _emit_json(result_obj)
        else:
            print(
                f"Applied {len(applied_patches)} patch(es). Deck geometry valid: {is_valid}"
            )
            if out_path:
                print(f"Saved patched DSL to {out_path}")
        return 0

    if cmd in ("inventory", "inventory-template"):
        inv = inventory_template_media(args.source)
        if as_json:
            _emit_json(inv.to_dict())
        else:
            print(f"=== PPTX Media Inventory: {args.source} ===")
            print(f"Total File Size:    {inv.total_file_size_bytes / (1024 * 1024):.2f} MB")
            print(
                f"Total Media Files:  {inv.total_media_count} ({inv.total_media_bytes / (1024 * 1024):.2f} MB)"
            )
            print(
                f"Embedded Videos:    {inv.video_count} ({inv.video_bytes / (1024 * 1024):.2f} MB)"
            )
            print(
                f"Unreferenced Media: {inv.unreferenced_count} ({inv.unreferenced_bytes / (1024 * 1024):.2f} MB)"
            )
            if inv.media_items:
                print("Largest Assets:")
                for item in inv.media_items[:5]:
                    status = "REFERENCED" if item.is_referenced else "UNREFERENCED"
                    print(
                        f"  - {item.filename} ({item.extension}): "
                        f"{item.file_size_bytes:,} bytes [{status}]"
                    )
        return 0

    if cmd in ("optimize", "optimize-template"):
        res = optimize_template(
            source_pptx=args.source,
            output_pptx=args.output,
            strip_videos=not args.keep_videos,
            strip_unreferenced=not args.keep_unreferenced,
            video_strategy=args.video_strategy,
        )
        if as_json:
            _emit_json(res)
        else:
            print("=== Template Optimization Complete ===")
            print(f"Original Size:   {res['original_size_mb']} MB ({res['original_size_bytes']:,} bytes)")
            print(f"New Size:        {res['new_size_mb']} MB ({res['new_size_bytes']:,} bytes)")
            print(f"Space Saved:     {res['saved_mb']} MB ({res['saved_pct']}%)")
            print(f"Stubbed Videos:  {len(res['replaced_videos'])}")
            print(f"Removed Assets:  {res['removed_files_count']}")
        return 0

    if cmd == "render":
        out_dir = args.output_dir
        if not out_dir and not args.pdf:
            out_dir = f"{os.path.splitext(args.source)[0]}_slides"
        res = render_presentation(
            pptx_path=args.source,
            out_pdf_path=args.pdf,
            out_png_dir=out_dir,
            backend=args.backend,
            dpi=args.dpi,
            width=args.width,
            height=args.height,
        )
        if as_json:
            _emit_json(res.to_dict())
        else:
            print(f"[{'SUCCESS' if res.success else 'FAILURE'}] ({res.backend}) {res.message}")
            for p in res.image_paths:
                print(f"  - {p}")
        return 0 if res.success else 1

    if cmd == "visual-audit":
        dsl = _load_dsl_file(args.spec)
        auditor = EnvironmentGroundedAuditor(model=args.model)
        report = auditor.audit_rendered_deck(dsl, args.images_dir)
        if as_json:
            _emit_json(report.to_dict())
        else:
            mode = "Gemini VLM" if report.used_vlm else "Offline Heuristic"
            print(
                f"=== Visual Audit ({mode}): Average {report.average_score}/10 (Passed: {report.passed}) ==="
            )
            for s_id, score in report.slide_scores.items():
                print(
                    f"Slide [{s_id}]: Overall {score.overall_aesthetic_score}/10 "
                    f"| Hierarchy {score.visual_hierarchy_score} | Grid {score.alignment_grid_score}"
                )
                print(f"  Critique: {score.critique}")
        return 0

    if cmd == "improve":
        palette = THEMES[args.theme]
        improver = PresentationImprover(
            primary_color_hex=palette["primary"],
            secondary_color_hex=palette["secondary"],
            accent_color_hex=palette["accent"],
            highlight_red_hex=palette["highlight_red"],
        )
        ok, msg, stats = improver.improve_deck(
            input_pptx_path=args.source,
            output_pptx_path=args.output,
            convert_kpi_metrics=not args.no_kpi_convert,
            export_renders=False,
        )
        if as_json:
            _emit_json({"success": ok, "message": msg, "stats": stats})
        else:
            print(f"[{'SUCCESS' if ok else 'FAILURE'}] {msg}")
        return 0 if ok else 1

    parser.print_help()
    return 1


if __name__ == "__main__":
    sys.exit(main())
