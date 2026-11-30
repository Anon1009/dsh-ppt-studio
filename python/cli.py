"""Unified JSON stdin CLI entrypoint for DeepSeek Harness PPT Studio plugins."""

from __future__ import annotations

import json
import sys
from pathlib import Path
from typing import Any

# Ensure sibling modules resolve cleanly regardless of caller CWD.
PYTHON_DIR = Path(__file__).resolve().parent
if str(PYTHON_DIR) not in sys.path:
    sys.path.insert(0, str(PYTHON_DIR))


def dispatch(command: str, payload: dict[str, Any]) -> dict[str, Any]:
    if command == "audit":
        from ppt_audit import audit_pptx

        return audit_pptx(
            input_path=payload["inputPath"],
            profile=payload.get("profile", "general"),
            grade_band=payload.get("gradeBand"),
            target_minutes=payload.get("targetMinutes"),
        )

    if command == "inspect":
        from ppt_inspect import inspect_pptx

        return inspect_pptx(payload["inputPath"])

    if command == "beautify":
        from ppt_beautify import beautify_pptx

        return beautify_pptx(
            input_path=payload["inputPath"],
            output_path=payload.get("outputPath"),
            theme_id=payload.get("theme", "executive-navy"),
            options=payload.get("options"),
        )

    if command == "apply_layout":
        from ppt_beautify import apply_layout

        return apply_layout(
            pptx_path=payload["pptxPath"],
            layout_type=payload["layoutType"],
            data=payload.get("data", {}),
            theme_id=payload.get("theme", "executive-navy"),
            output_path=payload.get("outputPath"),
        )

    if command == "build_deck":
        from ppt_deck import build_deck

        return build_deck(
            output_path=payload["outputPath"],
            slides=payload["slides"],
            theme_id=payload.get("theme", "executive-navy"),
            title=payload.get("title"),
            show_header_nav=bool(payload.get("showHeaderNav", True)),
            show_page_numbers=bool(payload.get("showPageNumbers", True)),
            audit_profile=payload.get("auditProfile", "general"),
            grade_band=payload.get("gradeBand"),
            target_minutes=payload.get("targetMinutes"),
            dpi=int(payload.get("dpi", 300)),
        )

    if command == "redesign_slide":
        from ppt_beautify import redesign_slide

        return redesign_slide(
            input_path=payload["inputPath"],
            slide_index=int(payload["slideIndex"]),
            layout_type=payload.get("layoutType", "auto"),
            theme_id=payload.get("theme", "executive-navy"),
            data=payload.get("data"),
            output_path=payload.get("outputPath"),
            preserve_visuals=bool(payload.get("preserveVisuals", True)),
        )

    if command == "extract_theme":
        from themes import extract_theme_from_pptx

        return extract_theme_from_pptx(
            input_path=payload["inputPath"],
            theme_id=payload.get("themeId"),
            theme_name=payload.get("themeName"),
            audience=payload.get("audience"),
            save=bool(payload.get("save", True)),
        )

    if command == "render_preview":
        from ppt_preview import render_preview

        return render_preview(
            input_path=payload["inputPath"],
            output_dir=payload.get("outputDir"),
            dpi=int(payload.get("dpi", 150)),
            columns=int(payload.get("columns", 2)),
            make_contact_sheet=bool(payload.get("makeContactSheet", True)),
        )

    if command == "generate_chart":
        from ppt_visuals import generate_chart

        return generate_chart(
            output_path=payload.get("outputPath"),
            chart_type=payload["chartType"],
            categories=payload["categories"],
            series=payload["series"],
            theme_id=payload.get("theme", "executive-navy"),
            title=payload.get("title"),
            subtitle=payload.get("subtitle"),
            unit=payload.get("unit"),
            dpi=int(payload.get("dpi", 300)),
            transparent=bool(payload.get("transparent", False)),
            width_in=float(payload.get("widthIn", 7.6)),
            height_in=float(payload.get("heightIn", 4.6)),
            insert_into=payload.get("insertInto"),
            mode=payload.get("mode", "image"),
        )

    if command == "generate_diagram":
        from ppt_visuals import generate_diagram

        return generate_diagram(
            output_path=payload["outputPath"],
            diagram_type=payload["diagramType"],
            spec=payload.get("spec", {}),
            theme_id=payload.get("theme", "executive-navy"),
            title=payload.get("title"),
            dpi=int(payload.get("dpi", 300)),
            transparent=bool(payload.get("transparent", False)),
            width_in=float(payload.get("widthIn", 9.0)),
            height_in=float(payload.get("heightIn", 5.2)),
            insert_into=payload.get("insertInto"),
        )

    if command == "plan_chinese_lesson":
        from ppt_classroom import plan_chinese_lesson

        return plan_chinese_lesson(
            title=payload["title"],
            grade_band=payload.get("gradeBand", "middle"),
            lesson_minutes=int(payload.get("lessonMinutes", 35)),
            theme_id=payload.get("theme"),
            genre=payload.get("genre", "story"),
            author=payload.get("author"),
            hanzi_list=payload.get("hanziList"),
            passage_lines=payload.get("passageLines"),
            highlights=payload.get("highlights"),
            poem_lines=payload.get("poemLines"),
            quiz_item=payload.get("quizItem"),
            homework=payload.get("homework"),
            output_path=payload.get("outputPath"),
        )

    if command == "apply_classroom_layout":
        from ppt_classroom import apply_classroom_layout

        return apply_classroom_layout(
            pptx_path=payload["pptxPath"],
            layout_type=payload["layoutType"],
            data=payload.get("data", {}),
            theme_id=payload.get("theme", "warm-storybook"),
            grade_band=payload.get("gradeBand", "middle"),
            output_path=payload.get("outputPath"),
        )

    raise ValueError(f"Unknown PPT Studio CLI command: {command}")


def main() -> int:
    if len(sys.argv) < 2:
        sys.stderr.write("Usage: cli.py <command>\n")
        return 2
    command = sys.argv[1]
    raw = sys.stdin.read()
    try:
        payload = json.loads(raw) if raw.strip() else {}
        result = dispatch(command, payload)
        sys.stdout.write(json.dumps(result, ensure_ascii=False))
        return 0
    except Exception as exc:
        sys.stderr.write(json.dumps({"error": str(exc), "type": type(exc).__name__}, ensure_ascii=False))
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
