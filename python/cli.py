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

from ppt_audit import audit_pptx
from ppt_beautify import apply_layout, beautify_pptx
from ppt_visuals import generate_chart, generate_diagram


def dispatch(command: str, payload: dict[str, Any]) -> dict[str, Any]:
    if command == "audit":
        return audit_pptx(payload["inputPath"])
    if command == "beautify":
        return beautify_pptx(
            input_path=payload["inputPath"],
            output_path=payload.get("outputPath"),
            theme_id=payload.get("theme", "executive-navy"),
            options=payload.get("options"),
        )
    if command == "apply_layout":
        return apply_layout(
            pptx_path=payload["pptxPath"],
            layout_type=payload["layoutType"],
            data=payload.get("data", {}),
            theme_id=payload.get("theme", "executive-navy"),
            output_path=payload.get("outputPath"),
        )
    if command == "generate_chart":
        return generate_chart(
            output_path=payload["outputPath"],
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
        )
    if command == "generate_diagram":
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
