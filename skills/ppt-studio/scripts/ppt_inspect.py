"""Structured PPTX reader (ppt_inspect): extracts slide dimensions, titles, bullets, visuals, and speaker notes."""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

EMU_PER_INCH = 914400

_DURATION_PATTERNS = (
    re.compile(r"(?:预计用时|用时|时长|耗时|时间)\s*[:：]?\s*(\d+(?:\.\d+)?)\s*(?:分钟|分|min|mins|m\b)", re.IGNORECASE),
    re.compile(r"[\[【\(（]\s*(\d+(?:\.\d+)?)\s*(?:分钟|分|min|mins)\s*[\]】\)）]", re.IGNORECASE),
    re.compile(r"\b(\d+(?:\.\d+)?)\s*(?:分钟|min|mins)\b", re.IGNORECASE),
)


def parse_duration_minutes(notes_text: str) -> float | None:
    """Extract an estimated duration in minutes from speaker notes if present."""
    if not notes_text:
        return None
    for pat in _DURATION_PATTERNS:
        m = pat.search(notes_text)
        if m:
            try:
                return float(m.group(1))
            except ValueError:
                continue
    return None


def _aspect_label(ratio: float) -> str:
    if abs(ratio - (16 / 9)) <= 0.06:
        return "16:9"
    if abs(ratio - (4 / 3)) <= 0.06:
        return "4:3"
    if abs(ratio - (16 / 10)) <= 0.06:
        return "16:10"
    return f"{ratio:.2f}:1"


def _walk_shapes(shapes: Any) -> list[Any]:
    result: list[Any] = []
    for s in shapes:
        result.append(s)
        if s.shape_type == MSO_SHAPE_TYPE.GROUP:
            try:
                result.extend(_walk_shapes(s.shapes))
            except Exception:
                pass
    return result


def _extract_slide_notes(slide: Any) -> str:
    try:
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            return slide.notes_slide.notes_text_frame.text.strip()
    except Exception:
        pass
    return ""


def _looks_like_page_number(text: str, top_in: float, sh: float) -> bool:
    cleaned = text.strip()
    if top_in <= sh - 0.85:
        return False
    return bool(re.fullmatch(r"\d{1,3}(?:\s*/\s*\d{1,3})?", cleaned))


def inspect_pptx(input_path: str) -> dict[str, Any]:
    """Read a .pptx presentation and return structured metadata and per-slide content."""
    path = Path(input_path)
    if not path.exists():
        raise FileNotFoundError(f"PPTX file not found: {input_path}")

    prs = Presentation(str(path))
    sw = round((prs.slide_width or 0) / EMU_PER_INCH, 3)
    sh = round((prs.slide_height or 0) / EMU_PER_INCH, 3)
    ratio = round(sw / sh, 3) if sh > 0 else 0.0

    slides_out: list[dict[str, Any]] = []
    total_chars = 0
    total_images = 0
    total_tables = 0
    total_charts = 0
    slides_with_notes = 0
    total_duration_min = 0.0
    has_any_duration = False

    for idx, slide in enumerate(prs.slides, start=1):
        all_shapes = _walk_shapes(slide.shapes)
        image_count = 0
        table_count = 0
        chart_count = 0
        group_count = 0

        title_candidates: list[tuple[int, float, str]] = []
        body_lines: list[str] = []
        slide_chars = 0

        for s in all_shapes:
            stype = s.shape_type
            if stype == MSO_SHAPE_TYPE.GROUP:
                group_count += 1
                continue
            if stype == MSO_SHAPE_TYPE.PICTURE:
                image_count += 1
            if getattr(s, "has_table", False):
                table_count += 1
            if getattr(s, "has_chart", False):
                chart_count += 1

            if getattr(s, "has_text_frame", False):
                raw_txt = s.text_frame.text.strip()
                if not raw_txt:
                    continue
                top_in = (s.top or 0) / EMU_PER_INCH
                if _looks_like_page_number(raw_txt, top_in, sh):
                    continue
                slide_chars += len(raw_txt)

                # Determine max font size in this text frame
                max_pt = 0.0
                for p in s.text_frame.paragraphs:
                    for r in p.runs:
                        if r.text.strip() and r.font.size:
                            max_pt = max(max_pt, float(r.font.size.pt))

                is_title_placeholder = (
                    getattr(s, "is_placeholder", False)
                    and getattr(getattr(s, "placeholder_format", None), "idx", -1) == 0
                )
                is_named_title = (s.name or "") in {"PPTStudioTitle", "ClassroomTitle", "ClassroomStoryTitle"}
                if is_title_placeholder or is_named_title:
                    title_candidates.append((0, top_in, raw_txt.splitlines()[0].strip()))
                elif top_in < 2.2 and (max_pt >= 20 or len(raw_txt) <= 50):
                    title_candidates.append((1, top_in, raw_txt.splitlines()[0].strip()))

                for p in s.text_frame.paragraphs:
                    line = p.text.strip()
                    if line:
                        body_lines.append(line)

        title = ""
        if title_candidates:
            title_candidates.sort(key=lambda item: (item[0], item[1]))
            title = title_candidates[0][2]

        # Remove exact title line from bullets list for cleaner summary
        bullets: list[str] = []
        title_removed = False
        for line in body_lines:
            if not title_removed and title and line == title:
                title_removed = True
                continue
            bullets.append(line)

        notes = _extract_slide_notes(slide)
        if notes:
            slides_with_notes += 1
        duration_min = parse_duration_minutes(notes)
        if duration_min is not None:
            total_duration_min += duration_min
            has_any_duration = True

        total_chars += slide_chars
        total_images += image_count
        total_tables += table_count
        total_charts += chart_count

        layout_name = ""
        try:
            layout_name = slide.slide_layout.name or ""
        except Exception:
            layout_name = ""

        slides_out.append({
            "slideIndex": idx,
            "layoutName": layout_name,
            "title": title,
            "bullets": bullets,
            "charCount": slide_chars,
            "shapeCount": len(all_shapes),
            "imageCount": image_count,
            "tableCount": table_count,
            "chartCount": chart_count,
            "groupCount": group_count,
            "speakerNotes": notes,
            "estimatedDurationMin": duration_min,
        })

    return {
        "path": str(path),
        "slideCount": len(prs.slides),
        "slideWidthIn": sw,
        "slideHeightIn": sh,
        "aspectRatio": ratio,
        "aspectLabel": _aspect_label(ratio),
        "summary": {
            "totalTextChars": total_chars,
            "totalImages": total_images,
            "totalTables": total_tables,
            "totalCharts": total_charts,
            "slidesWithNotes": slides_with_notes,
            "totalEstimatedDurationMin": round(total_duration_min, 1) if has_any_duration else None,
        },
        "slides": slides_out,
    }
