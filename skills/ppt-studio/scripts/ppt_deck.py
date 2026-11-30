"""One-shot Blueprint JSON -> cohesive .pptx deck builder (ppt_build_deck) with embedded visuals and auto-audit."""

from __future__ import annotations

import tempfile
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.util import Inches

from ppt_audit import audit_pptx
from ppt_beautify import (
    GENERAL_LAYOUT_TYPES,
    WIDESCREEN_H,
    WIDESCREEN_W,
    build_layout_on_slide,
    set_slide_notes,
)
from ppt_classroom import CLASSROOM_LAYOUT_TYPES, build_classroom_layout_on_slides
from themes import get_theme


def _count_blueprint_slides(slides_spec: list[dict[str, Any]]) -> int:
    total = 0
    for item in slides_spec:
        layout = str(item.get("layout", item.get("layoutType", ""))).strip()
        total += 2 if layout == "classroom_quiz" else 1
    return total


def build_deck(
    output_path: str,
    slides: list[dict[str, Any]],
    theme_id: str = "executive-navy",
    title: str | None = None,
    show_header_nav: bool = True,
    show_page_numbers: bool = True,
    audit_profile: str = "general",
    grade_band: str | None = None,
    target_minutes: int | None = None,
    dpi: int = 300,
) -> dict[str, Any]:
    """Build a complete, style-consistent 16:9 .pptx deck from a Blueprint JSON specification."""
    if not slides:
        raise ValueError("slides must be a non-empty list")

    out_path = Path(output_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    theme = get_theme(theme_id)

    prs = Presentation()
    prs.slide_width = Inches(WIDESCREEN_W)
    prs.slide_height = Inches(WIDESCREEN_H)
    if title:
        try:
            prs.core_properties.title = str(title)
        except Exception:
            pass

    blank_layout = prs.slide_layouts[min(6, len(prs.slide_layouts) - 1)]
    total_slides = _count_blueprint_slides(slides)
    current_slide_idx = 1
    total_duration = 0.0
    has_duration = False
    layouts_used: list[str] = []
    visuals_generated = 0
    current_section: str | None = None

    with tempfile.TemporaryDirectory() as tmp_dir:
        tmp_path = Path(tmp_dir)

        for spec_idx, slide_spec in enumerate(slides):
            layout_type = str(slide_spec.get("layout", slide_spec.get("layoutType", ""))).strip()
            if not layout_type:
                raise ValueError(f"Slide #{spec_idx + 1} is missing 'layout'")

            data = dict(slide_spec.get("data") or {})
            section = slide_spec.get("section") or data.get("headerNav")
            if section:
                current_section = str(section)

            duration_min = slide_spec.get("durationMin", data.get("durationMin"))
            if duration_min is not None:
                total_duration += float(duration_min)
                has_duration = True
                data["durationMin"] = float(duration_min)

            speaker_notes = slide_spec.get("speakerNotes", data.get("speakerNotes"))
            if speaker_notes:
                data["speakerNotes"] = str(speaker_notes)

            # Optional inline visual spec (chart or diagram)
            visual = slide_spec.get("visual")
            pending_native_chart: dict[str, Any] | None = None
            pending_extra_image: tuple[str, dict[str, Any]] | None = None

            if isinstance(visual, dict) and visual.get("kind"):
                v_kind = str(visual["kind"]).strip().lower()
                if v_kind == "chart":
                    from ppt_visuals import NATIVE_CHART_TYPES, generate_chart

                    v_mode = str(visual.get("mode", "image")).strip().lower()
                    v_chart_type = str(visual.get("chartType", "bar"))
                    if v_mode == "native" and v_chart_type in NATIVE_CHART_TYPES:
                        pending_native_chart = visual
                        if layout_type == "chart_with_insights":
                            data["_hasNativeVisual"] = True
                    else:
                        img_file = tmp_path / f"visual_chart_{spec_idx}.png"
                        generate_chart(
                            output_path=str(img_file),
                            chart_type=v_chart_type,
                            categories=visual.get("categories", []),
                            series=visual.get("series", []),
                            theme_id=theme["id"],
                            title=visual.get("title"),
                            subtitle=visual.get("subtitle"),
                            unit=visual.get("unit"),
                            dpi=int(visual.get("dpi", dpi)),
                            transparent=bool(visual.get("transparent", False)),
                            width_in=float(visual.get("widthIn", 7.4)),
                            height_in=float(visual.get("heightIn", 4.5)),
                            mode="image",
                        )
                        visuals_generated += 1
                        if layout_type in {"chart_with_insights", "story_opener"} and not data.get("imagePath"):
                            data["imagePath"] = str(img_file)
                        else:
                            pending_extra_image = (str(img_file), visual)

                elif v_kind == "diagram":
                    from ppt_visuals import generate_diagram

                    img_file = tmp_path / f"visual_diagram_{spec_idx}.png"
                    generate_diagram(
                        output_path=str(img_file),
                        diagram_type=str(visual.get("diagramType", "flowchart")),
                        spec=visual.get("spec", {}),
                        theme_id=theme["id"],
                        title=visual.get("title"),
                        dpi=int(visual.get("dpi", dpi)),
                        transparent=bool(visual.get("transparent", False)),
                        width_in=float(visual.get("widthIn", 8.4)),
                        height_in=float(visual.get("heightIn", 4.8)),
                    )
                    visuals_generated += 1
                    if layout_type in {"chart_with_insights", "story_opener"} and not data.get("imagePath"):
                        data["imagePath"] = str(img_file)
                    else:
                        pending_extra_image = (str(img_file), visual)

            # Render slide(s)
            if layout_type in CLASSROOM_LAYOUT_TYPES:
                created = build_classroom_layout_on_slides(
                    prs=prs,
                    layout_type=layout_type,
                    data=data,
                    theme=theme,
                    grade_band=grade_band or str(slide_spec.get("gradeBand", "middle")),
                    start_slide_index=current_slide_idx,
                    total_slides_hint=total_slides,
                    show_page_number=show_page_numbers,
                )
                target_slide = created[0]
                current_slide_idx += len(created)
            elif layout_type in GENERAL_LAYOUT_TYPES:
                target_slide = prs.slides.add_slide(blank_layout)
                nav_text = current_section if (show_header_nav and current_section) else None
                build_layout_on_slide(
                    slide=target_slide,
                    layout_type=layout_type,
                    data=data,
                    theme=theme,
                    slide_index=current_slide_idx,
                    total_slides=total_slides,
                    header_nav=nav_text,
                    show_page_number=show_page_numbers,
                )
                current_slide_idx += 1
            else:
                valid = ", ".join(GENERAL_LAYOUT_TYPES + CLASSROOM_LAYOUT_TYPES)
                raise ValueError(f"Unsupported slide layout '{layout_type}'. Supported: {valid}")

            layouts_used.append(layout_type)

            # Embed native chart or extra image onto target_slide
            if pending_native_chart is not None:
                from ppt_visuals import add_native_chart_to_slide

                ml = theme["layout"]["marginLeftIn"]
                mr = theme["layout"]["marginRightIn"]
                content_w = WIDESCREEN_W - ml - mr
                default_left = ml + 0.18 if layout_type == "chart_with_insights" else ml + 0.3
                default_top = 1.85 if layout_type == "chart_with_insights" else 1.80
                default_w = (content_w * 0.61 - 0.36) if layout_type == "chart_with_insights" else (content_w - 0.6)
                default_h = 4.65
                add_native_chart_to_slide(
                    slide=target_slide,
                    chart_type=str(pending_native_chart.get("chartType", "bar")),
                    categories=pending_native_chart.get("categories", []),
                    series=pending_native_chart.get("series", []),
                    theme=theme,
                    left_in=float(pending_native_chart.get("leftIn", default_left)),
                    top_in=float(pending_native_chart.get("topIn", default_top)),
                    width_in=float(pending_native_chart.get("widthIn", default_w)),
                    height_in=float(pending_native_chart.get("heightIn", default_h)),
                    title=pending_native_chart.get("title"),
                )
                visuals_generated += 1

            if pending_extra_image is not None:
                img_path_str, v_cfg = pending_extra_image
                target_slide.shapes.add_picture(
                    img_path_str,
                    Inches(float(v_cfg.get("leftIn", 0.8))),
                    Inches(float(v_cfg.get("topIn", 1.8))),
                    width=Inches(float(v_cfg.get("embedWidthIn", 6.8))),
                )

            # Ensure notes exist if caller passed notes only at top-level
            if layout_type in GENERAL_LAYOUT_TYPES and (speaker_notes or duration_min is not None):
                set_slide_notes(target_slide, speaker_notes, float(duration_min) if duration_min is not None else None)

        prs.save(str(out_path))

    # Automatically run ppt_audit on the generated deck
    effective_profile = audit_profile
    if effective_profile == "general" and any(lt in CLASSROOM_LAYOUT_TYPES for lt in layouts_used):
        effective_profile = "primary_chinese"

    audit_report = audit_pptx(
        str(out_path),
        profile=effective_profile,
        grade_band=grade_band,
        target_minutes=target_minutes,
    )

    return {
        "outputPath": str(out_path),
        "theme": theme["id"],
        "slideCount": len(prs.slides),
        "layoutsUsed": layouts_used,
        "visualsGenerated": visuals_generated,
        "totalDurationMin": round(total_duration, 1) if has_duration else None,
        "audit": audit_report,
    }
