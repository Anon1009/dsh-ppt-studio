"""Primary school Chinese (35-minute classroom) slide layouts and lesson planner."""

from __future__ import annotations

from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from fonts import fit_font_size, resolve_cjk_font, resolve_kaiti_font, set_run_font
from ppt_beautify import (
    WIDESCREEN_H,
    WIDESCREEN_W,
    _add_picture_fit,
    _add_rect,
    _add_rounded_card,
    _set_slide_bg,
    set_slide_notes,
)
from themes import get_theme, hex_to_pptx_rgb, is_dark_color, pick_contrast_color

CLASSROOM_LAYOUT_TYPES: tuple[str, ...] = (
    "story_opener",
    "hanzi_tianzige",
    "reading_passage",
    "poem_appreciation",
    "classroom_quiz",
    "lesson_wrapup",
)

GRADE_BANDS: dict[str, dict[str, Any]] = {
    "lower": {
        "id": "lower",
        "label": "低年级（1–2年级）",
        "showPinyinDefault": True,
        "maxCharsPerSlide": 35,
        "interactionIntervalMin": 5,
        "bodyPt": 26.0,
        "captionPt": 18.0,
        "titlePt": 34.0,
    },
    "middle": {
        "id": "middle",
        "label": "中年级（3–4年级）",
        "showPinyinDefault": True,
        "maxCharsPerSlide": 50,
        "interactionIntervalMin": 7,
        "bodyPt": 24.0,
        "captionPt": 18.0,
        "titlePt": 32.0,
    },
    "upper": {
        "id": "upper",
        "label": "高年级（5–6年级）",
        "showPinyinDefault": False,
        "maxCharsPerSlide": 65,
        "interactionIntervalMin": 9,
        "bodyPt": 24.0,
        "captionPt": 18.0,
        "titlePt": 32.0,
    },
}


def get_grade_band_config(grade_band: str | None) -> dict[str, Any]:
    key = (grade_band or "middle").strip().lower()
    if key not in GRADE_BANDS:
        raise ValueError(f"Unknown gradeBand '{grade_band}'. Expected: lower, middle, upper")
    return GRADE_BANDS[key]


def _add_classroom_text(
    slide: Any,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str,
    font_name: str,
    font_size_pt: float,
    color_hex: str,
    bold: bool = False,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    valign: MSO_ANCHOR = MSO_ANCHOR.TOP,
    line_spacing: float = 1.32,
    name: str | None = None,
    min_pt: float = 24.0,
    font_style: str = "sans",
    auto_fit: bool = True,
) -> Any:
    resolved_font = resolve_kaiti_font(font_name) if font_style == "kaiti" else resolve_cjk_font(font_name, style=font_style)
    actual_pt = (
        fit_font_size(text, width, height, font_size_pt, min_pt=min_pt, line_spacing=line_spacing)
        if auto_fit and text
        else float(font_size_pt)
    )
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    if name:
        tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(0.06)
    tf.margin_right = Inches(0.06)
    tf.margin_top = Inches(0.04)
    tf.margin_bottom = Inches(0.04)

    lines = text.split("\n") if text else [""]
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        if i > 0:
            p.space_before = Pt(6)
        run = p.add_run()
        run.text = line
        set_run_font(run, resolved_font)
        run.font.size = Pt(actual_pt)
        run.font.bold = bold
        run.font.color.rgb = hex_to_pptx_rgb(color_hex)
    return tb


def _add_pill_badge(
    slide: Any,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str,
    fill_hex: str,
    text_hex: str,
    font_name: str,
    font_pt: float = 18.0,
    radius: float = 0.35,
    name: str = "ClassroomBadge",
) -> Any:
    pill = _add_rounded_card(slide, left, top, width, height, fill_hex, None, radius=radius, name=name)
    tf = pill.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.08)
    tf.margin_right = Inches(0.08)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = text
    set_run_font(r, resolve_cjk_font(font_name, style="sans"))
    r.font.size = Pt(font_pt)
    r.font.bold = True
    r.font.color.rgb = hex_to_pptx_rgb(text_hex)
    return pill


def _add_classroom_header(
    slide: Any,
    theme: dict[str, Any],
    title: str,
    stage_badge: str | None = None,
    grade_label: str | None = None,
) -> float:
    colors = theme["colors"]
    typo = theme["typography"]
    ml = theme["layout"]["marginLeftIn"]
    mr = theme["layout"]["marginRightIn"]
    content_w = WIDESCREEN_W - ml - mr

    _add_rect(slide, 0, 0, WIDESCREEN_W, theme["layout"]["accentBarHeightIn"], colors["primary"], name="ClassroomHeaderBar")

    y = 0.38
    right_reserved = 0.0
    if stage_badge:
        badge_w = min(3.4, max(1.85, len(stage_badge) * 0.28 + 0.55))
        bx = WIDESCREEN_W - mr - badge_w
        _add_pill_badge(
            slide,
            bx,
            y + 0.06,
            badge_w,
            0.46,
            stage_badge,
            colors["accent"],
            pick_contrast_color(colors["accent"], colors["textOnDark"], "#1C231F"),
            typo["headingFont"],
            font_pt=18.0,
            name="ClassroomStageBadge",
        )
        right_reserved = badge_w + 0.25

    title_w = content_w - right_reserved
    _add_classroom_text(
        slide,
        ml,
        y,
        title_w,
        0.68,
        title,
        typo["headingFont"],
        max(30.0, typo["slideTitlePt"]),
        colors["primary"],
        bold=True,
        valign=MSO_ANCHOR.MIDDLE,
        min_pt=24.0,
        name="ClassroomTitle",
    )

    if grade_label:
        _add_classroom_text(
            slide,
            ml,
            WIDESCREEN_H - 0.50,
            3.8,
            0.38,
            grade_label,
            typo["bodyFont"],
            18.0,
            colors["textSecondary"],
            valign=MSO_ANCHOR.MIDDLE,
            min_pt=18.0,
            auto_fit=False,
            name="ClassroomFooterLabel",
        )

    line_y = y + 0.72
    _add_rect(slide, ml, line_y, content_w, 0.025, colors["border"], name="ClassroomDivider")
    return line_y + 0.20


def _add_classroom_page_num(slide: Any, theme: dict[str, Any], index: int, total: int) -> None:
    colors = theme["colors"]
    typo = theme["typography"]
    mr = theme["layout"]["marginRightIn"]
    _add_classroom_text(
        slide,
        WIDESCREEN_W - mr - 1.6,
        WIDESCREEN_H - 0.50,
        1.6,
        0.38,
        f"{index:02d} / {total:02d}",
        typo["bodyFont"],
        18.0,
        colors["textSecondary"],
        align=PP_ALIGN.RIGHT,
        valign=MSO_ANCHOR.MIDDLE,
        min_pt=18.0,
        auto_fit=False,
        name="ClassroomPageNumber",
    )


def _draw_tianzige_box(
    slide: Any,
    left: float,
    top: float,
    size: float,
    hanzi: str,
    pinyin: str,
    show_pinyin: bool,
    theme: dict[str, Any],
    char_font_pt: float = 96.0,
) -> None:
    """Draw a crisp vector Tianzige (田字格) with solid outer border, dashed crosshairs, pinyin, and Kaiti character."""
    colors = theme["colors"]
    kaiti_font = resolve_kaiti_font()
    grid_border_hex = colors["danger"] if colors["danger"] else "#B83B2A"

    # Optional pinyin above Tianzige
    if show_pinyin and pinyin:
        _add_classroom_text(
            slide,
            left - 0.15,
            top - 0.62,
            size + 0.30,
            0.54,
            pinyin,
            theme["typography"]["bodyFont"],
            26.0,
            colors["primary"],
            bold=True,
            align=PP_ALIGN.CENTER,
            valign=MSO_ANCHOR.BOTTOM,
            min_pt=20.0,
            auto_fit=True,
            name="ClassroomTianzigePinyin",
        )

    # Outer square
    outer = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(size), Inches(size))
    outer.name = "ClassroomTianzigeOuter"
    outer.fill.solid()
    outer.fill.fore_color.rgb = hex_to_pptx_rgb("#FFFFFF")
    outer.line.color.rgb = hex_to_pptx_rgb(grid_border_hex)
    outer.line.width = Pt(2.0)

    # Horizontal dashed centerline
    h_line = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT,
        Inches(left),
        Inches(top + size / 2),
        Inches(left + size),
        Inches(top + size / 2),
    )
    h_line.name = "ClassroomTianzigeHLine"
    h_line.line.color.rgb = hex_to_pptx_rgb(grid_border_hex)
    h_line.line.width = Pt(1.0)
    h_line.line.dash_style = MSO_LINE_DASH_STYLE.DASH

    # Vertical dashed centerline
    v_line = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT,
        Inches(left + size / 2),
        Inches(top),
        Inches(left + size / 2),
        Inches(top + size),
    )
    v_line.name = "ClassroomTianzigeVLine"
    v_line.line.color.rgb = hex_to_pptx_rgb(grid_border_hex)
    v_line.line.width = Pt(1.0)
    v_line.line.dash_style = MSO_LINE_DASH_STYLE.DASH

    # Centered Kaiti character
    _add_classroom_text(
        slide,
        left,
        top,
        size,
        size,
        hanzi[:1] if hanzi else "字",
        kaiti_font,
        char_font_pt,
        colors["textPrimary"],
        bold=False,
        align=PP_ALIGN.CENTER,
        valign=MSO_ANCHOR.MIDDLE,
        min_pt=48.0,
        font_style="kaiti",
        auto_fit=False,
        name="ClassroomTianzigeChar",
    )


def _add_highlighted_passage(
    slide: Any,
    left: float,
    top: float,
    width: float,
    height: float,
    lines: list[str],
    highlights: list[str],
    font_name: str,
    font_pt: float,
    text_color: str,
    highlight_color: str,
    line_spacing: float = 1.55,
) -> Any:
    """Render reading passage lines with generous line spacing and bold colored highlight spans."""
    resolved_font = resolve_cjk_font(font_name, style="sans")
    full_text = "\n".join(lines)
    actual_pt = fit_font_size(full_text, width, height, font_pt, min_pt=24.0, line_spacing=line_spacing)

    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tb.name = "ClassroomReadingText"
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.10)
    tf.margin_right = Inches(0.10)
    tf.margin_top = Inches(0.08)
    tf.margin_bottom = Inches(0.08)

    hi_terms = [h for h in highlights if h and h.strip()]

    for idx_line, line in enumerate(lines):
        p = tf.paragraphs[0] if idx_line == 0 else tf.add_paragraph()
        p.line_spacing = line_spacing
        if idx_line > 0:
            p.space_before = Pt(10)

        # Split line into (segment, is_highlighted) chunks
        segments: list[tuple[str, bool]] = [(line, False)]
        for term in hi_terms:
            next_segs: list[tuple[str, bool]] = []
            for seg_text, is_hi in segments:
                if is_hi or term not in seg_text:
                    next_segs.append((seg_text, is_hi))
                    continue
                parts = seg_text.split(term)
                for pi, part in enumerate(parts):
                    if part:
                        next_segs.append((part, False))
                    if pi < len(parts) - 1:
                        next_segs.append((term, True))
            segments = next_segs

        for seg_text, is_hi in segments:
            if not seg_text:
                continue
            r = p.add_run()
            r.text = seg_text
            set_run_font(r, resolved_font)
            r.font.size = Pt(actual_pt)
            r.font.bold = is_hi
            r.font.color.rgb = hex_to_pptx_rgb(highlight_color if is_hi else text_color)
    return tb


def build_classroom_layout_on_slides(
    prs: Any,
    layout_type: str,
    data: dict[str, Any],
    theme: dict[str, Any],
    grade_band: str = "middle",
    start_slide_index: int = 1,
    total_slides_hint: int | None = None,
    show_page_number: bool = True,
) -> list[Any]:
    """Append 1 (or 2 for classroom_quiz) primary-Chinese slides to `prs` and return created slides."""
    if layout_type not in CLASSROOM_LAYOUT_TYPES:
        valid = ", ".join(CLASSROOM_LAYOUT_TYPES)
        raise ValueError(f"Unsupported classroom layout '{layout_type}'. Supported: {valid}")

    band = get_grade_band_config(grade_band)
    colors = theme["colors"]
    typo = theme["typography"]
    ml = theme["layout"]["marginLeftIn"]
    mr = theme["layout"]["marginRightIn"]
    gutter = theme["layout"]["gutterIn"]
    content_w = WIDESCREEN_W - ml - mr
    show_pinyin = bool(data.get("showPinyin", band["showPinyinDefault"]))
    blank_layout = prs.slide_layouts[min(6, len(prs.slide_layouts) - 1)]

    created_slides: list[Any] = []

    if layout_type == "story_opener":
        slide = prs.slides.add_slide(blank_layout)
        created_slides.append(slide)
        _set_slide_bg(slide, colors["background"])
        _add_rect(slide, 0, 0, WIDESCREEN_W, 0.10, colors["primary"], name="ClassroomTopBar")

        left_w = 5.45
        left_h = 5.65
        left_y = 0.90
        _add_rounded_card(slide, ml, left_y, left_w, left_h, colors["surfaceAlt"], colors["border"], 0.06, name="ClassroomVisualBox", border_pt=1.2)
        img_path = data.get("imagePath")
        if img_path and Path(str(img_path)).exists():
            _add_picture_fit(slide, str(img_path), ml + 0.16, left_y + 0.16, left_w - 0.32, left_h - 0.32)
        else:
            scene_hint = str(data.get("sceneHint", "仔细看图，\n你看到了谁？"))
            _add_pill_badge(
                slide,
                ml + 0.45,
                left_y + 0.65,
                left_w - 0.90,
                0.90,
                str(data.get("sceneBadge", "看图猜一猜")),
                colors["primary"],
                pick_contrast_color(colors["primary"], colors["textOnDark"], "#1C231F"),
                typo["headingFont"],
                font_pt=26.0,
                radius=0.18,
                name="ClassroomSceneBadge",
            )
            _add_classroom_text(
                slide,
                ml + 0.45,
                left_y + 2.05,
                left_w - 0.90,
                2.60,
                scene_hint,
                typo["bodyFont"],
                28.0,
                colors["textPrimary"],
                align=PP_ALIGN.CENTER,
                valign=MSO_ANCHOR.MIDDLE,
                line_spacing=1.45,
                min_pt=24.0,
                name="ClassroomSceneHint",
            )

        rx = ml + left_w + 0.38
        rw = content_w - left_w - 0.38
        badge_txt = str(data.get("stageBadge", f"趣导入 · {band['label']}"))
        _add_pill_badge(
            slide,
            rx,
            left_y,
            min(rw, 4.4),
            0.52,
            badge_txt,
            colors["accent"],
            pick_contrast_color(colors["accent"], colors["textOnDark"], "#1C231F"),
            typo["headingFont"],
            font_pt=18.5,
            name="ClassroomStageBadge",
        )
        _add_classroom_text(
            slide,
            rx,
            left_y + 0.72,
            rw,
            1.45,
            str(data.get("title", "有趣的语文课")),
            typo["headingFont"],
            42.0,
            colors["primary"],
            bold=True,
            valign=MSO_ANCHOR.MIDDLE,
            min_pt=30.0,
            name="ClassroomStoryTitle",
        )
        if data.get("subtitle"):
            _add_classroom_text(
                slide,
                rx,
                left_y + 2.22,
                rw,
                0.65,
                str(data["subtitle"]),
                typo["bodyFont"],
                24.0,
                colors["textSecondary"],
                min_pt=20.0,
                name="ClassroomSubtitle",
            )

        questions = data.get("questions", [])
        if not questions and data.get("prompt"):
            questions = [str(data["prompt"])]
        if not questions:
            questions = ["小朋友，你见过这样的画面吗？", "猜猜今天的故事会发生什么？"]
        q_text = "\n".join(f"•  {q}" for q in questions[:2])
        _add_rounded_card(slide, rx, left_y + 3.10, rw, 2.50, colors["surface"], colors["border"], 0.06, border_pt=1.2)
        _add_rect(slide, rx, left_y + 3.10, 0.12, 2.50, colors["secondary"])
        _add_classroom_text(
            slide,
            rx + 0.28,
            left_y + 3.25,
            rw - 0.44,
            2.20,
            q_text,
            typo["bodyFont"],
            band["bodyPt"],
            colors["textPrimary"],
            valign=MSO_ANCHOR.MIDDLE,
            line_spacing=1.42,
            min_pt=24.0,
        )

    elif layout_type == "hanzi_tianzige":
        slide = prs.slides.add_slide(blank_layout)
        created_slides.append(slide)
        _set_slide_bg(slide, colors["background"])
        top_y = _add_classroom_header(
            slide,
            theme,
            str(data.get("title", "我会认，我会写")),
            stage_badge=str(data.get("stageBadge", "初读识字")),
            grade_label=band["label"],
        )

        raw_chars = data.get("characters", [])
        if not raw_chars and data.get("char"):
            raw_chars = [data]
        if not raw_chars:
            raw_chars = [{
                "char": "春",
                "pinyin": "chūn",
                "radical": "日",
                "structure": "上下结构",
                "words": ["春天", "春风"],
                "trickyStroke": "上面是三横，别少写一横！",
            }]
        chars = raw_chars[:3]
        n = len(chars)

        if n == 1:
            ch = chars[0]
            box_size = 3.20
            box_x = ml + 0.55
            box_y = top_y + 1.05
            _draw_tianzige_box(
                slide,
                box_x,
                box_y,
                box_size,
                str(ch.get("char", "字")),
                str(ch.get("pinyin", "")),
                show_pinyin=show_pinyin,
                theme=theme,
                char_font_pt=112.0,
            )

            info_x = box_x + box_size + 0.65
            info_w = WIDESCREEN_W - mr - info_x
            meta_parts = []
            if ch.get("structure"):
                meta_parts.append(f"结构：{ch['structure']}")
            if ch.get("radical"):
                meta_parts.append(f"部首：{ch['radical']}")
            if ch.get("strokeCount"):
                meta_parts.append(f"共 {ch['strokeCount']} 画")
            if meta_parts:
                _add_rounded_card(slide, info_x, top_y + 0.35, info_w, 0.95, colors["surface"], colors["border"], 0.06)
                _add_classroom_text(
                    slide,
                    info_x + 0.24,
                    top_y + 0.42,
                    info_w - 0.48,
                    0.80,
                    "   |   ".join(meta_parts),
                    typo["bodyFont"],
                    24.0,
                    colors["textPrimary"],
                    bold=True,
                    valign=MSO_ANCHOR.MIDDLE,
                    min_pt=24.0,
                )

            words = ch.get("words", [])
            if words:
                _add_rounded_card(slide, info_x, top_y + 1.52, info_w, 1.20, colors["surfaceAlt"], colors["border"], 0.06)
                _add_classroom_text(
                    slide,
                    info_x + 0.24,
                    top_y + 1.62,
                    info_w - 0.48,
                    1.00,
                    "组词：" + "  ·  ".join(str(w) for w in words[:4]),
                    typo["bodyFont"],
                    26.0,
                    colors["primary"],
                    bold=True,
                    valign=MSO_ANCHOR.MIDDLE,
                    min_pt=24.0,
                )

            tricky = str(ch.get("trickyStroke", ch.get("tip", "写的时候先看清田字格里的位置，把字写端正！")))
            _add_rounded_card(slide, info_x, top_y + 2.96, info_w, 1.85, "#FEF2F2", colors["danger"], 0.06, border_pt=1.5)
            _add_rounded_card(slide, info_x + 0.20, top_y + 3.14, 1.95, 0.46, colors["danger"], None, 0.30)
            _add_classroom_text(
                slide,
                info_x + 0.24,
                top_y + 3.14,
                1.87,
                0.46,
                "易错笔画红标",
                typo["headingFont"],
                18.0,
                "#FFFFFF",
                bold=True,
                align=PP_ALIGN.CENTER,
                valign=MSO_ANCHOR.MIDDLE,
                min_pt=18.0,
                auto_fit=False,
                name="ClassroomTrickyBadge",
            )
            _add_classroom_text(
                slide,
                info_x + 0.24,
                top_y + 3.70,
                info_w - 0.48,
                1.00,
                tricky,
                typo["bodyFont"],
                24.0,
                colors["danger"],
                bold=True,
                valign=MSO_ANCHOR.MIDDLE,
                min_pt=24.0,
            )
        else:
            col_w = (content_w - gutter * (n - 1)) / n
            box_size = 2.15 if n == 3 else 2.55
            for i, ch in enumerate(chars):
                cx = ml + i * (col_w + gutter)
                _add_rounded_card(slide, cx, top_y + 0.10, col_w, 5.20, colors["surface"], colors["border"], 0.05)
                bx = cx + (col_w - box_size) / 2
                by = top_y + 0.85
                _draw_tianzige_box(
                    slide,
                    bx,
                    by,
                    box_size,
                    str(ch.get("char", "字")),
                    str(ch.get("pinyin", "")),
                    show_pinyin=show_pinyin,
                    theme=theme,
                    char_font_pt=80.0 if n == 3 else 92.0,
                )
                words = ch.get("words", [])
                words_str = " / ".join(str(w) for w in words[:2])
                if words_str:
                    _add_classroom_text(
                        slide,
                        cx + 0.16,
                        by + box_size + 0.18,
                        col_w - 0.32,
                        0.56,
                        words_str,
                        typo["bodyFont"],
                        24.0,
                        colors["primary"],
                        bold=True,
                        align=PP_ALIGN.CENTER,
                        valign=MSO_ANCHOR.MIDDLE,
                        min_pt=24.0,
                    )
                tricky = str(ch.get("trickyStroke", ""))
                if tricky:
                    _add_rounded_card(slide, cx + 0.16, by + box_size + 0.82, col_w - 0.32, 1.15, "#FEF2F2", colors["danger"], 0.08, border_pt=1.2)
                    _add_classroom_text(
                        slide,
                        cx + 0.24,
                        by + box_size + 0.88,
                        col_w - 0.48,
                        1.02,
                        tricky,
                        typo["bodyFont"],
                        24.0,
                        colors["danger"],
                        bold=True,
                        align=PP_ALIGN.CENTER,
                        valign=MSO_ANCHOR.MIDDLE,
                        min_pt=24.0,
                    )

    elif layout_type == "reading_passage":
        slide = prs.slides.add_slide(blank_layout)
        created_slides.append(slide)
        _set_slide_bg(slide, colors["background"])
        top_y = _add_classroom_header(
            slide,
            theme,
            str(data.get("title", "读一读，想一想")),
            stage_badge=str(data.get("stageBadge", "精读品味")),
            grade_label=band["label"],
        )

        avail_h = WIDESCREEN_H - top_y - 0.72
        left_w = content_w * 0.59
        right_w = content_w - left_w - gutter
        rx = ml + left_w + gutter

        _add_rounded_card(slide, ml, top_y, left_w, avail_h, colors["surface"], colors["border"], 0.05, border_pt=1.2)
        _add_rect(slide, ml, top_y, 0.12, avail_h, colors["primary"])

        passage = data.get("passage", data.get("lines", ["春风轻轻吹过，小草探出绿绿的小脑袋。"]))
        lines = [str(x) for x in passage] if isinstance(passage, list) else [ln for ln in str(passage).splitlines() if ln.strip()]
        highlights = [str(h) for h in data.get("highlights", [])]
        _add_highlighted_passage(
            slide,
            ml + 0.28,
            top_y + 0.22,
            left_w - 0.46,
            avail_h - 0.44,
            lines=lines,
            highlights=highlights,
            font_name=typo["bodyFont"],
            font_pt=max(26.0, band["bodyPt"]),
            text_color=colors["textPrimary"],
            highlight_color=colors["accent"],
            line_spacing=1.55,
        )

        raw_annos = data.get("annotations", [])[:3]
        if not raw_annos:
            raw_annos = [
                {"tag": "朗读提示", "text": "读到画横线的词，声音轻一点、慢一点。"},
                {"tag": "想一想", "text": "你眼前好像看到了什么画面？"},
            ]
        annos = [a if isinstance(a, dict) else {"tag": f"批注 {i + 1}", "text": str(a)} for i, a in enumerate(raw_annos)]
        n_a = len(annos)
        gap_y = 0.22
        a_h = (avail_h - gap_y * (n_a - 1)) / n_a

        for i, anno in enumerate(annos):
            ay = top_y + i * (a_h + gap_y)
            bubble_c = colors["chartPalette"][i % len(colors["chartPalette"])]
            _add_rounded_card(slide, rx, ay, right_w, a_h, colors["surfaceAlt"], bubble_c, 0.08, border_pt=1.5)
            tag_txt = str(anno.get("tag", f"小气泡 {i + 1}"))
            _add_rounded_card(slide, rx + 0.18, ay + 0.14, min(2.3, right_w - 0.36), 0.42, bubble_c, None, 0.30)
            _add_classroom_text(
                slide,
                rx + 0.22,
                ay + 0.14,
                min(2.3, right_w - 0.36) - 0.08,
                0.42,
                tag_txt,
                typo["headingFont"],
                18.0,
                pick_contrast_color(bubble_c, colors["textOnDark"], "#1C231F"),
                bold=True,
                align=PP_ALIGN.CENTER,
                valign=MSO_ANCHOR.MIDDLE,
                min_pt=18.0,
                auto_fit=False,
                name="ClassroomBubbleTag",
            )
            _add_classroom_text(
                slide,
                rx + 0.22,
                ay + 0.64,
                right_w - 0.44,
                max(0.65, a_h - 0.78),
                str(anno.get("text", "")),
                typo["bodyFont"],
                24.0,
                colors["textPrimary"],
                valign=MSO_ANCHOR.MIDDLE,
                line_spacing=1.35,
                min_pt=24.0,
            )

    elif layout_type == "poem_appreciation":
        slide = prs.slides.add_slide(blank_layout)
        created_slides.append(slide)
        _set_slide_bg(slide, colors["background"])
        top_y = _add_classroom_header(
            slide,
            theme,
            str(data.get("title", "古诗赏析")),
            stage_badge=str(data.get("stageBadge", "精读品味")),
            grade_label=band["label"],
        )

        avail_h = WIDESCREEN_H - top_y - 0.72
        poem_w = content_w * 0.56
        side_w = content_w - poem_w - gutter
        sx = ml + poem_w + gutter

        _add_rounded_card(slide, ml, top_y, poem_w, avail_h, colors["surface"], colors["primary"], 0.04, border_pt=1.5)
        poem_title = str(data.get("poemTitle", data.get("title", "春晓")))
        poet = str(data.get("author", ""))
        _add_classroom_text(
            slide,
            ml + 0.24,
            top_y + 0.22,
            poem_w - 0.48,
            0.62,
            poem_title,
            resolve_kaiti_font(),
            34.0,
            colors["primary"],
            bold=True,
            align=PP_ALIGN.CENTER,
            valign=MSO_ANCHOR.MIDDLE,
            min_pt=26.0,
            font_style="kaiti",
        )
        if poet:
            _add_classroom_text(
                slide,
                ml + 0.24,
                top_y + 0.84,
                poem_w - 0.48,
                0.42,
                poet,
                typo["bodyFont"],
                20.0,
                colors["textSecondary"],
                align=PP_ALIGN.CENTER,
                valign=MSO_ANCHOR.MIDDLE,
                min_pt=18.0,
                auto_fit=False,
                name="ClassroomPoetLabel",
            )

        poem_lines = [str(ln) for ln in data.get("poemLines", ["春眠不觉晓，", "处处闻啼鸟。", "夜来风雨声，", "花落知多少。"])]
        pinyin_lines = [str(p) for p in data.get("pinyinLines", [])]

        body_top = top_y + (1.36 if poet else 1.00)
        body_h = avail_h - (1.56 if poet else 1.20)
        if show_pinyin and pinyin_lines and len(pinyin_lines) == len(poem_lines):
            row_h = body_h / len(poem_lines)
            for idx_l, (pl, py) in enumerate(zip(poem_lines, pinyin_lines)):
                ry = body_top + idx_l * row_h
                _add_classroom_text(slide, ml + 0.24, ry, poem_w - 0.48, row_h * 0.38, py, typo["bodyFont"], 18.0, colors["textSecondary"], align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.BOTTOM, min_pt=18.0, auto_fit=False, name="ClassroomPinyinLine")
                _add_classroom_text(slide, ml + 0.24, ry + row_h * 0.36, poem_w - 0.48, row_h * 0.64, pl, resolve_kaiti_font(), 30.0, colors["textPrimary"], align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.TOP, min_pt=24.0, font_style="kaiti")
        else:
            _add_classroom_text(
                slide,
                ml + 0.28,
                body_top,
                poem_w - 0.56,
                body_h,
                "\n".join(poem_lines),
                resolve_kaiti_font(),
                32.0,
                colors["textPrimary"],
                align=PP_ALIGN.CENTER,
                valign=MSO_ANCHOR.MIDDLE,
                line_spacing=1.55,
                min_pt=24.0,
                font_style="kaiti",
            )

        # Right side: imagery card + key word gloss card
        card_gap = 0.24
        card_h = (avail_h - card_gap) / 2
        imagery = str(data.get("imagery", "闭上眼睛想一想，这首诗里听到了什么声音？"))
        gloss_items = data.get("gloss", ["晓：天刚亮的时候", "闻：听见"])
        gloss_txt = "\n".join(str(g) for g in gloss_items[:3]) if isinstance(gloss_items, list) else str(gloss_items)

        for idx_c, (heading, content_txt, accent_c) in enumerate([
            ("画面想一想", imagery, colors["secondary"]),
            ("字词懂一懂", gloss_txt, colors["accent"]),
        ]):
            cy = top_y + idx_c * (card_h + card_gap)
            _add_rounded_card(slide, sx, cy, side_w, card_h, colors["surfaceAlt"], colors["border"], 0.06, border_pt=1.2)
            _add_rounded_card(slide, sx + 0.20, cy + 0.16, 2.25, 0.46, accent_c, None, 0.30)
            _add_classroom_text(
                slide,
                sx + 0.24,
                cy + 0.16,
                2.17,
                0.46,
                heading,
                typo["headingFont"],
                18.5,
                pick_contrast_color(accent_c, colors["textOnDark"], "#1C231F"),
                bold=True,
                align=PP_ALIGN.CENTER,
                valign=MSO_ANCHOR.MIDDLE,
                min_pt=18.0,
                auto_fit=False,
                name="ClassroomPoemCardTag",
            )
            _add_classroom_text(
                slide,
                sx + 0.24,
                cy + 0.74,
                side_w - 0.48,
                card_h - 0.90,
                content_txt,
                typo["bodyFont"],
                24.0,
                colors["textPrimary"],
                valign=MSO_ANCHOR.MIDDLE,
                line_spacing=1.38,
                min_pt=24.0,
            )

    elif layout_type == "classroom_quiz":
        # Automatically generate PAIRED slides: Slide 1 = Question, Slide 2 = Answer Reveal
        question = str(data.get("question", "想一想，下面哪一个词语用得最合适？"))
        options = [str(o) for o in data.get("options", ["A. 轻轻地", "B. 慢慢地", "C. 急忙忙"])][:4]
        correct_idx = int(data.get("correctIndex", 0))
        if correct_idx < 0 or correct_idx >= len(options):
            correct_idx = 0
        explanation = str(data.get("explanation", "真棒！结合课文句子再读一遍，意思最通顺！"))
        stage_badge = str(data.get("stageBadge", "闯关小问答"))

        for is_reveal in (False, True):
            slide = prs.slides.add_slide(blank_layout)
            created_slides.append(slide)
            _set_slide_bg(slide, colors["background"])
            hdr_title = str(data.get("title", "课堂小闯关")) + (" · 揭晓答案" if is_reveal else " · 举手抢答")
            top_y = _add_classroom_header(
                slide,
                theme,
                hdr_title,
                stage_badge="揭晓答案" if is_reveal else stage_badge,
                grade_label=band["label"],
            )

            # Question card
            _add_rounded_card(slide, ml, top_y, content_w, 1.35, colors["surface"], colors["primary"], 0.06, border_pt=1.5)
            _add_classroom_text(
                slide,
                ml + 0.30,
                top_y + 0.12,
                content_w - 0.60,
                1.10,
                question,
                typo["headingFont"],
                28.0,
                colors["textPrimary"],
                bold=True,
                valign=MSO_ANCHOR.MIDDLE,
                min_pt=24.0,
            )

            # Options grid (2 columns when >= 3 options, else 2 wide buttons)
            opt_top = top_y + 1.58
            cols = 2 if len(options) >= 2 else 1
            rows = (len(options) + cols - 1) // cols
            opt_area_h = 2.40 if is_reveal else 2.85
            gap_y = 0.22
            opt_h = (opt_area_h - gap_y * (rows - 1)) / rows
            opt_w = (content_w - gutter * (cols - 1)) / cols

            for oi, opt_txt in enumerate(options):
                r_i = oi // cols
                c_i = oi % cols
                ox = ml + c_i * (opt_w + gutter)
                oy = opt_top + r_i * (opt_h + gap_y)
                is_correct = is_reveal and oi == correct_idx

                if is_correct:
                    card_bg = "#DCFCE7"
                    border_c = colors["success"]
                    border_w = 2.5
                    txt_c = "#14532D"
                    display_txt = f"✓  {opt_txt}"
                elif is_reveal:
                    card_bg = colors["surface"]
                    border_c = colors["border"]
                    border_w = 1.0
                    txt_c = colors["textSecondary"]
                    display_txt = opt_txt
                else:
                    card_bg = colors["surfaceAlt"]
                    border_c = colors["border"]
                    border_w = 1.2
                    txt_c = colors["textPrimary"]
                    display_txt = opt_txt

                _add_rounded_card(slide, ox, oy, opt_w, opt_h, card_bg, border_c, 0.08, border_pt=border_w)
                _add_classroom_text(
                    slide,
                    ox + 0.24,
                    oy + 0.10,
                    opt_w - 0.48,
                    opt_h - 0.20,
                    display_txt,
                    typo["headingFont"] if is_correct else typo["bodyFont"],
                    25.0,
                    txt_c,
                    bold=is_correct,
                    valign=MSO_ANCHOR.MIDDLE,
                    min_pt=24.0,
                )

            # Bottom banner: interactive prompt on question slide, explanation on reveal slide
            banner_y = opt_top + opt_area_h + 0.24
            banner_h = max(0.85, WIDESCREEN_H - banner_y - 0.62)
            if is_reveal:
                _add_rounded_card(slide, ml, banner_y, content_w, banner_h, "#ECFDF5", colors["success"], 0.08, border_pt=1.5)
                _add_classroom_text(
                    slide,
                    ml + 0.28,
                    banner_y + 0.08,
                    content_w - 0.56,
                    banner_h - 0.16,
                    f"小锦囊：{explanation}",
                    typo["bodyFont"],
                    24.0,
                    "#14532D",
                    bold=True,
                    valign=MSO_ANCHOR.MIDDLE,
                    min_pt=24.0,
                    name="ClassroomQuizHint",
                )
            else:
                hint_txt = str(data.get("promptHint", "同桌商量 10 秒，举手抢答！"))
                _add_rounded_card(slide, ml, banner_y, content_w, banner_h, colors["surfaceAlt"], colors["accent"], 0.08, border_pt=1.2)
                _add_classroom_text(
                    slide,
                    ml + 0.28,
                    banner_y + 0.08,
                    content_w - 0.56,
                    banner_h - 0.16,
                    hint_txt,
                    typo["bodyFont"],
                    24.0,
                    colors["primary"],
                    bold=True,
                    align=PP_ALIGN.CENTER,
                    valign=MSO_ANCHOR.MIDDLE,
                    min_pt=24.0,
                    name="ClassroomQuizHint",
                )

    elif layout_type == "lesson_wrapup":
        slide = prs.slides.add_slide(blank_layout)
        created_slides.append(slide)
        _set_slide_bg(slide, colors["background"])
        top_y = _add_classroom_header(
            slide,
            theme,
            str(data.get("title", "今天我学会了")),
            stage_badge=str(data.get("stageBadge", "小结任务")),
            grade_label=band["label"],
        )

        learnings = [str(x) for x in data.get("learnings", ["认识了本课的新生字", "把课文读通顺、读出感情"])][:3]
        n_l = len(learnings)
        card_w = (content_w - gutter * (n_l - 1)) / n_l
        card_h = 2.65
        for i, item in enumerate(learnings):
            cx = ml + i * (card_w + gutter)
            c = colors["chartPalette"][i % len(colors["chartPalette"])]
            _add_rounded_card(slide, cx, top_y + 0.08, card_w, card_h, colors["surface"], colors["border"], 0.06, border_pt=1.2)
            _add_rect(slide, cx + 0.05, top_y + 0.08, card_w - 0.10, 0.10, c)
            _add_classroom_text(
                slide,
                cx + 0.24,
                top_y + 0.30,
                card_w - 0.48,
                0.46,
                f"收获 {i + 1}",
                typo["headingFont"],
                20.0,
                c,
                bold=True,
                min_pt=18.0,
                auto_fit=False,
                name="ClassroomLearningBadge",
            )
            _add_classroom_text(
                slide,
                cx + 0.24,
                top_y + 0.82,
                card_w - 0.48,
                card_h - 1.00,
                item,
                typo["bodyFont"],
                24.0,
                colors["textPrimary"],
                valign=MSO_ANCHOR.MIDDLE,
                line_spacing=1.35,
                min_pt=24.0,
            )

        hw_y = top_y + card_h + 0.38
        hw_h = WIDESCREEN_H - hw_y - 0.68
        homework = data.get("homework", ["把今天的故事大声读给爸爸妈妈听。"])
        hw_txt = "\n".join(f"★  {h}" for h in (homework if isinstance(homework, list) else [str(homework)])[:2])
        _add_rounded_card(slide, ml, hw_y, content_w, hw_h, colors["surfaceAlt"], colors["accent"], 0.06, border_pt=1.5)
        _add_pill_badge(
            slide,
            ml + 0.24,
            hw_y + 0.18,
            2.25,
            0.48,
            "回家小任务",
            colors["accent"],
            pick_contrast_color(colors["accent"], colors["textOnDark"], "#1C231F"),
            typo["headingFont"],
            font_pt=18.5,
            radius=0.30,
            name="ClassroomHomeworkBadge",
        )
        _add_classroom_text(
            slide,
            ml + 0.28,
            hw_y + 0.74,
            content_w - 0.56,
            hw_h - 0.88,
            hw_txt,
            typo["bodyFont"],
            24.0,
            colors["textPrimary"],
            bold=True,
            valign=MSO_ANCHOR.MIDDLE,
            line_spacing=1.35,
            min_pt=24.0,
        )

    # Apply page numbers & speaker notes
    total_count = total_slides_hint or (start_slide_index + len(created_slides) - 1)
    for offset, s in enumerate(created_slides):
        if show_page_number and layout_type != "story_opener":
            _add_classroom_page_num(s, theme, start_slide_index + offset, total_count)
        if data.get("speakerNotes") or data.get("durationMin") is not None:
            per_slide_dur = (
                round(float(data["durationMin"]) / len(created_slides), 1)
                if data.get("durationMin") is not None
                else None
            )
            notes_str = str(data.get("speakerNotes", ""))
            if layout_type == "classroom_quiz" and offset == 1 and notes_str:
                notes_str = "【揭晓答案】请回答对的同学说一说自己的理由，全班鼓掌鼓励！\n" + notes_str
            set_slide_notes(s, notes_str, per_slide_dur)

    return created_slides


def apply_classroom_layout(
    pptx_path: str,
    layout_type: str,
    data: dict[str, Any],
    theme_id: str = "warm-storybook",
    grade_band: str = "middle",
    output_path: str | None = None,
) -> dict[str, Any]:
    """Create or append a primary-Chinese classroom slide (or paired quiz slides) to a .pptx."""
    target_in = Path(pptx_path)
    target_out = Path(output_path) if output_path else target_in
    target_out.parent.mkdir(parents=True, exist_ok=True)

    if target_in.exists():
        prs = Presentation(str(target_in))
    else:
        prs = Presentation()
        prs.slide_width = Inches(WIDESCREEN_W)
        prs.slide_height = Inches(WIDESCREEN_H)

    theme = get_theme(theme_id)
    start_idx = len(prs.slides) + 1
    slides = build_classroom_layout_on_slides(
        prs=prs,
        layout_type=layout_type,
        data=data,
        theme=theme,
        grade_band=grade_band,
        start_slide_index=start_idx,
    )
    prs.save(str(target_out))

    indices = list(range(start_idx, start_idx + len(slides)))
    return {
        "outputPath": str(target_out),
        "layoutType": layout_type,
        "theme": theme["id"],
        "gradeBand": grade_band,
        "slideIndex": indices[0],
        "slideIndices": indices,
        "slidesAdded": len(slides),
        "totalSlides": len(prs.slides),
    }


def plan_chinese_lesson(
    title: str,
    grade_band: str = "middle",
    lesson_minutes: int = 35,
    theme_id: str | None = None,
    genre: str = "story",
    author: str | None = None,
    hanzi_list: list[dict[str, Any]] | None = None,
    passage_lines: list[str] | None = None,
    highlights: list[str] | None = None,
    poem_lines: list[str] | None = None,
    quiz_item: dict[str, Any] | None = None,
    homework: list[str] | None = None,
    output_path: str | None = None,
) -> dict[str, Any]:
    """Generate a 35-minute 5-stage primary Chinese lesson plan and executable ppt_build_deck Blueprint."""
    band = get_grade_band_config(grade_band)
    total_min = max(20, min(45, int(lesson_minutes or 35)))
    chosen_theme = theme_id or ("ink-ricepaper" if genre == "poem" else "warm-storybook")

    if total_min == 35:
        durs = [3, 7, 13, 6, 6]
    else:
        raw = [total_min * r for r in (3 / 35, 7 / 35, 13 / 35, 6 / 35, 6 / 35)]
        durs = [max(2, round(x)) for x in raw]
        diff = total_min - sum(durs)
        durs[2] = max(4, durs[2] + diff)

    t0 = 0
    stages = [
        {"stage": "趣导入", "range": f"{t0}–{t0 + durs[0]}min", "durationMin": durs[0], "goal": "看图聊生活，一分钟勾起好奇心"},
        {"stage": "初读识字", "range": f"{t0 + durs[0]}–{t0 + durs[0] + durs[1]}min", "durationMin": durs[1], "goal": "读准字音，田字格学写重点生字"},
        {"stage": "精读品味", "range": f"{t0 + sum(durs[:2])}–{t0 + sum(durs[:3])}min", "durationMin": durs[2], "goal": "朗读重点句段，想象画面说感受"},
        {"stage": "闯关写字", "range": f"{t0 + sum(durs[:3])}–{t0 + sum(durs[:4])}min", "durationMin": durs[3], "goal": "趣味问答互动，巩固字词和坐姿"},
        {"stage": "小结任务", "range": f"{t0 + sum(durs[:4])}–{total_min}min", "durationMin": durs[4], "goal": "一句话回顾收获，布置有趣小任务"},
    ]

    chars = hanzi_list or [
        {"char": "春", "pinyin": "chūn", "radical": "日", "structure": "上下结构", "words": ["春天", "春风"], "trickyStroke": "三横要写匀！"},
        {"char": "芽", "pinyin": "yá", "radical": "艹", "structure": "上下结构", "words": ["嫩芽", "发芽"], "trickyStroke": "竖折要站稳！"},
    ]

    slides_bp: list[dict[str, Any]] = []

    # Stage 1: 趣导入
    slides_bp.append({
        "layout": "story_opener",
        "section": "趣导入",
        "durationMin": durs[0],
        "speakerNotes": (
            f"【时间】{durs[0]}分钟\n"
            f"【老师怎么说】同学们，今天我们一起走进《{title}》。先看左边的画面，你最先注意到什么？\n"
            "【互动追问】请 2 位同学举手说说自己的小发现。\n"
            "【板书】在黑板正中写下课题，带着大家齐读两遍。"
        ),
        "data": {
            "title": f"《{title}》",
            "subtitle": author or f"{band['label']} · 语文课",
            "stageBadge": f"趣导入 · {durs[0]}分钟",
            "sceneHint": "看一看，\n说说你的发现",
            "questions": ["你见过这画面吗？", "猜猜会发生啥？"],
        },
    })

    # Stage 2: 初读识字
    slides_bp.append({
        "layout": "hanzi_tianzige",
        "section": "初读识字",
        "durationMin": durs[1],
        "speakerNotes": (
            f"【时间】{durs[1]}分钟\n"
            "【老师怎么说】先把生字读准，再看田字格里每一笔住在哪里。伸出右手食指，跟老师一起书空。\n"
            "【提醒】头正、身直、足安，描一个写两个，别着急。"
        ),
        "data": {
            "title": "田字格写好字",
            "stageBadge": f"初读识字 · {durs[1]}分钟",
            "showPinyin": band["showPinyinDefault"],
            "characters": chars[:2],
        },
    })

    # Stage 3: 精读品味
    if genre == "poem":
        slides_bp.append({
            "layout": "poem_appreciation",
            "section": "精读品味",
            "durationMin": durs[2],
            "speakerNotes": (
                f"【时间】{durs[2]}分钟\n"
                "【老师怎么说】咱们先跟着节拍慢读一遍，再闭上眼睛想一想，这几句诗像不像一幅画？\n"
                "【互动追问】你最喜欢哪一句？读给大家听一听！"
            ),
            "data": {
                "title": "读古诗，想画面",
                "poemTitle": title,
                "author": author or "",
                "stageBadge": f"精读品味 · {durs[2]}分钟",
                "showPinyin": band["showPinyinDefault"],
                "poemLines": poem_lines or ["春眠不觉晓，", "处处闻啼鸟。", "夜来风雨声，", "花落知多少。"],
                "imagery": "你听到了啥声音？",
                "gloss": ["晓：天亮", "闻：听见"],
            },
        })
    else:
        default_passage = passage_lines or [
            "春风轻轻吹，小草探出头。",
            "小鸟唱起歌：春天来啦！",
        ]
        slides_bp.append({
            "layout": "reading_passage",
            "section": "精读品味",
            "durationMin": durs[2],
            "speakerNotes": (
                f"【时间】{durs[2]}分钟\n"
                "【老师怎么说】请大家轻声读一读左边的句子，圈出让你觉得很有意思的词。\n"
                "【互动追问】如果把亮色标出的词换掉，听起来还有那么可爱吗？"
            ),
            "data": {
                "title": "读句子，品画面",
                "stageBadge": f"精读品味 · {durs[2]}分钟",
                "passage": default_passage,
                "highlights": highlights or ["轻轻", "探出", "唱起歌"],
                "annotations": [
                    {"tag": "朗读贴士", "text": "亮色词读轻快！"},
                    {"tag": "聊一聊", "text": "你最爱哪一句？"},
                ],
            },
        })

    # Stage 4: 闯关写字 (paired question + answer reveal)
    q = quiz_item or {
        "question": "读课文时，怎么做最好？",
        "options": ["A. 边读边想画面", "B. 越快越好", "C. 跳过生字"],
        "correctIndex": 0,
        "explanation": "边读边在心里画画，最有趣！",
    }
    slides_bp.append({
        "layout": "classroom_quiz",
        "section": "闯关写字",
        "durationMin": durs[3],
        "speakerNotes": (
            f"【时间】{durs[3]}分钟\n"
            "【老师怎么说】现在进入小闯关！先别急着喊，和同桌小声商量 10 秒钟，手势比出你的答案。\n"
            "【翻页】等大部分同学举手后，再翻到下一页揭晓答案。"
        ),
        "data": {
            "title": "课堂小闯关",
            "stageBadge": f"闯关写字 · {durs[3]}分钟",
            **q,
        },
    })

    # Stage 5: 小结任务
    slides_bp.append({
        "layout": "lesson_wrapup",
        "section": "小结任务",
        "durationMin": durs[4],
        "speakerNotes": (
            f"【时间】{durs[4]}分钟\n"
            "【老师怎么说】这节课马上就结束啦，谁能用一句话说说自己最大的收获？\n"
            "【收尾】下课后把今天的故事读给家人听，明天来分享哦！"
        ),
        "data": {
            "title": "今天我学会了",
            "stageBadge": f"小结任务 · {durs[4]}分钟",
            "learnings": ["会写本课新生字", "把句子读出画面"],
            "homework": homework or [f"把《{title}》读给家人听。"],
        },
    })

    blueprint = {
        "outputPath": output_path or f"{title}-35min-课件.pptx",
        "theme": chosen_theme,
        "title": f"《{title}》{total_min}分钟语文课件",
        "showHeaderNav": False,
        "showPageNumbers": True,
        "auditProfile": "primary_chinese",
        "gradeBand": band["id"],
        "targetMinutes": total_min,
        "slides": slides_bp,
    }

    return {
        "lessonTitle": title,
        "gradeBand": band["id"],
        "gradeLabel": band["label"],
        "lessonMinutes": total_min,
        "theme": chosen_theme,
        "gradeRules": {
            "showPinyinDefault": band["showPinyinDefault"],
            "maxCharsPerSlide": band["maxCharsPerSlide"],
            "interactionIntervalMin": band["interactionIntervalMin"],
            "minBodyPt": 24,
            "minAuxPt": 18,
        },
        "stages": stages,
        "blueprint": blueprint,
    }
