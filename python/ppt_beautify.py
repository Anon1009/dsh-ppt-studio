"""Non-destructive PPTX beautifier, 12-layout archetype builder, widescreen migrator, and slide redesigner."""

from __future__ import annotations

import io
import tempfile
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.enum.dml import MSO_FILL_TYPE
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from fonts import fit_font_size, resolve_cjk_font, set_run_font
from ppt_audit import audit_pptx
from themes import (
    blend_hex,
    get_theme,
    hex_to_pptx_rgb,
    is_dark_color,
    pick_contrast_color,
    pptx_rgb_to_hex,
    wcag_contrast_ratio,
)

EMU_PER_INCH = 914400
WIDESCREEN_W = 13.333
WIDESCREEN_H = 7.5


def _ensure_wcag_fg(desired_fg: str, bg_hex: str, min_ratio: float = 4.6) -> str:
    """Guarantee desired foreground color meets WCAG contrast against bg_hex by nudging toward dark/light."""
    if wcag_contrast_ratio(desired_fg, bg_hex) >= min_ratio:
        return desired_fg
    target = "#FFFFFF" if is_dark_color(bg_hex) else "#0F172A"
    for step in (0.25, 0.45, 0.65, 0.85, 1.0):
        cand = blend_hex(desired_fg, target, step)
        if wcag_contrast_ratio(cand, bg_hex) >= min_ratio:
            return cand
    return pick_contrast_color(bg_hex, "#FFFFFF", "#000000")

GENERAL_LAYOUT_TYPES: tuple[str, ...] = (
    "cover",
    "section_divider",
    "agenda",
    "kpi_cards",
    "bento_grid",
    "two_column_comparison",
    "timeline_steps",
    "chart_with_insights",
    "styled_table",
    "quote_highlight",
    "takeaways",
    "closing",
)


def _extract_fill_hex(fill: Any) -> str | None:
    try:
        if fill.type == MSO_FILL_TYPE.SOLID:
            return pptx_rgb_to_hex(fill.fore_color.rgb)
    except Exception:
        return None
    return None


def _is_cover_slide(slide: Any, idx: int) -> bool:
    if idx != 1:
        return False
    if any(getattr(s, "has_chart", False) or getattr(s, "has_table", False) for s in slide.shapes):
        return False
    text_shapes = [s for s in slide.shapes if getattr(s, "has_text_frame", False) and s.text_frame.text.strip()]
    return len(text_shapes) <= 4


def _set_slide_bg(slide: Any, hex_color: str) -> None:
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = hex_to_pptx_rgb(hex_color)


def set_slide_notes(slide: Any, notes: str | None = None, duration_min: float | None = None) -> None:
    """Write speaker notes (and optional duration tag) to a slide's notes pane."""
    parts: list[str] = []
    notes_clean = (notes or "").strip()
    if duration_min is not None:
        dur_str = f"{int(duration_min)}" if float(duration_min).is_integer() else f"{duration_min:.1f}"
        if f"{dur_str}分钟" not in notes_clean and f"{dur_str}min" not in notes_clean.lower():
            parts.append(f"[预计用时: {dur_str} 分钟]")
    if notes_clean:
        parts.append(notes_clean)
    if not parts:
        return
    notes_slide = slide.notes_slide
    tf = notes_slide.notes_text_frame
    tf.text = "\n".join(parts)


def _add_rounded_card(
    slide: Any,
    left: float,
    top: float,
    width: float,
    height: float,
    fill_hex: str,
    border_hex: str | None = None,
    radius: float = 0.04,
    name: str | None = None,
    border_pt: float = 0.75,
) -> Any:
    shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(left),
        Inches(top),
        Inches(width),
        Inches(height),
    )
    if name:
        shape.name = name
    try:
        shape.adjustments[0] = radius
    except Exception:
        pass
    shape.fill.solid()
    shape.fill.fore_color.rgb = hex_to_pptx_rgb(fill_hex)
    if border_hex:
        shape.line.color.rgb = hex_to_pptx_rgb(border_hex)
        shape.line.width = Pt(border_pt)
    else:
        shape.line.fill.background()
    return shape


def _add_rect(
    slide: Any,
    left: float,
    top: float,
    width: float,
    height: float,
    fill_hex: str,
    name: str | None = None,
) -> Any:
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(left),
        Inches(top),
        Inches(width),
        Inches(height),
    )
    if name:
        shape.name = name
    shape.fill.solid()
    shape.fill.fore_color.rgb = hex_to_pptx_rgb(fill_hex)
    shape.line.fill.background()
    return shape


def _add_textbox(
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
    line_spacing: float = 1.22,
    name: str | None = None,
    auto_fit: bool = True,
    min_pt: float = 10.5,
    latin_font: str | None = None,
) -> Any:
    resolved_font = resolve_cjk_font(font_name, style="sans")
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
            p.space_before = Pt(4)
        run = p.add_run()
        run.text = line
        set_run_font(run, resolved_font, latin_font=latin_font)
        run.font.size = Pt(actual_pt)
        run.font.bold = bold
        run.font.color.rgb = hex_to_pptx_rgb(color_hex)
    return tb


def _add_slide_header(
    slide: Any,
    theme: dict[str, Any],
    title: str,
    subtitle: str | None = None,
    kicker: str | None = None,
    header_nav: str | None = None,
) -> float:
    colors = theme["colors"]
    typo = theme["typography"]
    layout = theme["layout"]
    ml = layout["marginLeftIn"]
    mr = layout["marginRightIn"]
    content_w = WIDESCREEN_W - ml - mr

    _add_rect(slide, 0, 0, WIDESCREEN_W, layout["accentBarHeightIn"], colors["primary"], name="PPTStudioHeaderBar")

    y = layout["marginTopIn"] - 0.1
    if header_nav:
        nav_w = min(3.4, max(1.6, len(header_nav) * 0.17 + 0.5))
        nav_pill = _add_rounded_card(
            slide,
            WIDESCREEN_W - mr - nav_w,
            y,
            nav_w,
            0.32,
            colors["surfaceAlt"],
            colors["border"],
            radius=0.35,
            name="PPTStudioHeaderNav",
        )
        ntf = nav_pill.text_frame
        ntf.word_wrap = False
        ntf.vertical_anchor = MSO_ANCHOR.MIDDLE
        np = ntf.paragraphs[0]
        np.alignment = PP_ALIGN.CENTER
        nr = np.add_run()
        nr.text = header_nav
        set_run_font(nr, resolve_cjk_font(typo["headingFont"], style="sans"))
        nr.font.size = Pt(11.0)
        nr.font.bold = True
        nr.font.color.rgb = hex_to_pptx_rgb(_ensure_wcag_fg(colors["primary"], colors["surfaceAlt"]))

    title_w = content_w - (3.6 if header_nav and not kicker else 0.0)
    if kicker:
        _add_textbox(
            slide,
            ml,
            y,
            content_w - (3.6 if header_nav else 0.0),
            0.28,
            kicker.upper(),
            typo["headingFont"],
            11.5,
            _ensure_wcag_fg(colors["secondary"], colors["background"]),
            bold=True,
            auto_fit=False,
            name="PPTStudioKicker",
        )
        y += 0.28

    _add_textbox(
        slide,
        ml,
        y,
        title_w if not kicker else content_w,
        0.55,
        title,
        typo["headingFont"],
        typo["slideTitlePt"],
        colors["textPrimary"],
        bold=True,
        auto_fit=True,
        min_pt=18.0,
        name="PPTStudioTitle",
        latin_font=typo.get("latinHeadingFont"),
    )
    y += 0.56

    if subtitle:
        _add_textbox(
            slide,
            ml,
            y,
            content_w,
            0.36,
            subtitle,
            typo["bodyFont"],
            max(11.5, typo["bodyPt"] - 1),
            colors["textSecondary"],
            bold=False,
            auto_fit=True,
            min_pt=11.0,
            name="PPTStudioSubtitle",
            latin_font=typo.get("latinBodyFont"),
        )
        y += 0.40

    _add_rect(slide, ml, y, content_w, 0.015, colors["border"], name="PPTStudioDivider")
    return y + 0.18


def _add_footer_page_num(slide: Any, theme: dict[str, Any], index: int, total: int) -> None:
    colors = theme["colors"]
    typo = theme["typography"]
    ml = theme["layout"]["marginLeftIn"]
    mr = theme["layout"]["marginRightIn"]
    _add_textbox(
        slide,
        WIDESCREEN_W - mr - 1.2,
        WIDESCREEN_H - 0.42,
        1.2,
        0.28,
        f"{index:02d} / {total:02d}",
        typo["bodyFont"],
        10.5,
        colors["textSecondary"],
        align=PP_ALIGN.RIGHT,
        auto_fit=False,
        name="PPTStudioPageNumber",
    )
    _add_rect(slide, ml, WIDESCREEN_H - 0.45, 0.45, 0.03, colors["accent"], name="PPTStudioFooterAccent")


def _snap_near_aligned_shapes(slide: Any, sw: float, sh: float, threshold_in: float = 0.15) -> int:
    """Snap top-level sibling shapes with small alignment drift onto a shared coordinate and clamp bounds."""
    snapped = 0
    candidates = []
    for s in slide.shapes:
        if s.name.startswith(("PPTStudio", "Classroom")):
            continue
        w = s.width / EMU_PER_INCH
        h = s.height / EMU_PER_INCH
        if w * h >= 0.72 * sw * sh:
            continue
        if w < 0.08 or h < 0.08:
            continue
        candidates.append(s)

    for s in candidates:
        left_in = s.left / EMU_PER_INCH
        top_in = s.top / EMU_PER_INCH
        w_in = s.width / EMU_PER_INCH
        h_in = s.height / EMU_PER_INCH
        changed = False
        if w_in > sw - 0.9:
            s.width = Inches(max(1.0, sw - 0.9))
            w_in = s.width / EMU_PER_INCH
            changed = True
        if h_in > sh - 0.7:
            s.height = Inches(max(0.5, sh - 0.7))
            h_in = s.height / EMU_PER_INCH
            changed = True
        if left_in < 0.45:
            s.left = Inches(0.45)
            changed = True
        elif left_in + w_in > sw - 0.45:
            new_left = max(0.45, sw - w_in - 0.45)
            s.left = Inches(new_left)
            changed = True
        if top_in < 0.35:
            s.top = Inches(0.35)
            changed = True
        elif top_in + h_in > sh - 0.35:
            new_top = max(0.35, sh - h_in - 0.35)
            s.top = Inches(new_top)
            changed = True
        if changed:
            snapped += 1

    for attr in ("left", "top"):
        coords = sorted((getattr(s, attr) / EMU_PER_INCH, idx) for idx, s in enumerate(candidates))
        i = 0
        while i < len(coords):
            group = [coords[i]]
            j = i + 1
            while j < len(coords) and abs(coords[j][0] - group[0][0]) <= threshold_in:
                group.append(coords[j])
                j += 1
            if len(group) >= 2:
                anchor = round(group[0][0], 3)
                for val, s_idx in group:
                    if abs(val - anchor) >= 0.015:
                        setattr(candidates[s_idx], attr, Inches(anchor))
                        snapped += 1
            i = j

    return snapped


def _migrate_slide_to_widescreen(slide: Any, old_w: float, old_h: float) -> None:
    """Safely migrate shapes on a slide from 4:3 (or non-16:9) to 16:9 without distorting pictures/charts."""
    scale_x = WIDESCREEN_W / old_w
    scale_y = WIDESCREEN_H / old_h
    for shape in slide.shapes:
        old_left = shape.left
        old_top = shape.top
        old_width = shape.width
        old_height = shape.height

        preserve_ratio = (
            shape.shape_type in (MSO_SHAPE_TYPE.PICTURE, MSO_SHAPE_TYPE.CHART)
            or getattr(shape, "has_chart", False)
        )
        if preserve_ratio and old_width > 0 and old_height > 0:
            box_left = old_left * scale_x
            box_top = old_top * scale_y
            box_w = old_width * scale_x
            box_h = old_height * scale_y
            uniform = min(scale_x, scale_y)
            new_w = int(old_width * uniform)
            new_h = int(old_height * uniform)
            shape.width = new_w
            shape.height = new_h
            shape.left = int(box_left + (box_w - new_w) / 2)
            shape.top = int(box_top + (box_h - new_h) / 2)
        else:
            shape.left = int(old_left * scale_x)
            shape.top = int(old_top * scale_y)
            shape.width = int(old_width * scale_x)
            shape.height = int(old_height * scale_y)


def _beautify_shape_recursive(
    shape: Any,
    slide_bg: str,
    sw: float,
    sh: float,
    is_cover: bool,
    theme: dict[str, Any],
    opts: dict[str, bool],
    counters: dict[str, int],
    inside_group: bool = False,
) -> None:
    """Recursively beautify a shape (including GroupShape children safely)."""
    if (shape.name or "").startswith(("PPTStudio", "Classroom")):
        return

    if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
        counters["groupsProcessed"] += 1
        try:
            for child in shape.shapes:
                _beautify_shape_recursive(
                    child,
                    slide_bg=slide_bg,
                    sw=sw,
                    sh=sh,
                    is_cover=is_cover,
                    theme=theme,
                    opts=opts,
                    counters=counters,
                    inside_group=True,
                )
        except Exception:
            pass
        return

    colors = theme["colors"]
    typo = theme["typography"]
    heading_font = resolve_cjk_font(typo["headingFont"], style="sans")
    body_font = resolve_cjk_font(typo["bodyFont"], style="sans")

    left_in = (shape.left or 0) / EMU_PER_INCH
    top_in = (shape.top or 0) / EMU_PER_INCH
    w_in = (shape.width or 0) / EMU_PER_INCH
    h_in = (shape.height or 0) / EMU_PER_INCH
    is_full_bleed = (not inside_group) and (w_in * h_in) >= 0.72 * sw * sh and left_in <= 0.3 and top_in <= 0.3

    if is_full_bleed and opts["applyThemeColors"] and not shape.has_text_frame and hasattr(shape, "fill"):
        shape.fill.solid()
        shape.fill.fore_color.rgb = hex_to_pptx_rgb(slide_bg)
        return

    if (
        opts["applyThemeColors"]
        and hasattr(shape, "fill")
        and shape.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE
        and not is_full_bleed
        and w_in >= 0.5
        and h_in >= 0.35
    ):
        current_fill = _extract_fill_hex(shape.fill)
        if current_fill:
            shape.fill.solid()
            shape.fill.fore_color.rgb = hex_to_pptx_rgb(colors["surface"])
            shape.line.color.rgb = hex_to_pptx_rgb(colors["border"])
            shape.line.width = Pt(0.75)

    shape_fill_hex = (_extract_fill_hex(shape.fill) if hasattr(shape, "fill") else None) or slide_bg

    # Tables
    if opts["upgradeTables"] and getattr(shape, "has_table", False):
        tbl = shape.table
        for r_idx, row in enumerate(tbl.rows):
            for cell in row.cells:
                cell.fill.solid()
                if r_idx == 0:
                    cell.fill.fore_color.rgb = hex_to_pptx_rgb(colors["primary"])
                    cell_fg = colors["textOnDark"]
                    cell_bold = True
                else:
                    bg_c = colors["surface"] if r_idx % 2 == 1 else colors["surfaceAlt"]
                    cell.fill.fore_color.rgb = hex_to_pptx_rgb(bg_c)
                    cell_fg = pick_contrast_color(bg_c, colors["textOnDark"], colors["textPrimary"])
                    cell_bold = False
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                for p in cell.text_frame.paragraphs:
                    for run in p.runs:
                        if opts["normalizeFonts"]:
                            set_run_font(run, body_font, latin_font=typo.get("latinBodyFont"))
                            run.font.size = Pt(max(11.0, typo["bodyPt"] - 1.5))
                        run.font.bold = cell_bold
                        run.font.color.rgb = hex_to_pptx_rgb(cell_fg)
        counters["tablesUpgraded"] += 1

    # Text frames
    if getattr(shape, "has_text_frame", False):
        tf = shape.text_frame
        is_title = (
            not inside_group
            and (
                (getattr(shape, "is_placeholder", False) and getattr(getattr(shape, "placeholder_format", None), "idx", -1) == 0)
                or (top_in < 1.35 and h_in <= 1.4 and len(tf.text.strip()) <= 80)
            )
        )
        is_footer = (not inside_group) and top_in > sh - 0.65 and h_in <= 0.45

        for p in tf.paragraphs:
            if p.line_spacing is None:
                p.line_spacing = 1.22
            for run in p.runs:
                if not run.text:
                    continue
                if opts["normalizeFonts"]:
                    target_font = heading_font if is_title else body_font
                    latin = typo.get("latinHeadingFont") if is_title else typo.get("latinBodyFont")
                    set_run_font(run, target_font, latin_font=latin)
                    if is_cover and is_title:
                        run.font.size = Pt(typo["coverTitlePt"])
                        run.font.bold = True
                    elif is_title:
                        run.font.size = Pt(typo["slideTitlePt"])
                        run.font.bold = True
                    elif is_footer:
                        run.font.size = Pt(10.5)
                    else:
                        cur_pt = run.font.size.pt if run.font.size else typo["bodyPt"]
                        if cur_pt < 11.5:
                            run.font.size = Pt(typo["bodyPt"])
                    counters["fontsNormalized"] += 1

                if opts["applyThemeColors"] or opts["fixContrast"]:
                    try:
                        cur_fg = pptx_rgb_to_hex(run.font.color.rgb) if run.font.color and run.font.color.rgb else None
                    except Exception:
                        cur_fg = None

                    if is_cover:
                        desired = colors["textOnDark"] if is_dark_color(shape_fill_hex) else colors["textPrimary"]
                    elif is_title:
                        desired = colors["primary"] if not is_dark_color(shape_fill_hex) else colors["textOnDark"]
                    else:
                        desired = colors["textPrimary"] if not is_dark_color(shape_fill_hex) else colors["textOnDark"]

                    if opts["applyThemeColors"]:
                        if wcag_contrast_ratio(desired, shape_fill_hex) < 4.5:
                            desired = pick_contrast_color(shape_fill_hex, colors["textOnDark"], colors["textPrimary"])
                        run.font.color.rgb = hex_to_pptx_rgb(desired)
                        counters["contrastFixed"] += 1
                    elif opts["fixContrast"] and (cur_fg is None or wcag_contrast_ratio(cur_fg, shape_fill_hex) < 4.5):
                        fixed_fg = pick_contrast_color(shape_fill_hex, colors["textOnDark"], colors["textPrimary"])
                        run.font.color.rgb = hex_to_pptx_rgb(fixed_fg)
                        counters["contrastFixed"] += 1


def beautify_pptx(
    input_path: str,
    output_path: str | None = None,
    theme_id: str = "executive-navy",
    options: dict[str, Any] | None = None,
) -> dict[str, Any]:
    raw_opts = options or {}
    opts = {
        "normalizeFonts": bool(raw_opts.get("normalizeFonts", True)),
        "applyThemeColors": bool(raw_opts.get("applyThemeColors", True)),
        "fixContrast": bool(raw_opts.get("fixContrast", True)),
        "fixAlignment": bool(raw_opts.get("fixAlignment", True)),
        "upgradeTables": bool(raw_opts.get("upgradeTables", True)),
        "addHeaderAccent": bool(raw_opts.get("addHeaderAccent", True)),
        "addSlideNumbers": bool(raw_opts.get("addSlideNumbers", True)),
        "migrateToWidescreen": bool(raw_opts.get("migrateToWidescreen", raw_opts.get("enforceWidescreen", False))),
    }

    in_path = Path(input_path)
    if not in_path.exists():
        raise FileNotFoundError(f"Input PPTX not found: {input_path}")

    out_path = Path(output_path) if output_path else in_path.with_name(f"{in_path.stem}-beautified{in_path.suffix}")
    out_path.parent.mkdir(parents=True, exist_ok=True)

    before_audit = audit_pptx(str(in_path))
    theme = get_theme(theme_id)
    colors = theme["colors"]
    typo = theme["typography"]
    layout = theme["layout"]

    prs = Presentation(str(in_path))
    sw = prs.slide_width / EMU_PER_INCH
    sh = prs.slide_height / EMU_PER_INCH

    changes_applied: list[str] = []
    counters = {
        "alignedCount": 0,
        "contrastFixed": 0,
        "tablesUpgraded": 0,
        "fontsNormalized": 0,
        "groupsProcessed": 0,
    }

    if opts["migrateToWidescreen"] and sw > 0 and sh > 0 and (sw / sh) < 1.5:
        old_w, old_h = sw, sh
        prs.slide_width = Inches(WIDESCREEN_W)
        prs.slide_height = Inches(WIDESCREEN_H)
        for slide in prs.slides:
            _migrate_slide_to_widescreen(slide, old_w, old_h)
        sw, sh = WIDESCREEN_W, WIDESCREEN_H
        changes_applied.append("已安全迁移至 16:9 宽屏 (13.333\" × 7.5\")，图片与图表保持原始纵横比")

    total_slides = len(prs.slides)
    for idx, slide in enumerate(prs.slides, start=1):
        is_cover = _is_cover_slide(slide, idx)
        slide_bg = colors["coverBackground"] if is_cover else colors["background"]

        if opts["applyThemeColors"]:
            _set_slide_bg(slide, slide_bg)

        existing_names = {s.name for s in slide.shapes}

        for shape in slide.shapes:
            _beautify_shape_recursive(
                shape,
                slide_bg=slide_bg,
                sw=sw,
                sh=sh,
                is_cover=is_cover,
                theme=theme,
                opts=opts,
                counters=counters,
                inside_group=False,
            )

        if opts["fixAlignment"]:
            counters["alignedCount"] += _snap_near_aligned_shapes(slide, sw, sh)

        if opts["addHeaderAccent"] and not is_cover and "PPTStudioHeaderBar" not in existing_names:
            _add_rect(slide, 0, 0, sw, layout["accentBarHeightIn"], colors["primary"], name="PPTStudioHeaderBar")

        if opts["addSlideNumbers"] and not is_cover and "PPTStudioPageNumber" not in existing_names:
            _add_textbox(
                slide,
                sw - layout["marginRightIn"] - 1.2,
                sh - 0.42,
                1.2,
                0.28,
                f"{idx:02d} / {total_slides:02d}",
                typo["bodyFont"],
                10.5,
                colors["textSecondary"],
                align=PP_ALIGN.RIGHT,
                auto_fit=False,
                name="PPTStudioPageNumber",
            )

    if opts["applyThemeColors"]:
        changes_applied.append(f"已应用「{theme['name']}」主题配色体系")
    if counters["fontsNormalized"]:
        changes_applied.append(f"统一并规范 {counters['fontsNormalized']} 处文本字号与中文字体层级")
    if counters["contrastFixed"]:
        changes_applied.append(f"校验并优化 {counters['contrastFixed']} 处文本 WCAG 对比度")
    if counters["tablesUpgraded"]:
        changes_applied.append(f"重绘 {counters['tablesUpgraded']} 个表格为现代斑马纹与主题表头样式")
    if counters["groupsProcessed"]:
        changes_applied.append(f"递归安全处理 {counters['groupsProcessed']} 个组合图形 (GroupShape)")
    if counters["alignedCount"]:
        changes_applied.append(f"自动吸附对齐/修正越界 {counters['alignedCount']} 次")
    if opts["addHeaderAccent"]:
        changes_applied.append("为内容页添加品牌顶部强调色条")
    if opts["addSlideNumbers"]:
        changes_applied.append("添加统一右下角页码")

    prs.save(str(out_path))
    after_audit = audit_pptx(str(out_path))

    return {
        "inputPath": str(in_path),
        "outputPath": str(out_path),
        "theme": theme["id"],
        "slideCount": total_slides,
        "beforeScore": before_audit["score"],
        "afterScore": after_audit["score"],
        "scoreDelta": after_audit["score"] - before_audit["score"],
        "beforeIssueCounts": before_audit["issueCounts"],
        "afterIssueCounts": after_audit["issueCounts"],
        "changesApplied": changes_applied,
    }


def _add_picture_fit(slide: Any, image_path: str, left: float, top: float, max_w: float, max_h: float) -> Any:
    """Insert a picture preserving its natural aspect ratio centered inside (left, top, max_w, max_h)."""
    from PIL import Image

    with Image.open(image_path) as im:
        iw, ih = im.size
    if iw <= 0 or ih <= 0:
        return slide.shapes.add_picture(image_path, Inches(left), Inches(top), width=Inches(max_w), height=Inches(max_h))
    img_ratio = iw / ih
    box_ratio = max_w / max_h
    if img_ratio >= box_ratio:
        w = max_w
        h = max_w / img_ratio
    else:
        h = max_h
        w = max_h * img_ratio
    px = left + (max_w - w) / 2
    py = top + (max_h - h) / 2
    return slide.shapes.add_picture(image_path, Inches(px), Inches(py), width=Inches(w), height=Inches(h))


def build_layout_on_slide(
    slide: Any,
    layout_type: str,
    data: dict[str, Any],
    theme: dict[str, Any],
    slide_index: int = 1,
    total_slides: int = 1,
    header_nav: str | None = None,
    show_page_number: bool = True,
) -> None:
    """Render any of the 12 universal PPT Studio layout archetypes onto a blank 16:9 slide."""
    colors = theme["colors"]
    typo = theme["typography"]
    layout_cfg = theme["layout"]
    ml = layout_cfg["marginLeftIn"]
    mr = layout_cfg["marginRightIn"]
    gutter = layout_cfg["gutterIn"]
    content_w = WIDESCREEN_W - ml - mr

    if layout_type == "cover":
        _set_slide_bg(slide, colors["coverBackground"])
        _add_rect(slide, 0, 0, 0.22, WIDESCREEN_H, colors["accent"], name="PPTStudioCoverStripe")
        _add_rect(slide, 0.22, 0, 0.08, WIDESCREEN_H, colors["secondary"], name="PPTStudioCoverStripe2")

        eyebrow = str(data.get("eyebrow", "PRESENTATION"))
        _add_textbox(slide, 1.1, 1.70, 10.8, 0.35, eyebrow.upper(), typo["headingFont"], 13, colors["accent"], bold=True)
        _add_textbox(
            slide,
            1.1,
            2.15,
            10.8,
            1.65,
            str(data.get("title", "演示文稿主标题")),
            typo["headingFont"],
            typo["coverTitlePt"],
            colors["textOnDark"],
            bold=True,
            min_pt=26.0,
            name="PPTStudioTitle",
        )
        if data.get("subtitle"):
            sub_fg = "#CBD5E1" if is_dark_color(colors["coverBackground"]) else colors["textSecondary"]
            _add_textbox(slide, 1.1, 3.95, 10.2, 0.9, str(data["subtitle"]), typo["bodyFont"], 18, sub_fg, min_pt=13.0)
        meta = str(data.get("meta", ""))
        if meta:
            _add_rect(slide, 1.1, 5.45, 2.2, 0.04, colors["accent"])
            meta_fg = "#CBD5E1" if is_dark_color(colors["coverBackground"]) else colors["textSecondary"]
            _add_textbox(slide, 1.1, 5.65, 9.0, 0.45, meta, typo["bodyFont"], 13, meta_fg)

    elif layout_type == "section_divider":
        _set_slide_bg(slide, colors["coverBackground"])
        _add_rect(slide, 0, 0, WIDESCREEN_W, 0.08, colors["accent"])
        num = str(data.get("sectionNumber", "01"))
        _add_textbox(slide, 1.1, 1.95, 2.4, 1.15, num, typo["headingFont"], 64, colors["accent"], bold=True, auto_fit=False)
        _add_textbox(
            slide,
            1.1,
            3.15,
            10.5,
            1.05,
            str(data.get("title", "章节标题")),
            typo["headingFont"],
            34,
            colors["textOnDark"],
            bold=True,
            min_pt=22.0,
            name="PPTStudioTitle",
        )
        if data.get("subtitle"):
            sub_fg = "#CBD5E1" if is_dark_color(colors["coverBackground"]) else colors["textSecondary"]
            _add_textbox(slide, 1.1, 4.28, 9.5, 0.9, str(data["subtitle"]), typo["bodyFont"], 16, sub_fg)

    elif layout_type == "agenda":
        _set_slide_bg(slide, colors["background"])
        top_y = _add_slide_header(slide, theme, str(data.get("title", "议程与目录")), data.get("subtitle"), data.get("kicker", "AGENDA"), header_nav=header_nav)
        raw_items = data.get("items", [])[:6]
        if not raw_items:
            raw_items = [
                {"title": "背景与目标", "desc": "回顾核心挑战与本次议题范围"},
                {"title": "关键发现与数据", "desc": "拆解核心指标与结构变化"},
                {"title": "行动方案与路线图", "desc": "明确下一阶段落地节奏与责任人"},
            ]
        items = [
            item if isinstance(item, dict) else {"title": str(item), "desc": ""}
            for item in raw_items
        ]
        n = len(items)
        cols = 2 if n >= 4 else 1
        rows = (n + cols - 1) // cols
        avail_h = WIDESCREEN_H - top_y - 0.80
        gap_y = 0.22
        card_h = (avail_h - gap_y * (rows - 1)) / rows
        card_w = (content_w - gutter * (cols - 1)) / cols

        for i, item in enumerate(items):
            col = i // rows if cols == 2 else 0
            row = i % rows if cols == 2 else i
            cx = ml + col * (card_w + gutter)
            cy = top_y + row * (card_h + gap_y)
            _add_rounded_card(slide, cx, cy, card_w, card_h, colors["surface"], colors["border"], layout_cfg["cardRadiusRatio"])
            badge_c = colors["chartPalette"][i % len(colors["chartPalette"])]
            badge_w = 0.72
            badge_h = min(0.72, card_h - 0.28)
            badge_pill = _add_rounded_card(slide, cx + 0.20, cy + (card_h - badge_h) / 2, badge_w, badge_h, badge_c, None, 0.20)
            btf = badge_pill.text_frame
            btf.vertical_anchor = MSO_ANCHOR.MIDDLE
            bp = btf.paragraphs[0]
            bp.alignment = PP_ALIGN.CENTER
            br = bp.add_run()
            br.text = str(item.get("number", f"{i + 1:02d}"))
            set_run_font(br, resolve_cjk_font(typo["headingFont"], style="sans"))
            br.font.size = Pt(18)
            br.font.bold = True
            br.font.color.rgb = hex_to_pptx_rgb(_ensure_wcag_fg(pick_contrast_color(badge_c, colors["textOnDark"], "#0F172A"), badge_c, 3.2))

            tx = cx + 1.12
            tw = card_w - 1.32
            if item.get("duration"):
                dur_str = str(item["duration"])
                _add_textbox(slide, cx + card_w - 1.25, cy + 0.16, 1.05, 0.30, dur_str, typo["bodyFont"], 11.5, _ensure_wcag_fg(colors["secondary"], colors["surface"]), bold=True, align=PP_ALIGN.RIGHT, auto_fit=False)
                tw -= 1.05
            title_h = 0.42 if item.get("desc") else card_h - 0.24
            _add_textbox(
                slide,
                tx,
                cy + (0.18 if item.get("desc") else 0.12),
                tw,
                title_h,
                str(item.get("title", "")),
                typo["headingFont"],
                16.5,
                _ensure_wcag_fg(colors["primary"], colors["surface"]),
                bold=True,
                valign=MSO_ANCHOR.MIDDLE if not item.get("desc") else MSO_ANCHOR.TOP,
            )
            if item.get("desc"):
                _add_textbox(
                    slide,
                    tx,
                    cy + 0.62,
                    card_w - 1.32,
                    max(0.35, card_h - 0.76),
                    str(item["desc"]),
                    typo["bodyFont"],
                    12.5,
                    _ensure_wcag_fg(colors["textSecondary"], colors["surface"]),
                )

    elif layout_type == "kpi_cards":
        _set_slide_bg(slide, colors["background"])
        top_y = _add_slide_header(slide, theme, str(data.get("title", "核心指标概览")), data.get("subtitle"), data.get("kicker"), header_nav=header_nav)
        cards = data.get("cards", [])[:4]
        if not cards:
            cards = [{"value": "98.5%", "label": "指标示例", "delta": "+12.4%", "note": "补充说明"}]
        n = len(cards)
        card_w = (content_w - gutter * (n - 1)) / n
        card_h = 3.25 if data.get("takeaway") else min(4.2, WIDESCREEN_H - top_y - 1.05)
        card_y = top_y + 0.12

        for i, card in enumerate(cards):
            cx = ml + i * (card_w + gutter)
            _add_rounded_card(slide, cx, card_y, card_w, card_h, colors["surface"], colors["border"], layout_cfg["cardRadiusRatio"])
            stripe_color = colors["chartPalette"][i % len(colors["chartPalette"])]
            _add_rect(slide, cx + 0.05, card_y, card_w - 0.10, 0.07, stripe_color)

            _add_textbox(slide, cx + 0.24, card_y + 0.26, card_w - 0.48, 0.38, str(card.get("label", "")), typo["headingFont"], 14, _ensure_wcag_fg(colors["textSecondary"], colors["surface"]), bold=True)
            _add_textbox(slide, cx + 0.24, card_y + 0.76, card_w - 0.48, 0.98, str(card.get("value", "")), typo["headingFont"], 34 if n <= 3 else 28, _ensure_wcag_fg(colors["primary"], colors["surface"], 3.2), bold=True, min_pt=20.0)
            if card.get("delta"):
                delta_str = str(card["delta"])
                raw_dc = colors["danger"] if delta_str.startswith("-") else colors["success"]
                delta_color = _ensure_wcag_fg(raw_dc, colors["surface"])
                _add_textbox(slide, cx + 0.24, card_y + 1.82, card_w - 0.48, 0.36, delta_str, typo["headingFont"], 14, delta_color, bold=True)
            if card.get("note"):
                _add_textbox(slide, cx + 0.24, card_y + 2.25, card_w - 0.48, max(0.55, card_h - 2.42), str(card["note"]), typo["bodyFont"], 12.5, _ensure_wcag_fg(colors["textSecondary"], colors["surface"]))

        if data.get("takeaway"):
            takeaway_y = card_y + card_h + 0.24
            _add_rounded_card(slide, ml, takeaway_y, content_w, 0.82, colors["surfaceAlt"], colors["border"], 0.06)
            _add_rect(slide, ml, takeaway_y, 0.08, 0.82, colors["accent"])
            _add_textbox(slide, ml + 0.24, takeaway_y + 0.12, content_w - 0.40, 0.58, str(data["takeaway"]), typo["bodyFont"], 13.5, _ensure_wcag_fg(colors["textPrimary"], colors["surfaceAlt"]), bold=True, valign=MSO_ANCHOR.MIDDLE)

    elif layout_type == "bento_grid":
        _set_slide_bg(slide, colors["background"])
        top_y = _add_slide_header(slide, theme, str(data.get("title", "核心能力矩阵")), data.get("subtitle"), data.get("kicker", "OVERVIEW"), header_nav=header_nav)
        raw_cards = data.get("cards", [])[:6]
        if not raw_cards:
            raw_cards = [
                {"title": "模块一", "value": "核心亮点", "body": "重点说明第一项能力与价值。"},
                {"title": "模块二", "body": "说明第二项关键举措。"},
                {"title": "模块三", "body": "说明第三项关键成果。"},
                {"title": "模块四", "body": "说明第四项支撑保障。"},
            ]
        cards = [c if isinstance(c, dict) else {"title": str(c), "body": ""} for c in raw_cards]
        n = len(cards)
        avail_h = WIDESCREEN_H - top_y - 0.80
        row_gap = 0.22

        slots: list[tuple[float, float, float, float]] = []
        if n <= 3:
            left_w = content_w * 0.48
            right_w = content_w - left_w - gutter
            slots.append((ml, top_y, left_w, avail_h))
            if n == 2:
                slots.append((ml + left_w + gutter, top_y, right_w, avail_h))
            elif n == 3:
                rh = (avail_h - row_gap) / 2
                slots.append((ml + left_w + gutter, top_y, right_w, rh))
                slots.append((ml + left_w + gutter, top_y + rh + row_gap, right_w, rh))
        elif n == 4:
            r1_h = avail_h * 0.52
            r2_h = avail_h - r1_h - row_gap
            w_big = content_w * 0.58
            w_small = content_w - w_big - gutter
            slots = [
                (ml, top_y, w_big, r1_h),
                (ml + w_big + gutter, top_y, w_small, r1_h),
                (ml, top_y + r1_h + row_gap, w_small, r2_h),
                (ml + w_small + gutter, top_y + r1_h + row_gap, w_big, r2_h),
            ]
        elif n == 5:
            r1_h = avail_h * 0.50
            r2_h = avail_h - r1_h - row_gap
            w1 = content_w * 0.56
            w2 = content_w - w1 - gutter
            w3 = (content_w - 2 * gutter) / 3
            slots = [
                (ml, top_y, w1, r1_h),
                (ml + w1 + gutter, top_y, w2, r1_h),
                (ml, top_y + r1_h + row_gap, w3, r2_h),
                (ml + w3 + gutter, top_y + r1_h + row_gap, w3, r2_h),
                (ml + 2 * (w3 + gutter), top_y + r1_h + row_gap, w3, r2_h),
            ]
        else:
            r_h = (avail_h - row_gap) / 2
            cw = (content_w - 2 * gutter) / 3
            for r in range(2):
                for c in range(3):
                    slots.append((ml + c * (cw + gutter), top_y + r * (r_h + row_gap), cw, r_h))

        for i, (card, (sx, sy, sw_c, sh_c)) in enumerate(zip(cards, slots)):
            is_hero = i == 0 and bool(card.get("accent", False))
            card_bg = colors["primary"] if is_hero else colors["surface"]
            card_border = None if is_hero else colors["border"]
            _add_rounded_card(slide, sx, sy, sw_c, sh_c, card_bg, card_border, layout_cfg["cardRadiusRatio"])
            accent_c = colors["accent"] if is_hero else colors["chartPalette"][i % len(colors["chartPalette"])]
            _add_rect(slide, sx + 0.04, sy, sw_c - 0.08, 0.06, accent_c)

            title_fg = _ensure_wcag_fg(colors["textOnDark"] if is_hero else colors["primary"], card_bg)
            body_fg = _ensure_wcag_fg(colors["textOnDark"] if is_hero else colors["textSecondary"], card_bg)

            cur_y = sy + 0.20
            if card.get("tag"):
                _add_textbox(slide, sx + 0.22, cur_y, sw_c - 0.44, 0.28, str(card["tag"]).upper(), typo["headingFont"], 11.5, _ensure_wcag_fg(accent_c, card_bg), bold=True, auto_fit=False)
                cur_y += 0.28
            _add_textbox(slide, sx + 0.22, cur_y, sw_c - 0.44, 0.42, str(card.get("title", "")), typo["headingFont"], 16, title_fg, bold=True)
            cur_y += 0.44
            if card.get("value"):
                val_fg = _ensure_wcag_fg(accent_c if is_hero else colors["textPrimary"], card_bg, 3.2)
                _add_textbox(slide, sx + 0.22, cur_y, sw_c - 0.44, 0.56, str(card["value"]), typo["headingFont"], 26, val_fg, bold=True, min_pt=18.0)
                cur_y += 0.58
            body_txt = str(card.get("body", card.get("desc", "")))
            if body_txt:
                _add_textbox(slide, sx + 0.22, cur_y, sw_c - 0.44, max(0.40, sy + sh_c - cur_y - 0.16), body_txt, typo["bodyFont"], 13, body_fg, line_spacing=1.28)

    elif layout_type == "two_column_comparison":
        _set_slide_bg(slide, colors["background"])
        top_y = _add_slide_header(slide, theme, str(data.get("title", "方案对比分析")), data.get("subtitle"), data.get("kicker"), header_nav=header_nav)
        col_w = (content_w - gutter) / 2
        col_h = WIDESCREEN_H - top_y - 0.85

        left_data = data.get("left", {})
        right_data = data.get("right", {})
        for idx_col, (col_data, header_color) in enumerate([(left_data, colors["secondary"]), (right_data, colors["primary"])]):
            cx = ml + idx_col * (col_w + gutter)
            _add_rounded_card(slide, cx, top_y, col_w, col_h, colors["surface"], colors["border"], 0.03)
            hdr_bar = _add_rect(slide, cx, top_y, col_w, 0.58, header_color)
            header_fg = _ensure_wcag_fg(pick_contrast_color(header_color, colors["textOnDark"], "#0F172A"), header_color, 4.6)
            htf = hdr_bar.text_frame
            htf.vertical_anchor = MSO_ANCHOR.MIDDLE
            htf.margin_left = Inches(0.24)
            hp = htf.paragraphs[0]
            hr = hp.add_run()
            hr.text = str(col_data.get("title", f"方案 {idx_col + 1}"))
            set_run_font(hr, resolve_cjk_font(typo["headingFont"], style="sans"))
            hr.font.size = Pt(16)
            hr.font.bold = True
            hr.font.color.rgb = hex_to_pptx_rgb(header_fg)
            items = col_data.get("items", [])
            bullet_text = "\n".join(f"▪  {item}" for item in items)
            _add_textbox(slide, cx + 0.28, top_y + 0.76, col_w - 0.56, col_h - 0.96, bullet_text, typo["bodyFont"], typo["bodyPt"], colors["textPrimary"], line_spacing=1.35)

    elif layout_type == "timeline_steps":
        _set_slide_bg(slide, colors["background"])
        top_y = _add_slide_header(slide, theme, str(data.get("title", "实施路线图")), data.get("subtitle"), data.get("kicker"), header_nav=header_nav)
        steps = data.get("steps", [])[:5]
        if not steps:
            steps = [{"step": "01", "title": "阶段一", "desc": "明确目标与基线"}]
        n = len(steps)
        card_w = (content_w - gutter * (n - 1)) / n
        track_y = top_y + 0.50

        if n > 1:
            _add_rect(slide, ml + card_w * 0.5, track_y + 0.23, content_w - card_w, 0.04, colors["border"])

        for i, st in enumerate(steps):
            cx = ml + i * (card_w + gutter)
            badge_x = cx + card_w / 2 - 0.25
            badge_color = colors["chartPalette"][i % len(colors["chartPalette"])]
            circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(badge_x), Inches(track_y), Inches(0.5), Inches(0.5))
            circle.fill.solid()
            circle.fill.fore_color.rgb = hex_to_pptx_rgb(badge_color)
            circle.line.fill.background()
            tf = circle.text_frame
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            r = p.add_run()
            r.text = str(st.get("step", f"{i + 1:02d}"))
            set_run_font(r, resolve_cjk_font(typo["headingFont"], style="sans"))
            r.font.size = Pt(13)
            r.font.bold = True
            r.font.color.rgb = hex_to_pptx_rgb(_ensure_wcag_fg(pick_contrast_color(badge_color, colors["textOnDark"], "#0F172A"), badge_color, 4.6))

            card_y = track_y + 0.72
            card_h = WIDESCREEN_H - card_y - 0.82
            _add_rounded_card(slide, cx, card_y, card_w, card_h, colors["surface"], colors["border"], 0.04)
            _add_textbox(slide, cx + 0.18, card_y + 0.22, card_w - 0.36, 0.55, str(st.get("title", "")), typo["headingFont"], 15, _ensure_wcag_fg(colors["primary"], colors["surface"]), bold=True, align=PP_ALIGN.CENTER)
            _add_textbox(slide, cx + 0.18, card_y + 0.85, card_w - 0.36, card_h - 1.05, str(st.get("desc", "")), typo["bodyFont"], 13, _ensure_wcag_fg(colors["textSecondary"], colors["surface"]), align=PP_ALIGN.LEFT, line_spacing=1.3)

    elif layout_type == "chart_with_insights":
        _set_slide_bg(slide, colors["background"])
        top_y = _add_slide_header(slide, theme, str(data.get("title", "数据洞察与核心结论")), data.get("subtitle"), data.get("kicker"), header_nav=header_nav)
        avail_h = WIDESCREEN_H - top_y - 0.85
        left_w = content_w * 0.61
        right_w = content_w - left_w - gutter
        right_x = ml + left_w + gutter

        _add_rounded_card(slide, ml, top_y, left_w, avail_h, colors["surface"], colors["border"], 0.03, name="PPTStudioVisualCard")
        img_path = data.get("imagePath")
        if img_path and Path(str(img_path)).exists():
            _add_picture_fit(slide, str(img_path), ml + 0.15, top_y + 0.15, left_w - 0.30, avail_h - 0.30)
        elif not data.get("_hasNativeVisual"):
            _add_textbox(slide, ml + 0.4, top_y + avail_h / 2 - 0.3, left_w - 0.8, 0.6, "图表占位区（可搭配 ppt_generate_chart 嵌入高清图）", typo["bodyFont"], 13, colors["textSecondary"], align=PP_ALIGN.CENTER)

        insights = data.get("insights", [])[:3]
        if not insights:
            insights = [{"title": "核心洞察", "detail": "在此填写关键数据结论与业务建议。"}]
        n_ins = len(insights)
        ins_gap = 0.18
        ins_h = (avail_h - ins_gap * (n_ins - 1)) / n_ins
        for i, ins in enumerate(insights):
            iy = top_y + i * (ins_h + ins_gap)
            _add_rounded_card(slide, right_x, iy, right_w, ins_h, colors["surface"], colors["border"], 0.04)
            _add_rect(slide, right_x, iy + 0.12, 0.07, ins_h - 0.24, colors["chartPalette"][i % len(colors["chartPalette"])])
            ins_obj = ins if isinstance(ins, dict) else {"title": f"要点 {i + 1}", "detail": str(ins)}
            _add_textbox(slide, right_x + 0.22, iy + 0.14, right_w - 0.36, 0.38, str(ins_obj.get("title", "")), typo["headingFont"], 14.5, colors["primary"], bold=True)
            _add_textbox(slide, right_x + 0.22, iy + 0.54, right_w - 0.36, max(0.35, ins_h - 0.68), str(ins_obj.get("detail", "")), typo["bodyFont"], 12.5, colors["textSecondary"])

    elif layout_type == "styled_table":
        _set_slide_bg(slide, colors["background"])
        top_y = _add_slide_header(slide, theme, str(data.get("title", "核心数据明细")), data.get("subtitle"), data.get("kicker"), header_nav=header_nav)
        headers = [str(h) for h in data.get("headers", ["项目", "指标", "变化"])]
        rows_data = [[str(c) for c in row] for row in data.get("rows", [["示例项", "100", "+12%"]])]
        n_cols = max(1, len(headers))
        n_rows = 1 + len(rows_data)

        has_takeaway = bool(data.get("takeaway") or data.get("caption"))
        avail_h = WIDESCREEN_H - top_y - (1.55 if has_takeaway else 0.85)
        table_h = min(avail_h, max(1.6, n_rows * 0.56))
        tbl_shape = slide.shapes.add_table(n_rows, n_cols, Inches(ml), Inches(top_y + 0.06), Inches(content_w), Inches(table_h))
        tbl = tbl_shape.table

        highlight_row = data.get("highlightRow")
        col_widths = data.get("columnWidths")
        if isinstance(col_widths, list) and len(col_widths) == n_cols and sum(col_widths) > 0:
            total_w_ratio = sum(float(x) for x in col_widths)
            for ci, ratio_val in enumerate(col_widths):
                tbl.columns[ci].width = Inches(content_w * (float(ratio_val) / total_w_ratio))
        else:
            for ci in range(n_cols):
                tbl.columns[ci].width = Inches(content_w / n_cols)

        body_font = resolve_cjk_font(typo["bodyFont"], style="sans")
        cell_pt = max(11.0, min(13.5, typo["bodyPt"] - 0.5))

        for ci, h_text in enumerate(headers):
            cell = tbl.cell(0, ci)
            cell.fill.solid()
            cell.fill.fore_color.rgb = hex_to_pptx_rgb(colors["primary"])
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
            r = p.add_run()
            r.text = h_text
            set_run_font(r, body_font, latin_font=typo.get("latinBodyFont"))
            r.font.size = Pt(cell_pt)
            r.font.bold = True
            r.font.color.rgb = hex_to_pptx_rgb(pick_contrast_color(colors["primary"], colors["textOnDark"], "#0F172A"))

        for ri, row_vals in enumerate(rows_data, start=1):
            is_hi = highlight_row is not None and int(highlight_row) == ri
            row_bg = colors["surfaceAlt"] if (is_hi or ri % 2 == 0) else colors["surface"]
            row_fg = colors["primary"] if is_hi else pick_contrast_color(row_bg, colors["textOnDark"], colors["textPrimary"])
            for ci in range(n_cols):
                val = row_vals[ci] if ci < len(row_vals) else ""
                cell = tbl.cell(ri, ci)
                cell.fill.solid()
                cell.fill.fore_color.rgb = hex_to_pptx_rgb(row_bg)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                p = cell.text_frame.paragraphs[0]
                p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
                r = p.add_run()
                r.text = val
                set_run_font(r, body_font, latin_font=typo.get("latinBodyFont"))
                r.font.size = Pt(cell_pt)
                r.font.bold = is_hi or ci == 0
                r.font.color.rgb = hex_to_pptx_rgb(row_fg)

        if has_takeaway:
            note_y = top_y + table_h + 0.24
            note_txt = str(data.get("takeaway") or data.get("caption") or "")
            _add_rounded_card(slide, ml, note_y, content_w, 0.72, colors["surfaceAlt"], colors["border"], 0.06)
            _add_rect(slide, ml, note_y, 0.08, 0.72, colors["accent"])
            _add_textbox(slide, ml + 0.24, note_y + 0.10, content_w - 0.40, 0.52, note_txt, typo["bodyFont"], 13, colors["textPrimary"], bold=True, valign=MSO_ANCHOR.MIDDLE)

    elif layout_type == "quote_highlight":
        _set_slide_bg(slide, colors["background"])
        top_y = _add_slide_header(slide, theme, str(data.get("title", "核心观点")), data.get("subtitle"), data.get("kicker", "KEY QUOTE"), header_nav=header_nav)
        card_y = top_y + 0.24
        card_h = WIDESCREEN_H - card_y - 0.95
        _add_rounded_card(slide, ml + 0.35, card_y, content_w - 0.70, card_h, colors["surface"], colors["border"], 0.05)
        _add_rect(slide, ml + 0.35, card_y, 0.12, card_h, colors["accent"])
        _add_textbox(slide, ml + 0.78, card_y + 0.16, 0.85, 0.72, "“", typo["headingFont"], 52, _ensure_wcag_fg(colors["primary"], colors["surface"], 3.2), bold=True, auto_fit=False)
        quote_text = str(data.get("quote", data.get("text", "好设计是把复杂留给背后，把清晰留给观众。")))
        _add_textbox(
            slide,
            ml + 1.05,
            card_y + 1.00,
            content_w - 2.10,
            card_h - 2.00,
            quote_text,
            typo["headingFont"],
            24,
            _ensure_wcag_fg(colors["textPrimary"], colors["surface"], 4.6),
            bold=True,
            valign=MSO_ANCHOR.MIDDLE,
            line_spacing=1.38,
            min_pt=16.0,
        )
        author = str(data.get("author", ""))
        role = str(data.get("role", ""))
        attrib = f"— {author}" + (f" · {role}" if role else "") if author else role
        if attrib:
            _add_textbox(
                slide,
                ml + 1.05,
                card_y + card_h - 0.82,
                content_w - 2.10,
                0.50,
                attrib,
                typo["bodyFont"],
                14.5,
                _ensure_wcag_fg(colors["secondary"], colors["surface"], 4.6),
                bold=True,
                align=PP_ALIGN.RIGHT,
                valign=MSO_ANCHOR.MIDDLE,
            )

    elif layout_type == "takeaways":
        _set_slide_bg(slide, colors["background"])
        top_y = _add_slide_header(slide, theme, str(data.get("title", "核心结论与下一步行动")), data.get("subtitle"), data.get("kicker", "KEY TAKEAWAYS"), header_nav=header_nav)
        raw_items = data.get("items", [])[:5]
        if not raw_items:
            raw_items = [
                {"title": "结论一", "detail": "明确当前阶段最重要的量化发现。"},
                {"title": "结论二", "detail": "锁定高优先级的改进动作。"},
                {"title": "结论三", "detail": "确认下周里程碑与责任归属。"},
            ]
        items = [it if isinstance(it, dict) else {"title": f"要点 {i + 1}", "detail": str(it)} for i, it in enumerate(raw_items)]
        has_cta = bool(data.get("cta") or data.get("nextAction"))
        avail_h = WIDESCREEN_H - top_y - (1.55 if has_cta else 0.85)
        n = len(items)
        gap_y = 0.16
        row_h = (avail_h - gap_y * (n - 1)) / n

        for i, item in enumerate(items):
            ry = top_y + i * (row_h + gap_y)
            c = colors["chartPalette"][i % len(colors["chartPalette"])]
            _add_rounded_card(slide, ml, ry, content_w, row_h, colors["surface"], colors["border"], 0.04)
            _add_rect(slide, ml, ry, 0.10, row_h, c)
            _add_textbox(slide, ml + 0.24, ry, 0.65, row_h, f"{i + 1:02d}", typo["headingFont"], 20, _ensure_wcag_fg(c, colors["surface"], 3.2), bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, auto_fit=False)
            title_w = min(3.4, content_w * 0.28)
            _add_textbox(slide, ml + 0.96, ry + 0.08, title_w, row_h - 0.16, str(item.get("title", "")), typo["headingFont"], 15, _ensure_wcag_fg(colors["primary"], colors["surface"]), bold=True, valign=MSO_ANCHOR.MIDDLE)
            _add_textbox(slide, ml + 1.12 + title_w, ry + 0.08, content_w - 1.32 - title_w, row_h - 0.16, str(item.get("detail", "")), typo["bodyFont"], 13.5, _ensure_wcag_fg(colors["textSecondary"], colors["surface"]), valign=MSO_ANCHOR.MIDDLE)

        if has_cta:
            cta_y = top_y + avail_h + 0.20
            cta_txt = str(data.get("cta") or data.get("nextAction") or "")
            cta_card = _add_rounded_card(slide, ml, cta_y, content_w, 0.72, colors["primary"], None, 0.08)
            cta_fg = _ensure_wcag_fg(pick_contrast_color(colors["primary"], colors["textOnDark"], "#0F172A"), colors["primary"], 4.6)
            ctf = cta_card.text_frame
            ctf.vertical_anchor = MSO_ANCHOR.MIDDLE
            cp = ctf.paragraphs[0]
            cp.alignment = PP_ALIGN.CENTER
            cr = cp.add_run()
            cr.text = cta_txt
            set_run_font(cr, resolve_cjk_font(typo["headingFont"], style="sans"))
            cr.font.size = Pt(14.5)
            cr.font.bold = True
            cr.font.color.rgb = hex_to_pptx_rgb(cta_fg)

    elif layout_type == "closing":
        _set_slide_bg(slide, colors["coverBackground"])
        _add_rect(slide, WIDESCREEN_W - 0.26, 0, 0.26, WIDESCREEN_H, colors["accent"], name="PPTStudioClosingStripe")
        _add_rect(slide, 0, WIDESCREEN_H - 0.10, WIDESCREEN_W, 0.10, colors["secondary"])

        _add_textbox(
            slide,
            1.1,
            1.85,
            10.8,
            1.20,
            str(data.get("title", "感谢聆听 · Q&A")),
            typo["headingFont"],
            typo["coverTitlePt"],
            colors["textOnDark"],
            bold=True,
            min_pt=28.0,
            name="PPTStudioTitle",
        )
        sub_fg = "#CBD5E1" if is_dark_color(colors["coverBackground"]) else colors["textSecondary"]
        if data.get("subtitle"):
            _add_textbox(slide, 1.1, 3.18, 10.2, 0.75, str(data["subtitle"]), typo["bodyFont"], 18, sub_fg)

        next_steps = data.get("nextSteps", [])
        if next_steps:
            steps_txt = "\n".join(f"→  {s}" for s in next_steps[:4])
            _add_textbox(slide, 1.1, 4.10, 9.8, 1.55, steps_txt, typo["bodyFont"], 14.5, colors["textOnDark"], line_spacing=1.4)

        contact = str(data.get("contact", data.get("meta", "")))
        if contact:
            _add_rect(slide, 1.1, 5.85, 2.4, 0.04, colors["accent"])
            _add_textbox(slide, 1.1, 6.02, 10.0, 0.45, contact, typo["bodyFont"], 13, sub_fg)

    else:
        valid = ", ".join(GENERAL_LAYOUT_TYPES)
        raise ValueError(f"Unsupported layout_type '{layout_type}'. Supported: {valid}")

    if show_page_number and layout_type not in {"cover", "section_divider", "closing"}:
        _add_footer_page_num(slide, theme, slide_index, total_slides)

    if data.get("speakerNotes") or data.get("durationMin") is not None:
        set_slide_notes(slide, data.get("speakerNotes"), data.get("durationMin"))


def apply_layout(
    pptx_path: str,
    layout_type: str,
    data: dict[str, Any],
    theme_id: str = "executive-navy",
    output_path: str | None = None,
) -> dict[str, Any]:
    """Create or append a pixel-aligned, design-token-driven slide to a PPTX presentation."""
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
    blank_layout = prs.slide_layouts[min(6, len(prs.slide_layouts) - 1)]
    slide = prs.slides.add_slide(blank_layout)
    slide_index = len(prs.slides)

    build_layout_on_slide(
        slide=slide,
        layout_type=layout_type,
        data=data,
        theme=theme,
        slide_index=slide_index,
        total_slides=slide_index,
        header_nav=data.get("headerNav"),
        show_page_number=True,
    )

    prs.save(str(target_out))
    return {
        "outputPath": str(target_out),
        "layoutType": layout_type,
        "theme": theme["id"],
        "slideIndex": slide_index,
        "totalSlides": len(prs.slides),
    }


def _move_slide_to_index(prs: Any, from_idx_0: int, to_idx_0: int) -> None:
    sld_id_lst = prs.slides._sldIdLst
    entries = list(sld_id_lst)
    el = entries[from_idx_0]
    sld_id_lst.remove(el)
    sld_id_lst.insert(to_idx_0, el)


def _delete_slide_at_index(prs: Any, idx_0: int) -> None:
    sld_id_lst = prs.slides._sldIdLst
    entries = list(sld_id_lst)
    el = entries[idx_0]
    r_id = el.rId
    prs.part.drop_rel(r_id)
    sld_id_lst.remove(el)


def _extract_chart_snapshot(shape: Any) -> dict[str, Any] | None:
    """Extract basic category & series data from a native PowerPoint chart for preservation."""
    try:
        chart = shape.chart
        plot = chart.plots[0]
        categories = [str(c.label) for c in plot.categories]
        series_list = []
        for s in plot.series:
            vals = [float(v) if v is not None else 0.0 for v in s.values]
            series_list.append({"name": str(s.name or ""), "values": vals})
        chart_type_enum = chart.chart_type
        title_txt = ""
        try:
            if chart.has_title and chart.chart_title.has_text_frame:
                title_txt = chart.chart_title.text_frame.text.strip()
        except Exception:
            pass
        return {
            "chartTypeEnum": chart_type_enum,
            "categories": categories,
            "series": series_list,
            "title": title_txt,
        }
    except Exception:
        return None


def _reinsert_native_chart(slide: Any, snapshot: dict[str, Any], left: float, top: float, width: float, height: float, theme: dict[str, Any]) -> bool:
    try:
        from pptx.chart.data import CategoryChartData

        chart_data = CategoryChartData()
        chart_data.categories = snapshot["categories"]
        for s in snapshot["series"]:
            chart_data.add_series(s["name"] or "Series", tuple(s["values"]))
        chart_shape = slide.shapes.add_chart(
            snapshot["chartTypeEnum"],
            Inches(left),
            Inches(top),
            Inches(width),
            Inches(height),
            chart_data,
        )
        chart = chart_shape.chart
        if snapshot.get("title"):
            chart.has_title = True
            chart.chart_title.text_frame.text = snapshot["title"]
        palette = theme["colors"]["chartPalette"]
        for idx, s in enumerate(chart.series):
            try:
                s.format.fill.solid()
                s.format.fill.fore_color.rgb = hex_to_pptx_rgb(palette[idx % len(palette)])
            except Exception:
                pass
        return True
    except Exception:
        return False


def _auto_structure_for_layout(
    layout_type: str,
    title: str,
    bullets: list[str],
    image_path: str | None = None,
    has_native_chart: bool = False,
) -> dict[str, Any]:
    """Convert raw title + bullet lines from a text-wall slide into structured layout data."""
    clean_bullets = [b.strip("•▪-–—*· \t") for b in bullets if b.strip()]
    if layout_type == "kpi_cards":
        cards = []
        for idx, b in enumerate((clean_bullets or ["关键成果持续提升"])[:4]):
            if "：" in b or ":" in b:
                sep = "：" if "：" in b else ":"
                k, v = b.split(sep, 1)
                cards.append({"label": k.strip()[:18], "value": v.strip()[:16], "note": ""})
            else:
                cards.append({"label": f"要点 {idx + 1}", "value": f"0{idx + 1}", "note": b})
        return {"title": title or "核心指标概览", "cards": cards}

    if layout_type == "two_column_comparison":
        mid = max(1, len(clean_bullets) // 2)
        return {
            "title": title or "双栏结构化对比",
            "left": {"title": "核心要点（上）", "items": clean_bullets[:mid] or ["主要现状"]},
            "right": {"title": "关键举措（下）", "items": clean_bullets[mid:] or ["优化方向"]},
        }

    if layout_type == "timeline_steps":
        steps = [
            {"step": f"{i + 1:02d}", "title": b[:14], "desc": b}
            for i, b in enumerate((clean_bullets or ["阶段目标"])[:5])
        ]
        return {"title": title or "阶段推进路径", "steps": steps}

    if layout_type == "bento_grid":
        cards = [
            {"title": b[:14] if len(b) > 14 else f"重点 {i + 1}", "body": b, "accent": i == 0}
            for i, b in enumerate((clean_bullets or ["核心洞察"])[:6])
        ]
        return {"title": title or "核心模块总览", "cards": cards}

    if layout_type == "chart_with_insights":
        insights = [
            {"title": f"关键洞察 {i + 1}", "detail": b}
            for i, b in enumerate((clean_bullets or ["结合左侧视觉材料提炼核心结论。"])[:3])
        ]
        payload: dict[str, Any] = {
            "title": title or "图文洞察",
            "insights": insights,
        }
        if image_path:
            payload["imagePath"] = image_path
        if has_native_chart:
            payload["_hasNativeVisual"] = True
        return payload

    if layout_type == "quote_highlight":
        return {"title": title or "核心观点", "quote": " ".join(clean_bullets[:2]) or title}

    if layout_type == "agenda":
        items = [
            {"number": f"{i + 1:02d}", "title": b[:20], "desc": b if len(b) > 20 else ""}
            for i, b in enumerate((clean_bullets or ["核心议题"])[:6])
        ]
        return {"title": title or "内容目录", "items": items}

    # Default: takeaways
    items = [
        {"title": f"关键结论 {i + 1}", "detail": b}
        for i, b in enumerate((clean_bullets or ["核心总结"])[:5])
    ]
    return {"title": title or "核心要点总结", "items": items}


def redesign_slide(
    input_path: str,
    slide_index: int,
    layout_type: str = "bento_grid",
    theme_id: str = "executive-navy",
    data: dict[str, Any] | None = None,
    output_path: str | None = None,
    preserve_visuals: bool = True,
) -> dict[str, Any]:
    """Redesign a single slide (e.g. converting a text wall into a clean layout) while preserving images & charts."""
    in_path = Path(input_path)
    if not in_path.exists():
        raise FileNotFoundError(f"Input PPTX not found: {input_path}")

    out_path = Path(output_path) if output_path else in_path.with_name(f"{in_path.stem}-redesigned{in_path.suffix}")
    out_path.parent.mkdir(parents=True, exist_ok=True)

    before_audit = audit_pptx(str(in_path))
    prs = Presentation(str(in_path))
    total_slides = len(prs.slides)
    if slide_index < 1 or slide_index > total_slides:
        raise ValueError(f"slideIndex {slide_index} out of range (1..{total_slides})")

    theme = get_theme(theme_id)
    old_slide = prs.slides[slide_index - 1]

    # 1. Extract text, speaker notes, images, and charts from the original slide
    extracted_title = ""
    extracted_bullets: list[str] = []
    preserved_chart_snapshots: list[dict[str, Any]] = []
    preserved_image_blobs: list[tuple[bytes, str]] = []

    old_notes = ""
    try:
        if old_slide.has_notes_slide and old_slide.notes_slide.notes_text_frame:
            old_notes = old_slide.notes_slide.notes_text_frame.text.strip()
    except Exception:
        pass

    for shape in old_slide.shapes:
        if preserve_visuals and shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
            try:
                ext = shape.image.ext or "png"
                preserved_image_blobs.append((shape.image.blob, ext))
            except Exception:
                pass
        if preserve_visuals and getattr(shape, "has_chart", False):
            snap = _extract_chart_snapshot(shape)
            if snap:
                preserved_chart_snapshots.append(snap)
        if getattr(shape, "has_text_frame", False):
            txt = shape.text_frame.text.strip()
            if not txt:
                continue
            top_in = (shape.top or 0) / EMU_PER_INCH
            if not extracted_title and (
                (getattr(shape, "is_placeholder", False) and getattr(getattr(shape, "placeholder_format", None), "idx", -1) == 0)
                or (top_in < 1.5 and len(txt.splitlines()[0]) <= 45)
            ):
                lines = [ln.strip() for ln in txt.splitlines() if ln.strip()]
                extracted_title = lines[0]
                extracted_bullets.extend(lines[1:])
            else:
                for p in shape.text_frame.paragraphs:
                    line = p.text.strip()
                    if line:
                        extracted_bullets.append(line)

    # If the slide has images or charts to preserve and user picked a non-visual layout or auto, route gracefully
    effective_layout = layout_type
    if preserve_visuals and (preserved_image_blobs or preserved_chart_snapshots) and effective_layout == "auto":
        effective_layout = "chart_with_insights"
    elif effective_layout == "auto":
        effective_layout = "bento_grid"

    with tempfile.TemporaryDirectory() as tmp_dir:
        saved_image_paths: list[str] = []
        for idx_img, (blob, ext) in enumerate(preserved_image_blobs):
            p_img = Path(tmp_dir) / f"preserved_{idx_img}.{ext}"
            p_img.write_bytes(blob)
            saved_image_paths.append(str(p_img))

        primary_img = saved_image_paths[0] if saved_image_paths else None
        merged_data = _auto_structure_for_layout(
            effective_layout,
            extracted_title,
            extracted_bullets,
            image_path=primary_img,
            has_native_chart=bool(preserved_chart_snapshots),
        )
        if isinstance(data, dict):
            merged_data.update(data)
            if primary_img and effective_layout == "chart_with_insights" and not merged_data.get("imagePath"):
                merged_data["imagePath"] = primary_img

        blank_layout = prs.slide_layouts[min(6, len(prs.slide_layouts) - 1)]
        new_slide = prs.slides.add_slide(blank_layout)
        build_layout_on_slide(
            slide=new_slide,
            layout_type=effective_layout,
            data=merged_data,
            theme=theme,
            slide_index=slide_index,
            total_slides=total_slides,
            header_nav=merged_data.get("headerNav"),
            show_page_number=True,
        )

        # Preserve native charts (and extra images if layout wasn't chart_with_insights)
        layout_cfg = theme["layout"]
        ml = layout_cfg["marginLeftIn"]
        mr = layout_cfg["marginRightIn"]
        content_w = WIDESCREEN_W - ml - mr

        charts_restored = 0
        images_restored = 1 if (primary_img and effective_layout == "chart_with_insights") else 0

        if preserve_visuals and preserved_chart_snapshots:
            for ci, snap in enumerate(preserved_chart_snapshots[:1]):
                if effective_layout == "chart_with_insights":
                    ok = _reinsert_native_chart(new_slide, snap, ml + 0.18, 1.85, content_w * 0.61 - 0.36, 4.60, theme)
                else:
                    ok = _reinsert_native_chart(new_slide, snap, WIDESCREEN_W - mr - 4.4, 2.0, 4.3, 3.6, theme)
                if ok:
                    charts_restored += 1

        if preserve_visuals and saved_image_paths and images_restored == 0:
            # Place first preserved image neatly in a bottom-right or side frame so no original visual is ever lost
            _add_picture_fit(new_slide, saved_image_paths[0], WIDESCREEN_W - mr - 3.6, WIDESCREEN_H - 3.1, 3.4, 2.3)
            images_restored += 1

        # Restore original speaker notes if new data didn't override them
        if old_notes and not merged_data.get("speakerNotes"):
            set_slide_notes(new_slide, old_notes)

        # Move new_slide into slide_index - 1 and remove old_slide
        new_idx_0 = len(prs.slides) - 1
        _move_slide_to_index(prs, new_idx_0, slide_index - 1)
        _delete_slide_at_index(prs, slide_index)

        prs.save(str(out_path))

    after_audit = audit_pptx(str(out_path))
    return {
        "inputPath": str(in_path),
        "outputPath": str(out_path),
        "slideIndex": slide_index,
        "layoutType": effective_layout,
        "theme": theme["id"],
        "preservedImages": images_restored,
        "preservedCharts": charts_restored,
        "beforeScore": before_audit["score"],
        "afterScore": after_audit["score"],
        "scoreDelta": after_audit["score"] - before_audit["score"],
    }
