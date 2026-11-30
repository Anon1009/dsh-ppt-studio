"""PPTX layout, typography, WCAG contrast, visual balance, and primary-Chinese classroom auditor."""

from __future__ import annotations

import re
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.enum.dml import MSO_FILL_TYPE
from pptx.enum.shapes import MSO_SHAPE_TYPE

from ppt_inspect import parse_duration_minutes
from themes import pptx_rgb_to_hex, wcag_contrast_ratio

EMU_PER_INCH = 914400

GRADE_BAND_RULES: dict[str, dict[str, Any]] = {
    "lower": {
        "label": "低年级（1–2年级）",
        "maxCharsPerSlide": 35,
        "maxSentenceLen": 22,
        "minBodyPt": 24.0,
        "minAuxPt": 18.0,
    },
    "middle": {
        "label": "中年级（3–4年级）",
        "maxCharsPerSlide": 50,
        "maxSentenceLen": 30,
        "minBodyPt": 24.0,
        "minAuxPt": 18.0,
    },
    "upper": {
        "label": "高年级（5–6年级）",
        "maxCharsPerSlide": 65,
        "maxSentenceLen": 38,
        "minBodyPt": 24.0,
        "minAuxPt": 18.0,
    },
}

# Banned AI-ese and adult bureaucratic jargon for primary school Chinese classrooms
PRIMARY_CHINESE_BANNED_TERMS: dict[str, str] = {
    "赋能": "帮大家学会 / 让……更有劲儿",
    "抓手": "好办法 / 小窍门",
    "闭环": "学完再练一练",
    "底层逻辑": "背后的小道理",
    "深度剖析": "仔细读一读、想一想",
    "多维解构": "从几个地方来看",
    "多维度": "从不同地方 / 多方面",
    "核心素养落地": "在生活里用起来",
    "核心素养": "语文小本领",
    "立体化呈现": "读出画面感",
    "沉浸式体验": "像走进故事里一样",
    "方法论": "好办法 / 小妙招",
    "范式": "样子 / 做法",
    "颗粒度": "细节 / 小地方",
    "生态位": "位置 / 角色",
    "价值引领": "明白好道理",
    "认知跃迁": "想得更明白",
    "思维进阶": "往深处想一想",
    "顶层设计": "整体安排",
    "系统性构建": "一步一步搭起来",
    "全面推进": "大家一起做好",
    "综上所述": "说来说去 / 我们发现",
    "总而言之": "一句话记住",
    "由此可见": "从这儿能看出",
    "高质量": "认认真真 / 漂漂亮亮",
    "聚焦于": "仔细看看",
    "重构": "换个方式说",
    "矩阵": "小表格 / 分类图",
}

_SENTENCE_SPLIT_RE = re.compile(r"[。！？；!?;]+")


@dataclass
class AuditIssue:
    slideIndex: int
    severity: str  # "error" | "warning" | "info"
    category: str  # "bounds" | "overlap" | "typography" | "contrast" | "alignment" | "density" | "classroom_font" | "ai_cliche" | "readability" | "classroom_density" | "lesson_pacing"
    shapeName: str
    message: str
    suggestion: str


def _emu_to_in(emu: int | None) -> float:
    if emu is None:
        return 0.0
    return round(emu / EMU_PER_INCH, 3)


def _extract_solid_fill_hex(fill: Any) -> str | None:
    try:
        if fill is not None and fill.type == MSO_FILL_TYPE.SOLID:
            rgb = fill.fore_color.rgb
            return pptx_rgb_to_hex(rgb)
    except Exception:
        return None
    return None


def _shape_fill_hex(shape: Any) -> str | None:
    if not hasattr(shape, "fill"):
        return None
    return _extract_solid_fill_hex(shape.fill)


def _slide_background_hex(slide: Any, presentation: Any) -> str:
    bg = _extract_solid_fill_hex(slide.background.fill)
    if bg:
        return bg
    try:
        layout_bg = _extract_solid_fill_hex(slide.slide_layout.background.fill)
        if layout_bg:
            return layout_bg
    except Exception:
        pass
    try:
        master_bg = _extract_solid_fill_hex(slide.slide_layout.slide_master.background.fill)
        if master_bg:
            return master_bg
    except Exception:
        pass
    return "#FFFFFF"


def _is_full_bleed_background(left: float, top: float, width: float, height: float, sw: float, sh: float) -> bool:
    return (width * height) >= 0.72 * (sw * sh) and left <= 0.3 and top <= 0.3


def _intersection_area(a: tuple[float, float, float, float], b: tuple[float, float, float, float]) -> float:
    ax1, ay1, aw, ah = a
    bx1, by1, bw, bh = b
    ax2, ay2 = ax1 + aw, ay1 + ah
    bx2, by2 = bx1 + bw, by1 + bh
    ix1 = max(ax1, bx1)
    iy1 = max(ay1, by1)
    ix2 = min(ax2, bx2)
    iy2 = min(ay2, by2)
    if ix2 <= ix1 or iy2 <= iy1:
        return 0.0
    return (ix2 - ix1) * (iy2 - iy1)


def _contains(outer: tuple[float, float, float, float], inner: tuple[float, float, float, float], tol: float = 0.08) -> bool:
    ox, oy, ow, oh = outer
    ix, iy, iw, ih = inner
    return (
        ix >= ox - tol
        and iy >= oy - tol
        and (ix + iw) <= (ox + ow + tol)
        and (iy + ih) <= (oy + oh + tol)
    )


def _iter_leaf_shapes_with_flag(shapes: Any, inside_group: bool = False) -> list[tuple[Any, bool]]:
    """Recursively flatten GroupShape children while marking whether a shape came from a group."""
    result: list[tuple[Any, bool]] = []
    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            try:
                result.extend(_iter_leaf_shapes_with_flag(shape.shapes, inside_group=True))
            except Exception:
                result.append((shape, inside_group))
        else:
            result.append((shape, inside_group))
    return result


def _count_cjk_and_word_chars(text: str) -> int:
    """Count meaningful display characters (ignoring whitespace and basic punctuation)."""
    cleaned = re.sub(r"[\s·•▪●\-–—|｜/\\()（）\[\]【】《》“”‘’\"'.,，。！？!?：:；;]+", "", text)
    return len(cleaned)


def _is_classroom_auxiliary_shape(sname: str, top: float, height: float, sh: float, text: str) -> bool:
    lower = (sname or "").lower()
    if any(tok in lower for tok in ("pagenumber", "footer", "badge", "kicker", "pinyin", "nav", "meta", "tag", "label", "hint", "caption")):
        return True
    if top > sh - 0.70 and height <= 0.50:
        return True
    if top < 0.72 and height <= 0.48 and len(text.strip()) <= 20:
        return True
    return False


def _scan_ai_cliches(text: str) -> list[tuple[str, str]]:
    hits: list[tuple[str, str]] = []
    if not text:
        return hits
    for term, replacement in PRIMARY_CHINESE_BANNED_TERMS.items():
        if term in text:
            hits.append((term, replacement))
    return hits


def audit_pptx(
    input_path: str,
    profile: str = "general",
    grade_band: str | None = None,
    target_minutes: int | None = None,
) -> dict[str, Any]:
    path = Path(input_path)
    if not path.exists():
        raise FileNotFoundError(f"PPTX file not found: {input_path}")

    resolved_profile = (profile or "general").strip().lower()
    if resolved_profile not in {"general", "primary_chinese"}:
        raise ValueError(f"Unsupported audit profile '{profile}'. Expected 'general' or 'primary_chinese'.")

    is_classroom = resolved_profile == "primary_chinese"
    resolved_band = (grade_band or "middle").strip().lower()
    if resolved_band not in GRADE_BAND_RULES:
        resolved_band = "middle"
    band_cfg = GRADE_BAND_RULES[resolved_band]
    resolved_target_minutes = int(target_minutes) if target_minutes is not None else 35

    prs = Presentation(str(path))
    sw = _emu_to_in(prs.slide_width)
    sh = _emu_to_in(prs.slide_height)
    aspect = round(sw / sh, 3) if sh > 0 else 0.0

    issues: list[AuditIssue] = []
    all_font_families: set[str] = set()
    all_font_sizes: set[float] = set()
    all_colors: set[str] = set()
    text_only_streak = 0

    # Primary Chinese classroom tracking
    classroom_ai_hits: list[dict[str, Any]] = []
    classroom_duration_total = 0.0
    classroom_duration_slides = 0
    classroom_over_limit_slides: list[int] = []
    classroom_min_body_pt: float | None = None

    margin_x = 0.45
    margin_y = 0.35

    for idx, slide in enumerate(prs.slides, start=1):
        slide_bg = _slide_background_hex(slide, prs)
        content_boxes: list[tuple[str, tuple[float, float, float, float], bool]] = []
        has_visual = False
        has_title_like = False
        total_chars = 0
        classroom_body_chars = 0
        slide_area = sw * sh
        covered_area = 0.0

        filled_boxes: list[tuple[tuple[float, float, float, float], str]] = []
        flat_shapes = _iter_leaf_shapes_with_flag(slide.shapes)

        for shape, in_group in flat_shapes:
            sname = shape.name or f"Shape-{shape.shape_id}"
            left = _emu_to_in(shape.left)
            top = _emu_to_in(shape.top)
            width = _emu_to_in(shape.width)
            height = _emu_to_in(shape.height)
            box = (left, top, width, height)

            if shape.shape_type in (MSO_SHAPE_TYPE.PICTURE, MSO_SHAPE_TYPE.CHART, MSO_SHAPE_TYPE.TABLE) or shape.has_chart or shape.has_table:
                has_visual = True

            is_bg = _is_full_bleed_background(left, top, width, height, sw, sh)
            if is_bg:
                bg_fill = _shape_fill_hex(shape)
                if bg_fill and not shape.has_text_frame:
                    slide_bg = bg_fill
                continue

            is_thin_accent = (width < 0.15 or height < 0.15) or (
                not (shape.has_text_frame and shape.text_frame.text.strip())
                and (width <= 0.32 or height <= 0.32)
                and (left <= 0.35 or top <= 0.35)
            )

            # 1. Bounds & margin overflow checks (skip child shapes inside groups whose coordinates are group-relative)
            if not in_group:
                if left < -0.02 or top < -0.02 or (left + width) > sw + 0.02 or (top + height) > sh + 0.02:
                    issues.append(AuditIssue(
                        slideIndex=idx,
                        severity="error",
                        category="bounds",
                        shapeName=sname,
                        message=f"元素超出幻灯片边界 (x={left:.2f}\", y={top:.2f}\", w={width:.2f}\", h={height:.2f}\")。",
                        suggestion="调整元素坐标或宽高，确保完全位于画布内。",
                    ))
                elif not is_thin_accent and (
                    left < margin_x
                    or top < margin_y
                    or (left + width) > (sw - margin_x)
                    or (top + height) > (sh - margin_y)
                ):
                    is_footer = top > sh - 0.58 and height <= 0.45
                    is_nav = top <= 0.45 and height <= 0.42 and sname.startswith(("PPTStudio", "Classroom"))
                    if not is_footer and not is_nav:
                        issues.append(AuditIssue(
                            slideIndex=idx,
                            severity="warning",
                            category="bounds",
                            shapeName=sname,
                            message=f"元素贴近边缘安全区外 (建议左右留白 ≥{margin_x}\", 上下 ≥{margin_y}\")。",
                            suggestion="适当内缩边距，增加页面呼吸感。",
                        ))

            has_text = bool(shape.has_text_frame and shape.text_frame.text.strip())
            if not is_thin_accent and not in_group:
                content_boxes.append((sname, box, has_text))

            shape_fill_hex = _shape_fill_hex(shape)
            if shape_fill_hex:
                all_colors.add(shape_fill_hex)
                if not in_group:
                    filled_boxes.append((box, shape_fill_hex))

            effective_bg = shape_fill_hex
            if effective_bg is None and not in_group:
                for fbox, fhex in reversed(filled_boxes):
                    if _contains(fbox, box, tol=0.08):
                        effective_bg = fhex
                        break
            if effective_bg is None:
                effective_bg = slide_bg

            # 2. Typography, WCAG contrast, and Classroom checks
            if shape.has_text_frame:
                txt = shape.text_frame.text.strip()
                if not txt:
                    continue
                total_chars += len(txt)
                line_count = len([p for p in shape.text_frame.paragraphs if p.text.strip()])

                is_aux_shape = _is_classroom_auxiliary_shape(sname, top, height, sh, txt)
                is_title_shape = (
                    (getattr(shape, "is_placeholder", False) and getattr(getattr(shape, "placeholder_format", None), "idx", -1) == 0)
                    or sname in {"PPTStudioTitle", "ClassroomTitle", "ClassroomStoryTitle"}
                    or (top < 1.35 and height <= 1.25 and len(txt) <= 40)
                )

                if is_classroom:
                    # Count non-title, non-aux body chars for grade-band density check
                    if not is_aux_shape and not is_title_shape and "Tianzige" not in sname:
                        classroom_body_chars += _count_cjk_and_word_chars(txt)

                    # AI-ese / jargon detection on slide text
                    for term, suggestion_repl in _scan_ai_cliches(txt):
                        classroom_ai_hits.append({"slideIndex": idx, "location": sname, "term": term})
                        issues.append(AuditIssue(
                            slideIndex=idx,
                            severity="error",
                            category="ai_cliche",
                            shapeName=sname,
                            message=f"检测到禁用 AI 味/成人官话词「{term}」，不符合小学语文课堂口语表达。",
                            suggestion=f"替换为孩子听得懂的大白话，如：{suggestion_repl}。",
                        ))

                    # Long sentence readability check
                    if not is_aux_shape:
                        for seg in _SENTENCE_SPLIT_RE.split(txt):
                            seg_clean = seg.strip()
                            if len(seg_clean) > band_cfg["maxSentenceLen"]:
                                issues.append(AuditIssue(
                                    slideIndex=idx,
                                    severity="warning",
                                    category="readability",
                                    shapeName=sname,
                                    message=f"单句偏长（{len(seg_clean)} 字 > {band_cfg['label']}上限 {band_cfg['maxSentenceLen']} 字）：「{seg_clean[:18]}…」",
                                    suggestion="拆成两句短句，方便小学生一眼看懂、张口朗读。",
                                ))
                                break
                else:
                    if len(txt) > 220 or line_count > 8:
                        issues.append(AuditIssue(
                            slideIndex=idx,
                            severity="warning",
                            category="density",
                            shapeName=sname,
                            message=f"单个文本框内容过密（{len(txt)} 字符 / {line_count} 段），易形成“文字墙”。",
                            suggestion="拆分为 2-3 个信息卡片或精简为要点短句（建议单框 ≤140 字）。",
                        ))

                checked_contrast = False
                classroom_font_flagged = False
                for p in shape.text_frame.paragraphs:
                    for run in p.runs:
                        if not run.text.strip():
                            continue
                        if run.font.name:
                            all_font_families.add(run.font.name)
                        if run.font.size:
                            pt = round(run.font.size.pt, 1)
                            all_font_sizes.add(pt)
                            if pt >= 20 or (top < 1.3 and pt >= 18):
                                has_title_like = True

                            if is_classroom:
                                if not is_aux_shape:
                                    if classroom_min_body_pt is None or pt < classroom_min_body_pt:
                                        classroom_min_body_pt = pt
                                    if pt < band_cfg["minBodyPt"] and not classroom_font_flagged:
                                        issues.append(AuditIssue(
                                            slideIndex=idx,
                                            severity="error",
                                            category="classroom_font",
                                            shapeName=sname,
                                            message=f"教室大屏正文字号过小 ({pt}pt < 24pt 红线)，后排学生看不清。",
                                            suggestion="小学语文课件正文必须 ≥24pt，标题建议 32–44pt。",
                                        ))
                                        classroom_font_flagged = True
                                else:
                                    if pt < band_cfg["minAuxPt"] and not classroom_font_flagged:
                                        issues.append(AuditIssue(
                                            slideIndex=idx,
                                            severity="warning" if pt >= 16.0 else "error",
                                            category="classroom_font",
                                            shapeName=sname,
                                            message=f"教室辅字/批注/页脚字号偏小 ({pt}pt < 18pt 红线)。",
                                            suggestion="辅助标签、拼音或页脚也应保持 ≥18pt，保护学生视力。",
                                        ))
                                        classroom_font_flagged = True
                            else:
                                is_footer_box = top > sh - 0.65 and height <= 0.45
                                if pt < 11.0 and not is_footer_box:
                                    issues.append(AuditIssue(
                                        slideIndex=idx,
                                        severity="warning",
                                        category="typography",
                                        shapeName=sname,
                                        message=f"正文字号偏小 ({pt}pt)，投影或远距离阅读吃力。",
                                        suggestion="正文建议 ≥13pt，注释/页脚建议 ≥10.5pt。",
                                    ))

                        if not checked_contrast:
                            try:
                                fg_hex = pptx_rgb_to_hex(run.font.color.rgb) if run.font.color and run.font.color.rgb else None
                            except Exception:
                                fg_hex = None
                            if fg_hex:
                                all_colors.add(fg_hex)
                                ratio = wcag_contrast_ratio(fg_hex, effective_bg)
                                pt_val = run.font.size.pt if run.font.size else 14.0
                                min_ratio = 3.0 if pt_val >= 18.0 else 4.5
                                if ratio < min_ratio:
                                    issues.append(AuditIssue(
                                        slideIndex=idx,
                                        severity="error",
                                        category="contrast",
                                        shapeName=sname,
                                        message=f"文字颜色 {fg_hex} 与背景 {effective_bg} 对比度过低 ({ratio:.2f}:1 < {min_ratio}:1)。",
                                        suggestion="更换为高对比度文字颜色或使用 ppt_beautify 自动反色修复。",
                                    ))
                                checked_contrast = True

        # Primary Chinese per-slide word count & speaker-notes checks
        if is_classroom:
            max_chars = band_cfg["maxCharsPerSlide"]
            if classroom_body_chars > max_chars:
                classroom_over_limit_slides.append(idx)
                sev = "error" if classroom_body_chars > int(max_chars * 1.45) else "warning"
                issues.append(AuditIssue(
                    slideIndex=idx,
                    severity=sev,
                    category="classroom_density",
                    shapeName="Slide",
                    message=f"单页正文共 {classroom_body_chars} 字，超过{band_cfg['label']}上限（≤{max_chars} 字）。",
                    suggestion="拆分为两页或把多余解释移到演讲者备注，大屏只留孩子要读的关键词句。",
                ))

            try:
                notes_txt = slide.notes_slide.notes_text_frame.text.strip() if slide.has_notes_slide else ""
            except Exception:
                notes_txt = ""
            if notes_txt:
                dur = parse_duration_minutes(notes_txt)
                if dur is not None:
                    classroom_duration_total += dur
                    classroom_duration_slides += 1
                for term, suggestion_repl in _scan_ai_cliches(notes_txt):
                    classroom_ai_hits.append({"slideIndex": idx, "location": "SpeakerNotes", "term": term})
                    issues.append(AuditIssue(
                        slideIndex=idx,
                        severity="error",
                        category="ai_cliche",
                        shapeName="SpeakerNotes",
                        message=f"演讲者备注中出现 AI 味/官话词「{term}」。",
                        suggestion=f"请改成老师上讲台直接能说的大白话，如：{suggestion_repl}。",
                    ))

        # Top-level boxes
        top_level_indices: set[int] = set()
        for i in range(len(content_boxes)):
            box_i = content_boxes[i][1]
            area_i = box_i[2] * box_i[3]
            is_child = any(
                j != i
                and (content_boxes[j][1][2] * content_boxes[j][1][3]) > area_i * 1.15
                and _contains(content_boxes[j][1], box_i)
                for j in range(len(content_boxes))
            )
            if not is_child:
                top_level_indices.add(i)
                covered_area += min(area_i, slide_area)

        # 3. Overlap check between sibling boxes
        for i in range(len(content_boxes)):
            name_a, box_a, text_a = content_boxes[i]
            for j in range(i + 1, len(content_boxes)):
                name_b, box_b, text_b = content_boxes[j]
                if _contains(box_a, box_b) or _contains(box_b, box_a):
                    continue
                inter = _intersection_area(box_a, box_b)
                if inter <= 0.01:
                    continue
                smaller_area = min(box_a[2] * box_a[3], box_b[2] * box_b[3])
                if smaller_area > 0 and (inter / smaller_area) > 0.12:
                    if text_a or text_b:
                        issues.append(AuditIssue(
                            slideIndex=idx,
                            severity="error",
                            category="overlap",
                            shapeName=f"{name_a} ↔ {name_b}",
                            message=f"元素发生明显重叠（重叠面积占比 {inter / smaller_area:.0%}）。",
                            suggestion="调整元素位置或拆分布局，避免文字或卡片相互遮挡。",
                        ))

        # 4. Near-miss alignment check among top-level sibling boxes
        near_miss_reported = False
        top_list = sorted(top_level_indices)
        for p in range(len(top_list)):
            if near_miss_reported:
                break
            i = top_list[p]
            name_a, box_a, _ = content_boxes[i]
            for q in range(p + 1, len(top_list)):
                j = top_list[q]
                name_b, box_b, _ = content_boxes[j]
                dl = abs(box_a[0] - box_b[0])
                dt = abs(box_a[1] - box_b[1])
                if 0.03 <= dl <= 0.16 or 0.03 <= dt <= 0.16:
                    issues.append(AuditIssue(
                        slideIndex=idx,
                        severity="info",
                        category="alignment",
                        shapeName=f"{name_a} / {name_b}",
                        message="相邻元素存在轻微未对齐偏移（0.03\"–0.16\"），影响精致感。",
                        suggestion="启用 ppt_beautify 的对齐吸附（fixAlignment）统一基准线。",
                    ))
                    near_miss_reported = True
                    break

        # 5. Density & visual balance
        coverage = covered_area / slide_area if slide_area > 0 else 0.0
        if coverage > 0.85 and len(content_boxes) > 2:
            issues.append(AuditIssue(
                slideIndex=idx,
                severity="warning",
                category="density",
                shapeName="Slide",
                message=f"页面元素覆盖率偏高 ({coverage:.0%})，留白不足（建议留白 25%–40%）。",
                suggestion="精简冗余边框或减少单页承载的模块数量。",
            ))

        if idx > 1 and not has_title_like and total_chars > 40:
            issues.append(AuditIssue(
                slideIndex=idx,
                severity="info",
                category="typography",
                shapeName="Slide",
                message="未检测到明显的页面主标题（顶部 ≥18pt）。",
                suggestion="每页顶部建议设置 24–28pt 的结论式标题（Action Title）。",
            ))

        if not is_classroom:
            if not has_visual and len(content_boxes) <= 2 and idx > 1 and total_chars > 80:
                text_only_streak += 1
                if text_only_streak >= 2:
                    issues.append(AuditIssue(
                        slideIndex=idx,
                        severity="warning",
                        category="density",
                        shapeName="Slide",
                        message=f"已连续 {text_only_streak} 页为纯文字布局，缺少图表、卡片或图示。",
                        suggestion="使用 ppt_generate_chart、ppt_generate_diagram 或 ppt_apply_layout 增加视觉锚点。",
                    ))
            else:
                text_only_streak = 0

    # Deck-wide checks
    if aspect < 1.5:
        issues.append(AuditIssue(
            slideIndex=0,
            severity="info",
            category="bounds",
            shapeName="Deck",
            message=f"当前画布比例为 {sw:.2f}\"×{sh:.2f}\"（非 16:9 宽屏），现代演示推荐使用 16:9 (13.333\"×7.5\")。",
            suggestion="可在 ppt_beautify 中开启 migrateToWidescreen。",
        ))
    if len(all_font_families) > 3:
        issues.append(AuditIssue(
            slideIndex=0,
            severity="warning",
            category="typography",
            shapeName="Deck",
            message=f"全稿使用了 {len(all_font_families)} 种字体（{', '.join(sorted(all_font_families)[:5])}），视觉不够统一。",
            suggestion="整套 PPT 建议控制在 1–2 种字体（小学语文可额外加 1 种楷体专用于田字格/古诗）。",
        ))
    if len(all_font_sizes) > 7 and not is_classroom:
        issues.append(AuditIssue(
            slideIndex=0,
            severity="info",
            category="typography",
            shapeName="Deck",
            message=f"全稿字号种类过多（{len(all_font_sizes)} 种），层级略显杂乱。",
            suggestion="收敛至 4 级字号体系：封面标题 / 页标题 / 小标题 / 正文。",
        ))

    if is_classroom:
        if classroom_duration_slides == 0:
            issues.append(AuditIssue(
                slideIndex=0,
                severity="info",
                category="lesson_pacing",
                shapeName="Deck",
                message=f"未在演讲者备注中检测到分环节用时标注，无法自动核对 {resolved_target_minutes} 分钟课堂节奏。",
                suggestion="建议在每页备注开头注明「[预计用时: X 分钟]」，确保 5 环节总时长贴合 35 分钟。",
            ))
        elif abs(classroom_duration_total - resolved_target_minutes) > 3.0:
            issues.append(AuditIssue(
                slideIndex=0,
                severity="warning",
                category="lesson_pacing",
                shapeName="Deck",
                message=f"课件标注总时长为 {classroom_duration_total:.1f} 分钟，与目标 {resolved_target_minutes} 分钟课时偏差超过 3 分钟。",
                suggestion="按「趣导入 3m → 初读识字 7m → 精读品味 13m → 闯关写字 6m → 小结任务 6m」微调各环节时长。",
            ))

    # Score calculation
    deductions = 0
    for issue in issues:
        if issue.severity == "error":
            deductions += 10
        elif issue.severity == "warning":
            deductions += 5
        else:
            deductions += 2
    score = max(0, min(100, 100 - deductions))
    grade = (
        "A" if score >= 90
        else "B" if score >= 80
        else "C" if score >= 70
        else "D" if score >= 60
        else "F"
    )

    counts = {
        "error": sum(1 for i in issues if i.severity == "error"),
        "warning": sum(1 for i in issues if i.severity == "warning"),
        "info": sum(1 for i in issues if i.severity == "info"),
    }

    result: dict[str, Any] = {
        "path": str(path),
        "profile": resolved_profile,
        "slideCount": len(prs.slides),
        "slideWidthIn": sw,
        "slideHeightIn": sh,
        "aspectRatio": aspect,
        "score": score,
        "grade": grade,
        "issueCounts": counts,
        "fontFamilies": sorted(all_font_families),
        "fontSizesPt": sorted(all_font_sizes),
        "colorCount": len(all_colors),
        "issues": [asdict(i) for i in issues],
    }

    if is_classroom:
        result["classroomMetrics"] = {
            "gradeBand": resolved_band,
            "gradeLabel": band_cfg["label"],
            "targetMinutes": resolved_target_minutes,
            "detectedDurationMinutes": round(classroom_duration_total, 1) if classroom_duration_slides > 0 else None,
            "maxCharsPerSlideLimit": band_cfg["maxCharsPerSlide"],
            "overLimitSlides": classroom_over_limit_slides,
            "minBodyFontPt": classroom_min_body_pt,
            "aiClicheHits": classroom_ai_hits,
        }

    return result
