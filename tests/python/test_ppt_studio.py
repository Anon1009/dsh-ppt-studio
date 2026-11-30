"""Comprehensive unit and integration tests for PPT Studio v1.0 Python engine."""

from __future__ import annotations

import os
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.util import Inches, Pt

PYTHON_DIR = Path(__file__).resolve().parents[2] / "python"
if str(PYTHON_DIR) not in sys.path:
    sys.path.insert(0, str(PYTHON_DIR))

from fonts import (  # noqa: E402
    configure_matplotlib_fonts,
    fit_font_size,
    resolve_cjk_font,
    resolve_kaiti_font,
    wrap_cjk_text,
)
from ppt_audit import audit_pptx  # noqa: E402
from ppt_beautify import (  # noqa: E402
    GENERAL_LAYOUT_TYPES,
    apply_layout,
    beautify_pptx,
    redesign_slide,
)
from ppt_classroom import (  # noqa: E402
    CLASSROOM_LAYOUT_TYPES,
    apply_classroom_layout,
    plan_chinese_lesson,
)
from ppt_deck import build_deck  # noqa: E402
from ppt_inspect import inspect_pptx  # noqa: E402
from ppt_preview import find_libreoffice_bin, find_pdftoppm_bin, render_preview  # noqa: E402
from ppt_visuals import generate_chart, generate_diagram  # noqa: E402
from themes import (  # noqa: E402
    extract_theme_from_pptx,
    get_theme,
    load_themes,
    wcag_contrast_ratio,
)


class TestPptStudioPythonV1(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.tmp_dir = Path(self.tmp.name)

    def tearDown(self) -> None:
        self.tmp.cleanup()

    def _make_sample_png(self, name: str = "sample.png", size: tuple[int, int] = (400, 300)) -> Path:
        p = self.tmp_dir / name
        img = Image.new("RGB", size, (30, 58, 138))
        img.save(str(p), format="PNG")
        return p

    def _make_ugly_pptx(self, path: Path) -> Path:
        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
        blank = prs.slide_layouts[6]

        # Slide 1: Cover
        s1 = prs.slides.add_slide(blank)
        tb1 = s1.shapes.add_textbox(Inches(0.5), Inches(2.0), Inches(10), Inches(1))
        r1 = tb1.text_frame.paragraphs[0].add_run()
        r1.text = "年度工作汇报"
        r1.font.size = Pt(28)
        r1.font.color.rgb = RGBColor(0xDD, 0xDD, 0xDD)

        # Slide 2: Ugly content slide with tiny text, misaligned boxes, table, and GroupShape
        s2 = prs.slides.add_slide(blank)
        t2 = s2.shapes.add_textbox(Inches(0.7), Inches(0.4), Inches(11), Inches(0.8))
        tr2 = t2.text_frame.paragraphs[0].add_run()
        tr2.text = "业务增长情况"
        tr2.font.size = Pt(22)
        tr2.font.name = "Arial"

        b1 = s2.shapes.add_textbox(Inches(0.7), Inches(1.5), Inches(5.0), Inches(2.0))
        br1 = b1.text_frame.paragraphs[0].add_run()
        br1.text = "字号太小且对比度不足的正文内容"
        br1.font.size = Pt(8)
        br1.font.name = "Comic Sans MS"
        br1.font.color.rgb = RGBColor(0xD8, 0xD8, 0xD8)

        b2 = s2.shapes.add_textbox(Inches(0.78), Inches(4.0), Inches(13.0), Inches(1.2))
        br2 = b2.text_frame.paragraphs[0].add_run()
        br2.text = "严重右越界文本框"
        br2.font.size = Pt(12)
        br2.font.name = "Times New Roman"

        # GroupShape to ensure recursive handling never crashes
        grp = s2.shapes.add_group_shape()
        g_rect = grp.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.7), Inches(5.4), Inches(4.5), Inches(1.0))
        g_rect.fill.solid()
        g_rect.fill.fore_color.rgb = RGBColor(0xEE, 0xEE, 0xEE)
        gr = g_rect.text_frame.paragraphs[0].add_run()
        gr.text = "组合图形内的低对比度小字"
        gr.font.size = Pt(9)
        gr.font.color.rgb = RGBColor(0xDC, 0xDC, 0xDC)

        # Table
        tbl_shape = s2.shapes.add_table(3, 2, Inches(6.2), Inches(1.5), Inches(5.8), Inches(2.0))
        tbl = tbl_shape.table
        tbl.cell(0, 0).text = "指标"
        tbl.cell(0, 1).text = "数值"
        tbl.cell(1, 0).text = "营收"
        tbl.cell(1, 1).text = "120M"
        tbl.cell(2, 0).text = "增长"
        tbl.cell(2, 1).text = "+34%"

        prs.save(str(path))
        return path

    # ---- Phase 1: Fonts & Wrapping ----
    def test_phase1_fonts_wrapping_and_fitting(self) -> None:
        sans = resolve_cjk_font("NonExistentFontXYZ", style="sans")
        self.assertTrue(len(sans) > 0)
        kaiti = resolve_kaiti_font()
        self.assertTrue(len(kaiti) > 0)

        mpl_chosen = configure_matplotlib_fonts()
        self.assertTrue(len(mpl_chosen) > 0)

        lines = wrap_cjk_text("这是一段混合了English words和超长中文句子的测试文本，应该按视觉宽度自动折行。", max_units=10.0)
        self.assertGreaterEqual(len(lines), 3)

        short_pt = fit_font_size("短标题", box_width_in=6.0, box_height_in=1.2, preferred_pt=28.0, min_pt=14.0)
        self.assertEqual(short_pt, 28.0)

        long_txt = "这是一段非常非常长的中文段落文字，" * 15
        shrunk_pt = fit_font_size(long_txt, box_width_in=3.5, box_height_in=1.2, preferred_pt=24.0, min_pt=10.0)
        self.assertLess(shrunk_pt, 24.0)
        self.assertGreaterEqual(shrunk_pt, 10.0)

    # ---- Phase 2: Inspect, 12 Layouts, 8 Diagrams, Build Deck ----
    def test_phase2_all_12_universal_layouts_and_inspect(self) -> None:
        deck = self.tmp_dir / "all12.pptx"
        chart_img = self.tmp_dir / "chart.png"
        generate_chart(
            output_path=str(chart_img),
            chart_type="bar",
            categories=["Q1", "Q2", "Q3", "Q4"],
            series=[{"name": "收入", "values": [120, 145, 190, 230]}],
            theme_id="executive-navy",
            title="季度收入趋势",
            dpi=120,
        )

        payloads = {
            "cover": {"title": "2026 年度战略规划", "subtitle": "全栈智能化升级路线", "meta": "战略规划部", "speakerNotes": "[预计用时: 2 分钟]\n欢迎各位领导。"},
            "agenda": {"title": "本次汇报议程", "items": [{"title": "年度复盘", "desc": "核心指标达成", "duration": "5m"}, {"title": "架构演进", "desc": "插件化升级", "duration": "8m"}, {"title": "行动计划", "desc": "里程碑与分工", "duration": "5m"}]},
            "section_divider": {"sectionNumber": "01", "title": "核心指标与增长", "subtitle": "营收与效率双轮驱动"},
            "kpi_cards": {"title": "Q3 核心指标全面超越预期", "cards": [{"label": "ARR", "value": "$42M", "delta": "+38%", "note": "企业版贡献 70%"}, {"label": "NDR", "value": "124%", "delta": "+6pt", "note": "连续四季度提升"}, {"label": "P99 延迟", "value": "180ms", "delta": "-35%", "note": "推理加速上线"}], "takeaway": "企业版续费与性能提升形成正向飞轮。"},
            "bento_grid": {"title": "四大核心能力模块", "cards": [{"title": "中文排版引擎", "value": "防溢出", "body": "自动探测跨平台中文字体并动态缩放。", "accent": True}, {"title": "一键全稿生成", "body": "Blueprint JSON 一次生成整套演示文稿。"}, {"title": "原生可编辑图表", "body": "支持 PowerPoint 与 WPS 二次编辑。"}, {"title": "看图验收闭环", "body": "自动生成逐页 PNG 与拼图概览。"}]},
            "two_column_comparison": {"title": "旧模式与新方案对比", "left": {"title": "传统手工制作", "items": ["逐页调格式耗时", "风格难以统一"]}, "right": {"title": "PPT Studio v1.0", "items": ["设计 Token 全局一致", "自动体检与预览闭环"]}},
            "timeline_steps": {"title": "三阶段实施路径", "steps": [{"step": "01", "title": "读稿诊断", "desc": "inspect + audit 定位问题"}, {"step": "02", "title": "建稿重构", "desc": "build_deck / redesign_slide"}, {"step": "03", "title": "渲染验收", "desc": "render_preview 视觉核验"}]},
            "chart_with_insights": {"title": "季度收入持续加速", "imagePath": str(chart_img), "insights": [{"title": "Q4 创历史新高", "detail": "单季突破 230M，同比 +48%。"}, {"title": "结构更健康", "detail": "订阅续费占比达 72%。"}]},
            "styled_table": {"title": "分区域业务表现明细", "headers": ["区域", "营收", "同比增速", "达标率"], "rows": [["华东", "92M", "+41%", "112%"], ["华北", "68M", "+29%", "104%"], ["华南", "70M", "+36%", "108%"]], "highlightRow": 1, "takeaway": "华东大区领跑全国，成为增长主引擎。"},
            "quote_highlight": {"title": "产品设计理念", "quote": "把复杂留给底层引擎，把清晰和从容留给演讲者与观众。", "author": "PPT Studio Team", "role": "Design Engineering"},
            "takeaways": {"title": "核心结论与下一步行动", "items": [{"title": "全面切换 v1.0 工具链", "detail": "统一采用 Blueprint 批量生成，提效 5 倍。"}, {"title": "建立模板色板库", "detail": "提取企业标准模板配色并共享复用。"}, {"title": "上线视觉自检流程", "detail": "每次交付前完成 audit 与拼图预览。"}], "cta": "下周一前完成团队全员环境初始化"},
            "closing": {"title": "感谢聆听 · 欢迎交流", "subtitle": "dsh-ppt-studio v1.0.0", "nextSteps": ["安装插件并体验 12 种通用版式", "试用小学语文 35 分钟课堂套件"], "contact": "github.com/Anon1009/dsh-ppt-studio"},
        }
        self.assertEqual(set(payloads.keys()), set(GENERAL_LAYOUT_TYPES))

        for ltype in GENERAL_LAYOUT_TYPES:
            apply_layout(str(deck), ltype, payloads[ltype], "executive-navy")

        inspected = inspect_pptx(str(deck))
        self.assertEqual(inspected["slideCount"], 12)
        self.assertEqual(inspected["aspectLabel"], "16:9")
        self.assertEqual(inspected["summary"]["totalImages"], 1)
        self.assertEqual(inspected["summary"]["totalTables"], 1)
        self.assertEqual(inspected["summary"]["slidesWithNotes"], 1)
        self.assertEqual(inspected["slides"][0]["estimatedDurationMin"], 2.0)

        report = audit_pptx(str(deck))
        self.assertEqual(report["slideCount"], 12)
        self.assertEqual(report["issueCounts"]["error"], 0)
        self.assertGreaterEqual(report["score"], 90)

    def test_phase2_build_deck_with_embedded_visuals_and_notes(self) -> None:
        out_deck = self.tmp_dir / "blueprint_deck.pptx"
        res = build_deck(
            output_path=str(out_deck),
            theme_id="tech-obsidian",
            title="AI 平台年度复盘",
            dpi=120,
            slides=[
                {"layout": "cover", "durationMin": 2, "speakerNotes": "开场问候", "data": {"title": "AI 平台年度复盘", "subtitle": "技术架构与增长突破"}},
                {
                    "layout": "chart_with_insights",
                    "section": "业务增长",
                    "durationMin": 5,
                    "speakerNotes": "重点解读 Q4 拐点",
                    "data": {
                        "title": "年度调用量增长 3.4 倍",
                        "insights": [
                            {"title": "Q4 爆发", "detail": "企业接入数翻倍"},
                            {"title": "延迟下降", "detail": "P99 降低 42%"},
                        ],
                    },
                    "visual": {
                        "kind": "chart",
                        "mode": "native",
                        "chartType": "bar",
                        "title": "季度调用量 (百万次)",
                        "categories": ["Q1", "Q2", "Q3", "Q4"],
                        "series": [{"name": "调用量", "values": [12, 21, 31, 45]}],
                    },
                },
                {
                    "layout": "chart_with_insights",
                    "section": "系统演进",
                    "durationMin": 4,
                    "speakerNotes": "介绍四阶段演进路线",
                    "data": {
                        "title": "平台路线图清晰落地",
                        "insights": [{"title": "模块化", "detail": "四插件独立开关"}],
                    },
                    "visual": {
                        "kind": "diagram",
                        "diagramType": "roadmap",
                        "title": "2026 演进路线",
                        "spec": {
                            "phases": [
                                {"period": "Q1", "name": "底座", "milestones": ["中文引擎", "依赖分层"]},
                                {"period": "Q2", "name": "生态", "milestones": ["模板克隆", "原生图表"]},
                            ]
                        },
                    },
                },
                {"layout": "closing", "durationMin": 1, "data": {"title": "谢谢聆听"}},
            ],
        )
        self.assertTrue(out_deck.exists())
        self.assertEqual(res["slideCount"], 4)
        self.assertEqual(res["visualsGenerated"], 2)
        self.assertEqual(res["totalDurationMin"], 12.0)
        self.assertEqual(res["audit"]["issueCounts"]["error"], 0)
        self.assertGreaterEqual(res["audit"]["score"], 90)

        insp = inspect_pptx(str(out_deck))
        self.assertEqual(insp["summary"]["totalCharts"], 1)
        self.assertEqual(insp["summary"]["totalImages"], 1)
        self.assertEqual(insp["summary"]["totalEstimatedDurationMin"], 12.0)

    def test_phase2_all_8_diagrams(self) -> None:
        specs = {
            "architecture": {"layers": [{"name": "应用层", "nodes": ["Web", "CLI"]}, {"name": "引擎层", "nodes": ["Fonts", "Deck", "Audit"]}]},
            "flowchart": {"steps": [{"title": "读取", "desc": "ppt_inspect"}, {"title": "优化", "desc": "ppt_beautify"}, {"title": "预览", "desc": "ppt_render_preview"}]},
            "quadrant": {"items": [{"label": "原生图表", "x": 0.85, "y": 0.85}, {"label": "手工调表", "x": 0.25, "y": 0.30}]},
            "funnel": {"stages": [{"label": "访问", "value": "10k", "rate": "100%"}, {"label": "试用", "value": "3.2k", "rate": "32%"}, {"label": "留存", "value": "1.1k", "rate": "11%"}]},
            "roadmap": {"phases": [{"period": "Phase 1", "name": "底座", "milestones": ["中文防乱码", "自动折行"]}, {"period": "Phase 2", "name": "建稿", "milestones": ["12 种版式", "8 类图示"]}, {"period": "Phase 3", "name": "课堂", "milestones": ["田字格", "35 分钟节奏"]}]},
            "cycle": {"centerLabel": "持续打磨", "steps": [{"title": "策划", "desc": "明确结论"}, {"title": "生成", "desc": "一键建稿"}, {"title": "体检", "desc": "评分诊断"}, {"title": "预览", "desc": "看图修正"}]},
            "matrix": {"rows": ["通用汇报", "小学语文", "数据洞察"], "columns": ["低门槛", "可编辑", "防溢出"], "cells": [["✓ 高", "✓ 强", "✓ 强"], ["✓ 极高", "✓ 强", "✓ 强"], ["✓ 高", "✓ 原生图表", "✓ 强"]]},
            "tree": {"root": {"label": "dsh-ppt-studio", "children": [{"label": "design-skill", "sub": "主题与模板"}, {"label": "beautifier", "sub": "读稿/建稿/重构"}, {"label": "visuals", "sub": "图表与图示"}, {"label": "classroom", "sub": "小学语文"}]}},
        }
        for dtype, spec in specs.items():
            out = self.tmp_dir / f"diag_{dtype}.png"
            r = generate_diagram(str(out), dtype, spec, theme_id="academic-emerald", title=f"图示: {dtype}", dpi=100)
            self.assertTrue(Path(r["outputPath"]).exists(), f"Diagram {dtype} should be created")

    # ---- Phase 3: Primary Chinese 35-Minute Classroom Suite ----
    def test_phase3_primary_chinese_35min_end_to_end(self) -> None:
        # Check lower / middle / upper grade band parameters
        plan_lower = plan_chinese_lesson("找春天", grade_band="lower", lesson_minutes=35)
        self.assertEqual(plan_lower["gradeRules"]["maxCharsPerSlide"], 35)
        self.assertTrue(plan_lower["gradeRules"]["showPinyinDefault"])
        self.assertEqual(sum(s["durationMin"] for s in plan_lower["stages"]), 35)

        plan_upper = plan_chinese_lesson("草船借箭", grade_band="upper", lesson_minutes=35)
        self.assertEqual(plan_upper["gradeRules"]["maxCharsPerSlide"], 65)
        self.assertFalse(plan_upper["gradeRules"]["showPinyinDefault"])

        # Full 35-min build + audit for middle band (story + warm-storybook)
        story_out = self.tmp_dir / "spring_35min.pptx"
        plan_mid = plan_chinese_lesson(
            title="找春天",
            grade_band="middle",
            lesson_minutes=35,
            theme_id="warm-storybook",
            output_path=str(story_out),
        )
        bp = plan_mid["blueprint"]
        built = build_deck(
            output_path=bp["outputPath"],
            slides=bp["slides"],
            theme_id=bp["theme"],
            title=bp["title"],
            show_header_nav=bp["showHeaderNav"],
            show_page_numbers=bp["showPageNumbers"],
            audit_profile=bp["auditProfile"],
            grade_band=bp["gradeBand"],
            target_minutes=bp["targetMinutes"],
        )
        # 5 stages -> 6 slides because classroom_quiz generates paired question + reveal slides!
        self.assertEqual(built["slideCount"], 6)
        self.assertEqual(built["totalDurationMin"], 35.0)
        self.assertEqual(built["audit"]["profile"], "primary_chinese")
        self.assertEqual(built["audit"]["issueCounts"]["error"], 0, f"Unexpected classroom audit errors: {built['audit']['issues']}")
        self.assertEqual(built["audit"]["classroomMetrics"]["aiClicheHits"], [])
        self.assertGreaterEqual(built["audit"]["score"], 90)

        # Also test all 6 classroom layouts individually (including poem_appreciation with ink-ricepaper)
        all_cls = self.tmp_dir / "all_classroom.pptx"
        apply_classroom_layout(str(all_cls), "story_opener", {"title": "《春晓》", "questions": ["听过早晨的小鸟叫吗？"]}, "ink-ricepaper", "lower")
        apply_classroom_layout(str(all_cls), "hanzi_tianzige", {"title": "学写生字", "characters": [{"char": "晓", "pinyin": "xiǎo", "radical": "日", "structure": "左右结构", "words": ["春晓", "拂晓"], "trickyStroke": "右边“尧”上面没有一点！"}]}, "ink-ricepaper", "lower")
        apply_classroom_layout(str(all_cls), "reading_passage", {"title": "读句子", "passage": ["春雨沙沙落下来，小树喝饱了水。"], "highlights": ["沙沙", "喝饱"]}, "warm-storybook", "lower")
        apply_classroom_layout(str(all_cls), "poem_appreciation", {"title": "古诗赏析", "poemTitle": "春晓", "author": "〔唐〕孟浩然", "poemLines": ["春眠不觉晓，", "处处闻啼鸟。", "夜来风雨声，", "花落知多少。"], "pinyinLines": ["chūn mián bù jué xiǎo", "chù chù wén tí niǎo", "yè lái fēng yǔ shēng", "huā luò zhī duō shǎo"]}, "ink-ricepaper", "lower")
        quiz_res = apply_classroom_layout(str(all_cls), "classroom_quiz", {"title": "小闯关", "question": "“春眠不觉晓”里的“晓”是什么意思？", "options": ["A. 天亮", "B. 傍晚", "C. 中午"], "correctIndex": 0, "explanation": "“晓”就是天刚亮的时候！"}, "ink-ricepaper", "lower")
        self.assertEqual(quiz_res["slidesAdded"], 2)
        self.assertEqual(len(quiz_res["slideIndices"]), 2)
        apply_classroom_layout(str(all_cls), "lesson_wrapup", {"title": "今天我学会了", "learnings": ["会背古诗《春晓》", "记住“晓”字没有一点"], "homework": ["把《春晓》背给爸爸妈妈听。"]}, "ink-ricepaper", "lower")

        prs_cls = Presentation(str(all_cls))
        self.assertEqual(len(prs_cls.slides), 7)  # 5 single + 1 paired quiz (2 slides)
        self.assertEqual(len(CLASSROOM_LAYOUT_TYPES), 6)

    def test_phase3_primary_chinese_audit_catches_ai_cliches_small_fonts_and_pacing(self) -> None:
        bad_cls = self.tmp_dir / "bad_classroom.pptx"
        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
        s = prs.slides.add_slide(prs.slide_layouts[6])
        tb = s.shapes.add_textbox(Inches(0.8), Inches(1.2), Inches(11.0), Inches(3.0))
        r = tb.text_frame.paragraphs[0].add_run()
        r.text = "本节课通过多维解构文本底层逻辑，全面赋能学生核心素养落地并形成完整的学习闭环，由此可见这套方法论非常有效。"
        r.font.size = Pt(14)  # Violation: < 24pt classroom redline
        r.font.color.rgb = RGBColor(0x1E, 0x29, 0x3B)
        s.notes_slide.notes_text_frame.text = "[预计用时: 12 分钟]\n综上所述，教师应持续赋能课堂抓手。"
        prs.save(str(bad_cls))

        report = audit_pptx(str(bad_cls), profile="primary_chinese", grade_band="lower", target_minutes=35)
        cats = {i["category"] for i in report["issues"]}
        self.assertIn("ai_cliche", cats)
        self.assertIn("classroom_font", cats)
        self.assertIn("classroom_density", cats)
        self.assertIn("lesson_pacing", cats)
        self.assertGreaterEqual(len(report["classroomMetrics"]["aiClicheHits"]), 4)
        self.assertLess(report["score"], 60)

    # ---- Phase 4: Template Extraction, Redesign, Widescreen, Native Charts, Preview ----
    def test_phase4_extract_theme_and_merge_cache(self) -> None:
        tpl = self.tmp_dir / "corp_template.pptx"
        apply_layout(str(tpl), "kpi_cards", {"title": "企业模板样例", "cards": [{"label": "营收", "value": "99M"}]}, "editorial-terracotta")

        cache_file = self.tmp_dir / "custom-themes.json"
        with mock.patch.dict(os.environ, {"DSH_PPT_CUSTOM_THEMES_PATH": str(cache_file)}):
            res = extract_theme_from_pptx(str(tpl), theme_id="corp-brand-demo", theme_name="企业品牌克隆", save=True)
            self.assertTrue(res["saved"])
            self.assertTrue(cache_file.exists())
            self.assertEqual(res["theme"]["id"], "corp-brand-demo")

            all_ids = {t["id"] for t in load_themes()}
            self.assertIn("corp-brand-demo", all_ids)
            self.assertIn("warm-storybook", all_ids)
            self.assertIn("ink-ricepaper", all_ids)

            fetched = get_theme("corp-brand-demo")
            self.assertEqual(fetched["source"], "custom")

    def test_phase4_beautify_widescreen_migration_and_groupshape(self) -> None:
        # 1. Ugly widescreen with GroupShape
        ugly = self._make_ugly_pptx(self.tmp_dir / "ugly_grp.pptx")
        out_nice = self.tmp_dir / "nice_grp.pptx"
        res = beautify_pptx(str(ugly), str(out_nice), theme_id="executive-navy")
        self.assertGreater(res["afterScore"], res["beforeScore"])
        self.assertTrue(any("GroupShape" in c for c in res["changesApplied"]))

        # 2. Legacy 4:3 deck with a square picture -> migrateToWidescreen preserves picture aspect ratio!
        legacy = self.tmp_dir / "legacy_4x3.pptx"
        prs = Presentation()
        prs.slide_width = Inches(10.0)
        prs.slide_height = Inches(7.5)
        s = prs.slides.add_slide(prs.slide_layouts[6])
        tb = s.shapes.add_textbox(Inches(0.6), Inches(0.5), Inches(8.5), Inches(0.8))
        tb.text_frame.paragraphs[0].add_run().text = "老版 4:3 幻灯片"
        pic_file = self._make_sample_png("square.png", size=(300, 300))
        s.shapes.add_picture(str(pic_file), Inches(1.0), Inches(2.0), width=Inches(3.0), height=Inches(3.0))
        prs.save(str(legacy))

        migrated = self.tmp_dir / "migrated_16x9.pptx"
        beautify_pptx(str(legacy), str(migrated), theme_id="minimal-ivory", options={"migrateToWidescreen": True})
        prs_m = Presentation(str(migrated))
        self.assertAlmostEqual(prs_m.slide_width / 914400, 13.333, places=2)
        pics = [sh for sh in prs_m.slides[0].shapes if sh.shape_type == MSO_SHAPE_TYPE.PICTURE]
        self.assertEqual(len(pics), 1)
        # Aspect ratio preserved (1:1 square remains 1:1!)
        self.assertAlmostEqual(pics[0].width / pics[0].height, 1.0, places=2)

    def test_phase4_redesign_slide_preserves_image_and_chart(self) -> None:
        src = self.tmp_dir / "wall_with_visuals.pptx"
        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
        s1 = prs.slides.add_slide(prs.slide_layouts[6])
        s1.shapes.add_textbox(Inches(1.0), Inches(2.0), Inches(10.0), Inches(1.0)).text_frame.text = "封面页"

        s2 = prs.slides.add_slide(prs.slide_layouts[6])
        s2.shapes.add_textbox(Inches(0.6), Inches(0.4), Inches(11.0), Inches(0.7)).text_frame.text = "Q3 销售复盘"
        wall = s2.shapes.add_textbox(Inches(0.6), Inches(1.3), Inches(5.5), Inches(4.5))
        wall.text_frame.text = "华东区同比增长 42%\n企业大客户续费率达到 94%\n交付周期缩短 30%"
        img_p = self._make_sample_png("prod.png", size=(480, 320))
        s2.shapes.add_picture(str(img_p), Inches(6.5), Inches(1.5), width=Inches(3.0))

        cd = CategoryChartData()
        cd.categories = ["Q1", "Q2", "Q3"]
        cd.add_series("销量", (10, 20, 35))
        s2.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(6.5), Inches(4.0), Inches(4.5), Inches(2.5), cd)
        s2.notes_slide.notes_text_frame.text = "保留的演讲者备注"
        prs.save(str(src))

        out = self.tmp_dir / "redesigned.pptx"
        res = redesign_slide(str(src), slide_index=2, layout_type="chart_with_insights", theme_id="executive-navy", output_path=str(out))
        self.assertEqual(res["slideIndex"], 2)
        self.assertEqual(res["preservedImages"], 1)
        self.assertEqual(res["preservedCharts"], 1)

        insp = inspect_pptx(str(out))
        self.assertEqual(insp["slideCount"], 2)
        self.assertEqual(insp["slides"][1]["imageCount"], 1)
        self.assertEqual(insp["slides"][1]["chartCount"], 1)
        self.assertIn("保留的演讲者备注", insp["slides"][1]["speakerNotes"])

    def test_phase4_native_chart_and_graceful_fallback(self) -> None:
        deck = self.tmp_dir / "native_charts.pptx"
        apply_layout(str(deck), "cover", {"title": "原生图表测试"}, "executive-navy")

        # 1. Native editable bar chart
        r_native = generate_chart(
            output_path=None,
            chart_type="bar",
            mode="native",
            categories=["华东", "华北", "华南"],
            series=[{"name": "2026营收", "values": [120, 95, 110]}],
            theme_id="executive-navy",
            title="分区域营收",
            insert_into={"pptxPath": str(deck), "slideIndex": 1, "leftIn": 1.0, "topIn": 1.5, "widthIn": 7.0, "heightIn": 4.2},
        )
        self.assertEqual(r_native["actualMode"], "native")
        self.assertFalse(r_native["fallbackUsed"])
        self.assertEqual(inspect_pptx(str(deck))["summary"]["totalCharts"], 1)

        # 2. Unsupported native type (waterfall) -> graceful fallback to PNG
        fb_png = self.tmp_dir / "waterfall_fb.png"
        r_fb = generate_chart(
            output_path=str(fb_png),
            chart_type="waterfall",
            mode="native",
            categories=["基期", "增长", "流失", "合计"],
            series=[{"name": "净增", "values": [100, 45, -15, 130]}],
            theme_id="executive-navy",
            dpi=110,
            insert_into={"pptxPath": str(deck), "slideIndex": 1},
        )
        self.assertEqual(r_fb["actualMode"], "image")
        self.assertTrue(r_fb["fallbackUsed"])
        self.assertTrue(fb_png.exists())

    def test_phase4_render_preview_real_and_graceful_fallback(self) -> None:
        deck = self.tmp_dir / "preview_demo.pptx"
        apply_layout(str(deck), "cover", {"title": "预览测试封面"}, "warm-storybook")
        apply_classroom_layout(str(deck), "hanzi_tianzige", {"title": "识字田字格", "characters": [{"char": "春", "pinyin": "chūn", "words": ["春天"], "trickyStroke": "三横要匀！"}]}, "warm-storybook", "lower")

        # 1. Graceful fallback when LibreOffice is unavailable
        with mock.patch.dict(os.environ, {"DSH_PPT_SOFFICE_BIN": "none"}):
            fb = render_preview(str(deck), output_dir=str(self.tmp_dir / "fb_out"))
            self.assertFalse(fb["available"])
            self.assertEqual(fb["status"], "unavailable")
            self.assertIn("macos", fb["installInstructions"])
            self.assertIn("ubuntu_debian", fb["installInstructions"])
            self.assertIn("windows", fb["installInstructions"])

        # 2. Real LibreOffice rendering when installed in environment
        if find_libreoffice_bin() and find_pdftoppm_bin():
            real_out = self.tmp_dir / "real_preview"
            ok = render_preview(str(deck), output_dir=str(real_out), dpi=96, columns=2)
            self.assertTrue(ok["available"])
            self.assertEqual(ok["slideCount"], 2)
            self.assertEqual(len(ok["slideImages"]), 2)
            for p in ok["slideImages"]:
                self.assertTrue(Path(p).exists())
            self.assertIsNotNone(ok["contactSheetPath"])
            self.assertTrue(Path(ok["contactSheetPath"]).exists())

        self.assertGreater(wcag_contrast_ratio("#0F172A", "#F8FAFC"), 10.0)


if __name__ == "__main__":
    unittest.main()
