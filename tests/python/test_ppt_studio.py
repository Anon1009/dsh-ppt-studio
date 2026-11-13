"""Unit and integration tests for the PPT Studio Python engine."""

from __future__ import annotations

import sys
import tempfile
import unittest
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt

PYTHON_DIR = Path(__file__).resolve().parents[2] / "python"
if str(PYTHON_DIR) not in sys.path:
    sys.path.insert(0, str(PYTHON_DIR))

from ppt_audit import audit_pptx  # noqa: E402
from ppt_beautify import apply_layout, beautify_pptx  # noqa: E402
from ppt_visuals import generate_chart, generate_diagram  # noqa: E402
from themes import wcag_contrast_ratio  # noqa: E402


class TestPptStudioPython(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.tmp_dir = Path(self.tmp.name)

    def tearDown(self) -> None:
        self.tmp.cleanup()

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
        r1.font.color.rgb = RGBColor(0xDD, 0xDD, 0xDD)  # low contrast on white

        # Slide 2: Ugly content slide with tiny text, misaligned boxes, overlap, and table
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

        # Slightly misaligned & overflowing right edge
        b2 = s2.shapes.add_textbox(Inches(0.78), Inches(4.0), Inches(13.0), Inches(1.2))
        br2 = b2.text_frame.paragraphs[0].add_run()
        br2.text = "严重右越界文本框"
        br2.font.size = Pt(12)
        br2.font.name = "Times New Roman"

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

    def test_audit_and_beautify_improves_score(self) -> None:
        ugly = self._make_ugly_pptx(self.tmp_dir / "ugly.pptx")
        before = audit_pptx(str(ugly))
        self.assertLess(before["score"], 85)
        self.assertGreater(before["issueCounts"]["error"], 0)

        out_path = self.tmp_dir / "nice.pptx"
        res = beautify_pptx(str(ugly), str(out_path), theme_id="executive-navy")
        self.assertTrue(out_path.exists())
        self.assertGreater(res["afterScore"], res["beforeScore"])
        self.assertEqual(res["afterIssueCounts"]["error"], 0)

    def test_apply_all_six_layouts(self) -> None:
        deck = self.tmp_dir / "built.pptx"
        chart_img = self.tmp_dir / "chart.png"
        generate_chart(
            output_path=str(chart_img),
            chart_type="bar",
            categories=["Q1", "Q2", "Q3", "Q4"],
            series=[{"name": "收入", "values": [120, 145, 190, 230]}],
            theme_id="tech-obsidian",
            title="季度收入趋势",
            dpi=150,
        )
        self.assertTrue(chart_img.exists())

        apply_layout(str(deck), "cover", {"title": "AI 平台演进路线", "subtitle": "2026 年度产品与架构规划", "meta": "产品技术部"}, "tech-obsidian")
        apply_layout(str(deck), "section_divider", {"sectionNumber": "01", "title": "核心业务指标", "subtitle": "增长与留存表现"}, "tech-obsidian")
        apply_layout(
            str(deck),
            "kpi_cards",
            {
                "title": "Q3 核心指标全面超越预期",
                "cards": [
                    {"label": "ARR", "value": "$42M", "delta": "+38%", "note": "企业版贡献 70%"},
                    {"label": "NDR", "value": "124%", "delta": "+6pt", "note": "连续四季度提升"},
                    {"label": "P99 延迟", "value": "180ms", "delta": "-35%", "note": "推理加速上线"},
                ],
                "takeaway": "企业版续费与推理延迟优化形成正向飞轮。",
            },
            "tech-obsidian",
        )
        apply_layout(
            str(deck),
            "two_column_comparison",
            {
                "title": "旧架构与新插件化架构对比",
                "left": {"title": "传统单体方案", "items": ["耦合度高，迭代缓慢", "缺乏标准化视觉规范"]},
                "right": {"title": "PPT Studio 插件方案", "items": ["模块化工具链解耦", "主题 Token 统一驱动"]},
            },
            "tech-obsidian",
        )
        apply_layout(
            str(deck),
            "timeline_steps",
            {
                "title": "三阶段落地路径",
                "steps": [
                    {"step": "01", "title": "诊断体检", "desc": "运行 ppt_audit 定位排版病灶"},
                    {"step": "02", "title": "视觉重构", "desc": "应用主题色板与高清图表"},
                    {"step": "03", "title": "渲染验收", "desc": "输出终稿并逐页核验"},
                ],
            },
            "tech-obsidian",
        )
        apply_layout(
            str(deck),
            "chart_with_insights",
            {
                "title": "季度收入持续加速增长",
                "imagePath": str(chart_img),
                "insights": [
                    {"title": "Q4 创历史新高", "detail": "单季收入突破 230M，同比增速达 48%。"},
                    {"title": "增长结构健康", "detail": "订阅续费占比提升至 72%。"},
                ],
            },
            "tech-obsidian",
        )

        report = audit_pptx(str(deck))
        self.assertEqual(report["slideCount"], 6)
        self.assertEqual(report["issueCounts"]["error"], 0)
        self.assertGreaterEqual(report["score"], 90)

    def test_charts_and_diagrams_with_insert_into(self) -> None:
        deck = self.tmp_dir / "visuals.pptx"
        apply_layout(str(deck), "cover", {"title": "图表测试"}, "minimal-ivory")

        for ctype in ("horizontal_bar", "line", "area", "donut", "radar", "waterfall", "combo"):
            out = self.tmp_dir / f"{ctype}.png"
            series = [{"name": "A", "values": [10, 25, 18, 30], "kind": "bar"}]
            if ctype == "combo":
                series.append({"name": "增长率", "values": [5, 18, 12, 24], "kind": "line"})
            res = generate_chart(
                output_path=str(out),
                chart_type=ctype,
                categories=["一季度", "二季度", "三季度", "四季度"],
                series=series,
                theme_id="minimal-ivory",
                title=f"Chart {ctype}",
                dpi=120,
            )
            self.assertTrue(Path(res["outputPath"]).exists())

        diag_out = self.tmp_dir / "arch.png"
        diag_res = generate_diagram(
            output_path=str(diag_out),
            diagram_type="architecture",
            spec={
                "layers": [
                    {"name": "交互层", "nodes": ["Web UI", "CLI", "Desktop"]},
                    {"name": "插件层", "nodes": ["Design Skill", "Beautifier", "Visuals"]},
                ]
            },
            theme_id="minimal-ivory",
            title="系统架构图",
            dpi=120,
            insert_into={"pptxPath": str(deck), "slideIndex": 1, "leftIn": 1.0, "topIn": 1.5, "widthIn": 6.0},
        )
        self.assertTrue(diag_out.exists())
        self.assertIsNotNone(diag_res["insertedInto"])

        for dtype, spec in [
            ("flowchart", {"steps": [{"title": "导入", "desc": "读取文稿"}, {"title": "分析", "desc": "审美评分"}, {"title": "美化", "desc": "输出新稿"}]}),
            ("quadrant", {"items": [{"label": "AI 助手", "x": 0.8, "y": 0.85}, {"label": "传统脚本", "x": 0.25, "y": 0.3}]}),
            ("funnel", {"stages": [{"label": "访问", "value": "10,000", "rate": "100%"}, {"label": "试用", "value": "3,200", "rate": "32%"}, {"label": "转化", "value": "850", "rate": "8.5%"}]}),
        ]:
            out = self.tmp_dir / f"{dtype}.png"
            r = generate_diagram(str(out), dtype, spec, theme_id="academic-emerald", dpi=120)
            self.assertTrue(Path(r["outputPath"]).exists())

        self.assertGreater(wcag_contrast_ratio("#0F172A", "#F8FAFC"), 10.0)


if __name__ == "__main__":
    unittest.main()
