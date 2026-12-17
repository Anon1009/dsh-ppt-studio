<div align="center">
  <img src="./icon.svg" alt="dsh-ppt-studio" width="72" height="72" />
  <h1>dsh-ppt-studio</h1>
  <p><strong>DeepSeek Harness (<code>dsh</code>) 一站式 PPT 创作、重构与小学语文课堂课件插件包</strong></p>
  <p>中文零乱码底座 · 8 套主题与模板克隆 · 12 种通用版式 + 6 种小学语文版式 · 原生可编辑图表与 8 类图示 · 0–100 审美/课堂体检 · LibreOffice 拼图预览</p>
  <p>
    <a href="https://github.com/Anon1009/dsh-ppt-studio/releases/tag/v1.1.0"><img src="https://img.shields.io/badge/release-v1.1.0-2563EB?style=flat-square" alt="Release v1.1.0" /></a>
    <img src="https://img.shields.io/badge/DeepSeek%20Harness-0.2.x%20%7C%200.3.0--rc.3%2B-0F172A?style=flat-square" alt="DeepSeek Harness 0.2.x | 0.3.0-rc.3+" />
    <img src="https://img.shields.io/badge/license-MIT-10B981?style=flat-square" alt="License MIT" />
  </p>
  <p><a href="./docs/DETAIL.zh.md">详细文档 (中文)</a> · <a href="./docs/DETAIL.md">Documentation (English)</a></p>
</div>

---

## 视觉效果一览（LibreOffice Headless 真实渲染）

### 一键美化前后对比（`ppt_audit` + `ppt_beautify`）
![Before and After Beautification](./docs/images/beautify-before-after.png)

### 小学语文 35 分钟课堂版（`warm-storybook` 暖阳绘本风）
| 矢量田字格 + 拼音 + 楷体范字 + 易错笔画红标 | 宽行距课文精读 + 关键词高亮 + 气泡批注 |
| :---: | :---: |
| ![小学语文田字格识字页](./docs/images/classroom-hanzi-tianzige.png) | ![小学语文课文精读页](./docs/images/classroom-reading-passage.png) |

### 多版式整稿一键建稿拼图预览（`ppt_build_deck` + `ppt_render_preview`）
![Multi-Layout Deck Contact Sheet](./docs/images/deck-contact-sheet.png)

---

## 四大可独立开关子插件

**`dsh-ppt-studio`** 通过 `cordis.patch.yml` 挂载 4 个模块化子插件，用户可在 DeepSeek Harness 面板中按需单独启用、禁用或配置：

| 子插件 | 注册能力 | 核心作用 |
| :--- | :--- | :--- |
| **`dsh-ppt-studio/design-skill`** | Skill: `ppt-design-mastery`<br/>Tools: `ppt_list_themes`, `ppt_get_theme`, `ppt_extract_theme` | 注入 16:9 栅格、4 级字号与 60-30-10 配色规范；内置 8 套主题并支持从企业/学校现有 `.pptx`/`.potx` 克隆自定义主题并缓存复用 |
| **`dsh-ppt-studio/beautifier`** | Tools: `ppt_inspect`, `ppt_audit`, `ppt_beautify`, `ppt_apply_layout`, `ppt_build_deck`, `ppt_redesign_slide`, `ppt_render_preview` | 结构化读稿、Blueprint JSON 一键全稿建稿、12 种通用 16:9 版式、旧稿文字墙重构（保护原图/图表）、4:3→16:9 无畸变迁移、`GroupShape` 递归安全处理、0–100 审美/小学语文双模式体检及 LibreOffice 拼图预览 |
| **`dsh-ppt-studio/visuals`** | Tools: `ppt_generate_chart`, `ppt_generate_diagram` | 8 类统计图表（`bar`/`horizontal_bar`/`line`/`area`/`donut` 支持 `mode: "native"` 写入 PowerPoint/WPS 原生可编辑图表，受限类型优雅降级 300 DPI 位图）+ 8 类结构化图示 |
| **`dsh-ppt-studio/classroom`** | Skill: `primary-chinese-courseware`<br/>Tools: `ppt_plan_chinese_lesson`, `ppt_apply_classroom_layout` | **小学语文 35 分钟课堂专属套件**：内置低/中/高三档年级切换（1–2 / 3–4 / 5–6 年级），5 环节黄金节奏，6 种语文课堂版式（含矢量田字格、成对问答页），严禁 AI 味与成人官话黑话 |

---

## 快速安装

> 仓库已提交预编译的 `lib/` 产物，兼容 `pnpm 11/12` **免构建直接安装**，已完成 **DeepSeek Harness `v0.3.0-rc.3`+** 全面适配（同时向下兼容 `v0.2.x`）。
>
> **DSH `v0.3.0+` 使用提示**：DSH `v0.3.0-rc.2` 起，内置的 **Chat（聊天模式）** 仅开放 `web_search` 与 `web_fetch` 工具；请新建 **Standard（标准模式）** 或 **PTC** 会话来调用 PPT Studio 的全部 14 个工具与 2 套 Skill。

### 方式一：CLI 一键安装 / 升级（推荐）

```bash
# 安装或升级到 v1.1.0（已适配 DSH v0.3.0-rc.3+）
dsh plugin --profile web add https://github.com/Anon1009/dsh-ppt-studio#v1.1.0

# 或安装最新 main 分支
dsh plugin --profile web add https://github.com/Anon1009/dsh-ppt-studio
```

### 方式二：在 DSH Web / Desktop 界面安装

1. 打开 DeepSeek Harness 侧边栏 **Plugins → Add plugin**。
2. 填入仓库地址：`https://github.com/Anon1009/dsh-ppt-studio#v1.1.0`（或从 [Releases](https://github.com/Anon1009/dsh-ppt-studio/releases) 下载 `.tgz` 离线安装）。
3. 在插件列表中按需启用/配置 `design-skill`、`beautifier`、`visuals`、`classroom`。

### 方式三：作为独立 Agent Skill 安装（本地 Antigravity / `.agents/skills` / Claude Code / Codex）

仓库同时提供了开箱即用的标准 Skill 目录 [`skills/ppt-studio/`](./skills/ppt-studio/)（内含 `SKILL.md`、全套 Python 引擎 `scripts/`、`assets/themes.json` 与 `references/primary-chinese-courseware.md`），可直接安装到任何支持 Agent Skills 的本地客户端：

```bash
# 方式 3a：通过 skills CLI 一键安装
npx skills add Anon1009/dsh-ppt-studio --skill ppt-studio

# 方式 3b：手动复制到本地全局 skills 目录（按所用客户端选择其一）
git clone --depth 1 https://github.com/Anon1009/dsh-ppt-studio.git /tmp/dsh-ppt-studio
mkdir -p ~/.agents/skills ~/.gemini/antigravity/skills
cp -r /tmp/dsh-ppt-studio/skills/ppt-studio ~/.agents/skills/ppt-studio
# 如使用本地 Antigravity，可同步复制一份到：
cp -r /tmp/dsh-ppt-studio/skills/ppt-studio ~/.gemini/antigravity/skills/ppt-studio
```

### Python 依赖分层与国内镜像加速

- **按需分层**：
  - `core` 级（`python/requirements-core.txt`：`python-pptx` + `Pillow`）：满足读稿、建稿、美化、重构、模板克隆、原生图表、小学语文课件与拼图预览全部核心功能，无需下载 Matplotlib。
  - `visuals` 级（`python/requirements-visuals.txt`：追加 `matplotlib`）：仅在生成 300 DPI 位图图表与 8 类结构化图示时按需安装。
- **国内镜像加速**：可在插件配置中设置 `pipIndexUrl` 或配置环境变量 `DSH_PPT_PIP_INDEX_URL`（如 `https://pypi.tuna.tsinghua.edu.cn/simple`）。
- **手动预初始化**：
  ```bash
  npx dsh-ppt-studio-setup --level core
  npx dsh-ppt-studio-setup --level visuals --index-url https://pypi.tuna.tsinghua.edu.cn/simple
  ```
- **可选 LibreOffice 看图预览**：安装 LibreOffice 与 Poppler（`pdftoppm`）后，`ppt_render_preview` 自动渲染逐页 PNG 与 `contact-sheet.png`；未安装时会优雅降级并返回分平台安装指引，不影响 PPT 生成。

---

## 核心能力全景

### 1. 底层中文引擎（`python/fonts.py`）
- 跨平台自动探测中文字体及**楷体**回退链（macOS `PingFang SC`/`Kaiti SC`、Windows `Microsoft YaHei`/`KaiTi`、Linux `Noto Sans CJK SC`/`AR PL UKai CN`/`WenQuanYi Zen Hei`），Matplotlib 与 `python-pptx`（含 OOXML `a:ea` 节点）共用，杜绝中文方块乱码。
- CJK/ASCII 混合视觉宽度折行估算与 `fit_font_size` 自动防溢出缩字。

### 2. 8 套内置主题 + 模板克隆（`ppt_extract_theme`）

| 主题 ID | 视觉风格 | 适用场景 |
| :--- | :--- | :--- |
| `executive-navy` | 深海蓝 + 琥珀金 | 商业汇报、高管述职、战略规划 |
| `minimal-ivory` | 象牙白 + 炭黑极简 | 产品发布、设计评审、咨询顾问报告 |
| `tech-obsidian` | 曜石黑 + 霓虹青紫 | 技术架构、AI/云原生发布、开发者分享 |
| `academic-emerald` | 祖母绿 + 暖灰学术 | 论文答辩、科研报告、数据分析 |
| `editorial-terracotta` | 陶土橙 + 米白杂志感 | 品牌故事、市场洞察、创意提案 |
| `morandi-slate` | 莫兰迪灰蓝 | 财务分析、运营周报、SOP 规范 |
| `warm-storybook` | **暖阳绘本风（教室护眼）** | 小学语文故事课、童话绘本、趣味识字课堂 |
| `ink-ricepaper` | **水墨宣纸风（教室护眼）** | 小学语文古诗赏析、寓言成语、经典诵读课堂 |

### 3. 版式与视觉资产（18 种版式 + 8 类图表 + 8 类图示）
- **12 种通用 16:9 版式（`ppt_apply_layout` / `ppt_build_deck`）**：`cover`、`section_divider`、`agenda`、`kpi_cards`、`bento_grid`、`two_column_comparison`、`timeline_steps`、`chart_with_insights`、`styled_table`、`quote_highlight`、`takeaways`、`closing`。
- **6 种小学语文专属 16:9 版式（`ppt_apply_classroom_layout` / `ppt_build_deck`）**：`story_opener`（看图趣导入）、`hanzi_tianzige`（矢量田字格+拼音+楷体范字+易错笔画红标）、`reading_passage`（宽行距课文精读+关键词高亮+气泡批注）、`poem_appreciation`（古诗/儿歌赏析）、`classroom_quiz`（自动成对生成“提问页 + 揭晓答案页”）、`lesson_wrapup`（课堂小结与课后小任务）。
- **8 类统计图表（`ppt_generate_chart`）**：`bar`、`horizontal_bar`、`line`、`area`、`donut`（支持 `mode: "native"` 原生可编辑图表）以及 `radar`、`waterfall`、`combo`（300 DPI 高清 PNG）。
- **8 类结构化图示（`ppt_generate_diagram`）**：`architecture`、`flowchart`、`quadrant`、`funnel`、`roadmap`、`cycle`、`matrix`、`tree`。

---

## 使用示例

- **整套汇报一键建稿 + 拼图验收**：
  > 「按 `executive-navy` 主题用 `ppt_build_deck` 一次生成 6 页季度复盘 PPT（包含原生柱状图与路线图），并用 `ppt_render_preview` 渲染拼图让我检查。」
- **克隆公司模板 + 重构旧稿**：
  > 「先用 `ppt_extract_theme` 提取 `company-template.potx` 的配色和字体，再用 `ppt_beautify` 把旧的 4:3 `report.pptx` 迁移为 16:9，把第 3 页文字墙用 `ppt_redesign_slide` 重构成 `bento_grid`。」
- **小学语文 35 分钟课件全链路**：
  > 「帮我按二年级（`gradeBand: "lower"`）备一节 35 分钟的《找春天》语文课件：用 `ppt_plan_chinese_lesson` 规划 5 个环节，田字格重点讲“春”“芽”，全程大白话不能有 AI 味，再用 `ppt_build_deck` 生成课件并通过 `primary_chinese` 专项体检。」

---

## 本地开发与测试

```bash
npm ci
npm run build
python3 -m venv .venv && .venv/bin/pip install -r python/requirements-visuals.txt
.venv/bin/python -m unittest discover -s tests/python -p 'test_*.py' -v
npm run test:node
```

## License

[MIT](./LICENSE)
