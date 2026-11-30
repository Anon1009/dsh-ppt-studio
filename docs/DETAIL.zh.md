# PPT Studio 演示文稿工坊（v1.0.0）

PPT Studio 为 DeepSeek Harness 提供从「设计规范与模板克隆 → 结构化读稿 → Blueprint 一键全稿建稿 → 旧稿重构与一键美化 → 原生图表与 8 类图示 → LibreOffice 拼图预览」的完整 PPT 工具链，并内置面向一线语文教师的**小学语文 35 分钟课堂专属套件**。

## 4 个可独立开关子插件

在 `cordis.patch.yml` 中，以下四个子插件可按需独立启停与配置：

1. **`dsh-ppt-studio/design-skill`**
   - **Skill**：`ppt-design-mastery`（16:9 网格、4 级字号体系、60-30-10 配色与防文字墙规范）。
   - **Tools**：`ppt_list_themes`、`ppt_get_theme`、`ppt_extract_theme`（从 `.pptx`/`.potx` 提取色板与字体并持久化到用户缓存，自动合并加载）。
   - **内置 8 套主题**：`executive-navy`、`minimal-ivory`、`tech-obsidian`、`academic-emerald`、`editorial-terracotta`、`morandi-slate`，以及教室护眼主题 `warm-storybook`（暖阳绘本风）与 `ink-ricepaper`（水墨宣纸风）。

2. **`dsh-ppt-studio/beautifier`**
   - **Tools**：
     - `ppt_inspect`：结构化读取现有 `.pptx` 的画布尺寸比例、页数、每页标题/要点、图片/表格/图表计数与演讲者备注。
     - `ppt_build_deck`：一次调用根据 Blueprint JSON 生成整套风格统一的 16:9 `.pptx`（含页眉导航、精准页码、内嵌图表/图示、`durationMin` 与 `speakerNotes`），并自动附带 `ppt_audit` 体检报告。
     - `ppt_apply_layout`：支持 12 种通用版式（`cover`、`section_divider`、`agenda`、`kpi_cards`、`bento_grid`、`two_column_comparison`、`timeline_steps`、`chart_with_insights`、`styled_table`、`quote_highlight`、`takeaways`、`closing`）。
     - `ppt_audit`：支持通用模式与 `profile: "primary_chinese"` 小学语文专项体检（检测教室大屏字号红线 正文 < 24pt / 辅字 < 18pt、AI 味官话黑话词扫描、超长难句、对应年级单页字数上限与 35 分钟总时长核对）。
     - `ppt_beautify`：非破坏式全稿美化，支持 `migrateToWidescreen`（4:3→16:9 无畸变迁移，保护图片/图表原始纵横比）与 `GroupShape` 递归安全处理。
     - `ppt_redesign_slide`：将单页文字墙重构为新式结构化版式，并自动保护原图与原生图表。
     - `ppt_render_preview`：自动探测 LibreOffice Headless 与 `pdftoppm` 渲染逐页 PNG 与 `contact-sheet.png` 拼图；未安装时优雅降级并返回分平台安装命令。

3. **`dsh-ppt-studio/visuals`**
   - **Tools**：
     - `ppt_generate_chart`：支持 `mode: "image" | "native"`。常规 `bar`、`horizontal_bar`、`line`、`area`、`donut` 可直接写入 PowerPoint/WPS 原生可编辑图表；`radar`、`waterfall`、`combo` 自动优雅降级为 300 DPI 同色系 PNG。
     - `ppt_generate_diagram`：支持 8 类结构化图示（`architecture`、`flowchart`、`quadrant`、`funnel`、`roadmap`、`cycle`、`matrix`、`tree`），统一采用 `fonts.py` 跨平台中文字体回退链与 CJK 视觉折行。

4. **`dsh-ppt-studio/classroom`（小学语文 35 分钟课堂版）**
   - **Skill**：`primary-chinese-courseware`（固化 35 分钟 5 环节节奏：趣导入 0–3min → 初读识字 3–10min → 精读品味 10–23min → 闯关写字 23–29min → 小结任务 29–35min；内置严禁 AI 味/官话黑话规范、正反示范与大白话老师备注模板）。
   - **三档年级配置（`gradeBand`）**：
     - `lower`（1–2 年级）：默认开启拼音、单页正文 ≤ 35 字、每 5 分钟互动一次。
     - `middle`（3–4 年级）：重点生字词开启拼音、单页正文 ≤ 50 字、每 7 分钟互动一次。
     - `upper`（5–6 年级）：默认关闭拼音（生僻字按需）、单页正文 ≤ 65 字、每 9 分钟互动一次。
   - **Tools**：
     - `ppt_plan_chinese_lesson`：一键生成 35 分钟 5 环节教案与可直接交给 `ppt_build_deck` 执行的 Blueprint JSON。
     - `ppt_apply_classroom_layout`：6 种小学语文专属 16:9 版式——`story_opener`、`hanzi_tianzige`（矢量田字格 + 拼音 + 楷体范字 + 易错笔画红标）、`reading_passage`（宽行距课文精读 + 高亮 + 气泡批注）、`poem_appreciation`（古诗/儿歌赏析）、`classroom_quiz`（自动成对生成“提问页 + 揭晓答案页”）、`lesson_wrapup`（课堂小结与课后小任务）。

## 关键配置项

- `defaultTheme`：默认主题 ID（通用默认 `executive-navy`，课堂版默认 `warm-storybook`）。
- `gradeBand`：小学语文默认年级档位（`lower` / `middle` / `upper`，默认 `middle`）。
- `defaultLessonMinutes`：默认语文课时长度（默认 `35`）。
- `defaultDpi`：位图图表与图示分辨率（默认 `300`）。
- `pythonExecutable`：Python 解释器路径，默认 `"auto"`。
- `autoInstallPythonDeps`：首次运行时自动在缓存目录按需安装 `core` 或 `visuals` 分层依赖（默认 `true`）。
- `pipIndexUrl`：可选自定义 PyPI 镜像地址（也可通过环境变量 `DSH_PPT_PIP_INDEX_URL` 配置）。
