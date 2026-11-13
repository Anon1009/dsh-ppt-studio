# PPT Studio 演示文稿工坊

PPT Studio 为 DeepSeek Harness 提供从“设计规范 → 排版体检 → 一键美化 → 结构化版式生成 → 同色系高清配图”的完整 PPT 创作与美化工具链。

## 注册的能力

- **设计规范 Skill**：`ppt-design-mastery`，沉淀 16:9 栅格边距、4 级字号体系、60-30-10 配色法则、WCAG 对比度标准与防文字墙重构策略。
- **主题 Token 工具**：`ppt_list_themes`、`ppt_get_theme`（内置 `executive-navy`、`minimal-ivory`、`tech-obsidian`、`academic-emerald`、`editorial-terracotta`、`morandi-slate` 6 套主题）。
- **体检与美化工具**：`ppt_audit`、`ppt_beautify`、`ppt_apply_layout`。
- **配图生成工具**：`ppt_generate_chart`、`ppt_generate_diagram`（支持通过 `insertInto` 一步嵌入目标 `.pptx` 幻灯片）。

## 配置项

`cordis.patch.yml` 中的三个子插件均可独立启用与配置：
- `defaultTheme`：默认主题 ID（默认 `executive-navy`）。
- `defaultDpi`：图表与图示输出分辨率（默认 `300`）。
- `pythonExecutable`：Python 解释器路径，默认为 `"auto"`（优先使用插件目录下 `.venv`）。
- `injectPromptHint`：是否在系统提示中注入简短工作流提示（默认 `true`）。
